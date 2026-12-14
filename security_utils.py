"""
Centralized security primitives for Workday Accounting Journal EIB Ingest Studio.

Covers:
- Per-user private storage with restrictive Windows ACLs (F-03, F-04, F-08)
- Redacted structured logging & generic UI errors with correlation IDs (F-10, 4.4)
- Strict upload & parser validation with resource limits (F-04, 4.2)
- Path containment, safe filename sanitization & server-side selection registry (F-06)
- Deny-by-default pywebview navigation URL policy (F-05)
- Spreadsheet / CSV formula-injection neutralization (4.1)
"""

import atexit
import base64
import csv
import datetime
import logging
from logging.handlers import RotatingFileHandler
import os
import re
import subprocess
import sys
import threading
import time
import urllib.parse
import uuid
import zipfile
from decimal import Decimal

import openpyxl


APP_NAME = "WorkdayEIBStudio"
KEYRING_SERVICE = "WorkdayEIBStudio"

# Configurable conservative upload & parser resource limits (F-04 / 4.2)
MAX_UPLOAD_BYTES = int(os.environ.get("WORKDAY_EIB_MAX_UPLOAD_BYTES", str(20 * 1024 * 1024)))
ALLOWED_UPLOAD_EXTENSIONS = frozenset({".csv", ".xlsx"})
MAX_ZIP_MEMBERS = 500
MAX_ZIP_UNCOMPRESSED_BYTES = 100 * 1024 * 1024  # 100 MiB
MAX_ZIP_COMPRESSION_RATIO = 100.0
MAX_XLSX_SHEETS = 20
MAX_ROWS = 100_000
MAX_COLS = 200
MAX_CELL_STR_LEN = 32_767
MAX_PARSE_SECONDS = 30.0

_WINDOWS_RESERVED_NAMES = frozenset({
    "CON", "PRN", "AUX", "NUL",
    *(f"COM{i}" for i in range(1, 10)),
    *(f"LPT{i}" for i in range(1, 10)),
})
_INVALID_FILENAME_CHARS_RE = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
_FORBIDDEN_XLSX_PARTS = (
    "vbaproject.bin",
    "xl/externallinks/",
    "xl/embeddings/",
    "xl/activex/",
)


class UserValidationError(ValueError):
    """Validation error with a safe, pre-authored user-facing message."""


class CredentialStoreError(RuntimeError):
    """Raised when the OS credential store or DPAPI protection is unavailable (fail closed)."""


# ==============================================================================
# PER-USER PRIVATE STORAGE & WINDOWS ACL HARDENING (F-03, F-04, F-08)
# ==============================================================================
def _get_current_windows_user() -> str:
    domain = os.environ.get("USERDOMAIN", "").strip()
    user = os.environ.get("USERNAME", "").strip()
    if domain and user:
        return f"{domain}\\{user}"
    return user


def restrict_path_acl(path: str, is_dir: bool = False) -> bool:
    """Restricts file or directory permissions to the current OS user only."""
    if not path or not os.path.exists(path):
        return False
    try:
        if os.name == "nt":
            principal = _get_current_windows_user()
            if not principal:
                return False
            perm = f"{principal}:(OI)(CI)F" if is_dir else f"{principal}:F"
            creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
            res = subprocess.run(
                ["icacls", path, "/inheritance:r", "/grant:r", perm],
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                check=False,
                timeout=10,
                creationflags=creationflags,
            )
            return res.returncode == 0
        os.chmod(path, 0o700 if is_dir else 0o600)
        return True
    except Exception:
        return False


def get_app_data_dir() -> str:
    """Returns per-user private application data directory with restricted ACLs."""
    override = os.environ.get("WORKDAY_EIB_APPDATA_DIR", "").strip()
    if override:
        candidates = [os.path.abspath(override)]
    elif os.name == "nt":
        local_app = os.environ.get("LOCALAPPDATA") or os.path.join(os.path.expanduser("~"), "AppData", "Local")
        safe_user = re.sub(r"[^a-zA-Z0-9_-]", "_", os.environ.get("USERNAME", "user"))
        candidates = [
            os.path.join(local_app, APP_NAME),
            os.path.join(os.environ.get("TEMP") or os.path.abspath("."), f"{APP_NAME}_{safe_user}"),
        ]
    else:
        candidates = [os.path.join(os.path.expanduser("~"), ".workday_eib_studio")]

    last_exc = None
    for base in candidates:
        try:
            created = not os.path.exists(base)
            os.makedirs(base, exist_ok=True)
            if created:
                restrict_path_acl(base, is_dir=True)
            return base
        except OSError as exc:
            last_exc = exc
            continue
    raise last_exc or PermissionError("Unable to initialize private application data directory.")


def get_secure_subdir(name: str) -> str:
    """Returns a restricted per-user subdirectory (config, staging, fabric_staging, cache, logs)."""
    safe_sub = re.sub(r"[^a-zA-Z0-9_-]", "", str(name))
    if not safe_sub:
        raise ValueError("Invalid subdirectory name")
    sub = os.path.join(get_app_data_dir(), safe_sub)
    created = not os.path.exists(sub)
    os.makedirs(sub, exist_ok=True)
    if created:
        restrict_path_acl(sub, is_dir=True)
    return sub


# ==============================================================================
# REDACTED STRUCTURED LOGGING & SAFE ERROR RESPONSES (F-10, 4.4)
# ==============================================================================
_REDACTION_PATTERNS = [
    # Anthropic / generic API keys
    (re.compile(r"sk-ant-[A-Za-z0-9_\-]{8,}"), "[REDACTED_API_KEY]"),
    (re.compile(r'(?i)(x-api-key|api[_-]?key|client[_-]?secret|secret|password|pwd)\s*([=:])\s*([^\s;,"\'\n]+)'), r"\1\2[REDACTED]"),
    # Bearer / JWT tokens
    (re.compile(r"(?i)(Bearer\s+)[A-Za-z0-9\-._~+/]+=*"), r"\1[REDACTED_TOKEN]"),
    (re.compile(r"\beyJ[A-Za-z0-9_\-]{10,}\.[A-Za-z0-9_\-]{10,}\.[A-Za-z0-9_\-]{10,}\b"), "[REDACTED_JWT]"),
    (re.compile(r'(?i)(access_token|refresh_token|id_token)["\']?\s*[:=]\s*["\']?[^"\'\s,}]+'), r"\1=[REDACTED_TOKEN]"),
    # Email addresses in diagnostic strings
    (re.compile(r"\b[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}\b"), "[REDACTED_EMAIL]"),
]


def redact_sensitive_text(text: str) -> str:
    """Scrubs credentials, tokens, connection secrets, and emails from log/diagnostic text."""
    if text is None:
        return ""
    out = str(text)
    for pattern, repl in _REDACTION_PATTERNS:
        out = pattern.sub(repl, out)
    return out


class RedactingFormatter(logging.Formatter):
    def format(self, record: logging.LogRecord) -> str:
        formatted = super().format(record)
        return redact_sensitive_text(formatted)


_LOGGER_LOCK = threading.Lock()
_LOG_HANDLER_INITIALIZED = False


def get_security_logger(name: str = APP_NAME) -> logging.Logger:
    """Returns a structured application logger writing redacted events to a restricted log directory."""
    global _LOG_HANDLER_INITIALIZED
    logger = logging.getLogger(name)
    with _LOGGER_LOCK:
        if not _LOG_HANDLER_INITIALIZED:
            root_app_logger = logging.getLogger(APP_NAME)
            root_app_logger.setLevel(logging.INFO)
            root_app_logger.propagate = False
            try:
                log_dir = get_secure_subdir("logs")
                log_path = os.path.join(log_dir, "workday_eib_studio.log")
                handler = RotatingFileHandler(
                    log_path,
                    maxBytes=2 * 1024 * 1024,
                    backupCount=5,
                    encoding="utf-8",
                )
                handler.setFormatter(
                    RedactingFormatter("%(asctime)s level=%(levelname)s logger=%(name)s %(message)s")
                )
                root_app_logger.addHandler(handler)
                restrict_path_acl(log_path, is_dir=False)
            except Exception:
                root_app_logger.addHandler(logging.NullHandler())
            _LOG_HANDLER_INITIALIZED = True
    if name != APP_NAME and not name.startswith(f"{APP_NAME}."):
        return logging.getLogger(f"{APP_NAME}.{name}")
    return logger


def safe_error(operation: str, exc: Exception, user_message: str | None = None) -> dict:
    """
    Logs redacted stack trace to the restricted local log with a correlation ID and
    returns a stable generic user-facing error dict (never exposes raw str(exc) for internal errors).
    """
    error_id = uuid.uuid4().hex[:16]
    logger = get_security_logger("errors")
    if isinstance(exc, UserValidationError):
        logger.warning("event=validation_error operation=%s error_id=%s detail=%s", operation, error_id, redact_sensitive_text(str(exc)))
        msg = str(exc)
    elif isinstance(exc, CredentialStoreError):
        logger.error("event=credential_store_error operation=%s error_id=%s detail=%s", operation, error_id, redact_sensitive_text(str(exc)))
        msg = str(exc)
    else:
        logger.error(
            "event=operation_failed operation=%s error_id=%s exc_type=%s",
            operation,
            error_id,
            type(exc).__name__,
            exc_info=(type(exc), exc, exc.__traceback__),
        )
        msg = user_message or "The operation failed. Check the application log."
    return {
        "success": False,
        "error": msg,
        "error_id": error_id,
    }


# ==============================================================================
# SPREADSHEET / CSV FORMULA INJECTION NEUTRALIZATION (Section 4.1)
# ==============================================================================
_NUMERIC_STR_RE = re.compile(r"^[+-]?(?:\d+(?:\.\d+)?|\.\d+)$")
_FORMULA_TRIGGERS = ("=", "+", "-", "@", "\t", "\r")


def neutralize_formula_cell(val, preserve_numeric: bool = True):
    """
    Escapes spreadsheet formula-triggering prefixes (=, +, -, @, tab, CR) on untrusted strings
    while preserving numeric values, dates, None, and standard Workday codes.
    """
    if val is None or isinstance(val, (int, float, Decimal, datetime.date, datetime.datetime, bool)):
        return val
    s = str(val)
    if not s:
        return s
    stripped = s.lstrip(" ")
    if not stripped:
        return s
    if preserve_numeric and _NUMERIC_STR_RE.match(stripped):
        return s
    if stripped[0] in _FORMULA_TRIGGERS:
        return "'" + s
    return s


# ==============================================================================
# PATH CONTAINMENT & SAFE OUTPUT FILENAME VALIDATION (F-06)
# ==============================================================================
def is_within_root(candidate: str, root: str) -> bool:
    """Verifies candidate path resolves strictly within root using realpath + commonpath."""
    if not candidate or not root:
        return False
    try:
        candidate_real = os.path.realpath(candidate)
        root_real = os.path.realpath(root)
        return os.path.commonpath([candidate_real, root_real]) == root_real
    except (ValueError, TypeError, OSError):
        return False


def sanitize_output_filename(name: str, default_stem: str = "Workday_Journal") -> str:
    """
    Validates a user-supplied output filename server-side.
    Rejects path separators, traversal, NUL bytes, Windows reserved names, and non-.xlsx extensions.
    """
    if name is None or not isinstance(name, str):
        raise UserValidationError("Output filename must be a non-empty string.")
    raw = name.strip()
    if not raw:
        raw = default_stem

    if "\x00" in raw or "/" in raw or "\\" in raw or ".." in raw:
        raise UserValidationError("Invalid output filename: path traversal or directory separators are not allowed.")

    if _INVALID_FILENAME_CHARS_RE.search(raw):
        raise UserValidationError("Invalid output filename: contains unsupported characters.")

    stem, ext = os.path.splitext(raw)
    if ext:
        if ext.lower() != ".xlsx":
            raise UserValidationError("Invalid output filename: only '.xlsx' output files are permitted.")
    else:
        ext = ".xlsx"

    stem = stem.strip().rstrip(". ")
    if not stem or len(stem) > 180:
        raise UserValidationError("Invalid output filename length.")

    if stem.upper() in _WINDOWS_RESERVED_NAMES:
        raise UserValidationError("Invalid output filename: reserved system name is not allowed.")

    return f"{stem}.xlsx"


def sanitize_output_prefix(prefix: str | None) -> str | None:
    """Validates an optional bulk filename prefix (no separators, traversal, or reserved names)."""
    if prefix is None or not str(prefix).strip():
        return None
    raw = str(prefix).strip()
    if raw.lower().endswith(".xlsx"):
        raw = raw[:-5]
    if "\x00" in raw or "/" in raw or "\\" in raw or ".." in raw or _INVALID_FILENAME_CHARS_RE.search(raw):
        raise UserValidationError("Invalid output prefix: contains unsupported characters or path traversal.")
    raw = raw.strip().rstrip(". ")
    if not raw or len(raw) > 80 or raw.upper() in _WINDOWS_RESERVED_NAMES:
        raise UserValidationError("Invalid output prefix.")
    return raw


# ==============================================================================
# UPLOAD & PARSER VALIDATION WITH RESOURCE LIMITS (F-04, Section 4.2)
# ==============================================================================
def validate_extension(filename: str) -> str:
    """Validates that the filename has an allowed extension (.csv or .xlsx)."""
    if not filename or not isinstance(filename, str):
        raise UserValidationError("A valid filename is required.")
    if "\x00" in filename:
        raise UserValidationError("Invalid filename.")
    base = os.path.basename(filename.replace("\\", "/").strip())
    if not base:
        raise UserValidationError("Invalid filename.")
    _, ext = os.path.splitext(base)
    ext_low = ext.lower()
    if ext_low not in ALLOWED_UPLOAD_EXTENSIONS:
        raise UserValidationError(
            f"Unsupported file type '{ext_low or '(none)'}'. Only .xlsx and .csv files are permitted."
        )
    return ext_low


def validate_base64_upload(filename: str, base64_data: str, max_bytes: int | None = None) -> tuple[str, str, bytes]:
    """
    Validates upload filename, extension, Base64 payload size (before and after decode),
    strict Base64 syntax, and non-empty content.
    Returns (display_basename, extension, raw_bytes).
    """
    limit_bytes = MAX_UPLOAD_BYTES if max_bytes is None else max_bytes
    if not isinstance(filename, str) or not filename.strip():
        raise UserValidationError("Filename must be a non-empty string.")
    if not isinstance(base64_data, str) or not base64_data.strip():
        raise UserValidationError("Uploaded file payload is empty or invalid.")

    ext = validate_extension(filename)
    display_name = os.path.basename(filename.replace("\\", "/").strip())

    payload = base64_data.strip()
    if payload.lower().startswith("data:"):
        if ";base64," not in payload[:128].lower():
            raise UserValidationError("Malformed data URL payload.")
        idx = payload.lower().find(";base64,")
        payload = payload[idx + len(";base64,"):]
    elif "," in payload:
        raise UserValidationError("Malformed Base64 payload.")

    # Strip whitespace only before size/syntax validation
    payload_compact = "".join(payload.split())
    if not payload_compact:
        raise UserValidationError("Uploaded file is empty.")

    # Reject oversized Base64 BEFORE decoding to prevent memory exhaustion
    max_b64_chars = ((limit_bytes + 2) // 3) * 4 + 4
    if len(payload_compact) > max_b64_chars:
        limit_mb = round(limit_bytes / (1024 * 1024), 1)
        raise UserValidationError(f"Uploaded file exceeds the maximum allowed size of {limit_mb} MiB.")

    try:
        raw_bytes = base64.b64decode(payload_compact, validate=True)
    except Exception:
        raise UserValidationError("Uploaded file contains invalid Base64 data.")

    if len(raw_bytes) == 0:
        raise UserValidationError("Uploaded file is empty.")
    if len(raw_bytes) > limit_bytes:
        limit_mb = round(limit_bytes / (1024 * 1024), 1)
        raise UserValidationError(f"Uploaded file exceeds the maximum allowed size of {limit_mb} MiB.")

    return display_name, ext, raw_bytes


def validate_xlsx_content(filepath: str) -> None:
    """
    Validates an XLSX file beyond ZIP magic bytes:
    - ZIP archive member count, uncompressed size, compression ratio, zip-slip paths
    - Rejects macros, external links, embedded OLE/ActiveX objects
    - Opens with openpyxl in read_only=True, data_only=True mode and enforces sheet/row/col/cell/time limits
    """
    start_t = time.monotonic()
    if not zipfile.is_zipfile(filepath):
        raise UserValidationError("File is not a valid .xlsx workbook.")

    try:
        with zipfile.ZipFile(filepath, "r") as zf:
            infos = zf.infolist()
            if not infos or len(infos) > MAX_ZIP_MEMBERS:
                raise UserValidationError("Workbook archive exceeds maximum allowed structure limits.")

            total_uncompressed = 0
            total_compressed = 0
            names_lower = set()
            for info in infos:
                name = info.filename
                low = name.replace("\\", "/").lower()
                if name.startswith(("/", "\\")) or ".." in name.replace("\\", "/").split("/"):
                    raise UserValidationError("Workbook archive contains unsafe member paths.")
                for forbidden in _FORBIDDEN_XLSX_PARTS:
                    if forbidden in low:
                        raise UserValidationError(
                            "Workbook contains unsupported features (macros, external links, or embedded objects)."
                        )
                if info.file_size < 0 or info.compress_size < 0:
                    raise UserValidationError("Malformed workbook archive metadata.")
                total_uncompressed += info.file_size
                total_compressed += max(info.compress_size, 1)
                if total_uncompressed > MAX_ZIP_UNCOMPRESSED_BYTES:
                    raise UserValidationError("Workbook uncompressed size exceeds safety limits.")
                if info.file_size > 1024 * 1024 and (info.file_size / max(info.compress_size, 1)) > MAX_ZIP_COMPRESSION_RATIO:
                    raise UserValidationError("Workbook compression ratio exceeds safety limits.")
                names_lower.add(low)

            if "[content_types].xml" not in names_lower or not any(n.startswith("xl/") for n in names_lower):
                raise UserValidationError("File is not a valid OpenXML .xlsx workbook.")
    except UserValidationError:
        raise
    except (zipfile.BadZipFile, zipfile.LargeZipFile, OSError):
        raise UserValidationError("File is corrupted or not a valid .xlsx workbook.")

    # Parse actual workbook structure using openpyxl in read_only/data_only mode
    wb = None
    try:
        wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
        if len(wb.sheetnames) == 0 or len(wb.sheetnames) > MAX_XLSX_SHEETS:
            raise UserValidationError(f"Workbook sheet count exceeds allowed limit ({MAX_XLSX_SHEETS}).")

        for sname in wb.sheetnames:
            ws = wb[sname]
            row_count = 0
            for row in ws.iter_rows(values_only=True):
                row_count += 1
                if row_count > MAX_ROWS:
                    raise UserValidationError(f"Workbook exceeds maximum allowed row count ({MAX_ROWS:,}).")
                if row and len(row) > MAX_COLS:
                    raise UserValidationError(f"Workbook exceeds maximum allowed column count ({MAX_COLS}).")
                if row:
                    for cell_val in row:
                        if isinstance(cell_val, str) and len(cell_val) > MAX_CELL_STR_LEN:
                            raise UserValidationError("Workbook contains a cell exceeding maximum text length.")
                if row_count % 500 == 0 and (time.monotonic() - start_t) > MAX_PARSE_SECONDS:
                    raise UserValidationError("Workbook validation timed out due to excessive complexity.")
    except UserValidationError:
        raise
    except Exception:
        raise UserValidationError("File could not be parsed as a valid .xlsx workbook.")
    finally:
        if wb is not None:
            try:
                wb.close()
            except Exception:
                pass


def validate_csv_content(filepath: str) -> None:
    """
    Validates a CSV file:
    - Rejects binary/NUL bytes
    - Enforces UTF-8 / UTF-8-SIG encoding policy
    - Enforces row/column/field length/parsing time limits
    """
    start_t = time.monotonic()
    try:
        with open(filepath, "rb") as fb:
            head = fb.read(8192)
            if not head:
                raise UserValidationError("CSV file is empty.")
            if b"\x00" in head:
                raise UserValidationError("File appears to be binary, not a valid UTF-8 CSV.")
            # Reject common executable/archive magic headers renamed to .csv
            if head.startswith((b"MZ", b"\x7fELF", b"PK\x03\x04", b"%PDF-")):
                raise UserValidationError("File content does not match a valid CSV text file.")
    except UserValidationError:
        raise
    except OSError:
        raise UserValidationError("CSV file could not be read.")

    prev_limit = csv.field_size_limit()
    try:
        csv.field_size_limit(MAX_CELL_STR_LEN + 1024)
        with open(filepath, "r", encoding="utf-8-sig", newline="") as f:
            reader = csv.reader(f)
            row_count = 0
            for row in reader:
                row_count += 1
                if row_count > MAX_ROWS:
                    raise UserValidationError(f"CSV file exceeds maximum allowed row count ({MAX_ROWS:,}).")
                if len(row) > MAX_COLS:
                    raise UserValidationError(f"CSV file exceeds maximum allowed column count ({MAX_COLS}).")
                for field in row:
                    if "\x00" in field:
                        raise UserValidationError("CSV file contains invalid NUL bytes.")
                    if len(field) > MAX_CELL_STR_LEN:
                        raise UserValidationError("CSV file contains a field exceeding maximum allowed length.")
                if row_count % 500 == 0 and (time.monotonic() - start_t) > MAX_PARSE_SECONDS:
                    raise UserValidationError("CSV validation timed out due to excessive complexity.")
            if row_count == 0:
                raise UserValidationError("CSV file contains no rows.")
    except UserValidationError:
        raise
    except UnicodeDecodeError:
        raise UserValidationError("CSV file is not valid UTF-8 text.")
    except csv.Error:
        raise UserValidationError("File is malformed and could not be parsed as valid CSV.")
    finally:
        try:
            csv.field_size_limit(prev_limit)
        except Exception:
            pass


def validate_file_content(filepath: str, expected_ext: str | None = None, max_bytes: int | None = None) -> str:
    """Validates file existence, size, allowed extension, and actual parsed structure."""
    limit_bytes = MAX_UPLOAD_BYTES if max_bytes is None else max_bytes
    if not filepath or not os.path.isfile(filepath):
        raise UserValidationError("Selected file does not exist.")
    ext = expected_ext.lower() if expected_ext else validate_extension(filepath)
    if ext not in ALLOWED_UPLOAD_EXTENSIONS:
        raise UserValidationError(f"Unsupported file type '{ext}'. Only .xlsx and .csv files are permitted.")
    size = os.path.getsize(filepath)
    if size <= 0:
        raise UserValidationError("File is empty.")
    if size > limit_bytes:
        limit_mb = round(limit_bytes / (1024 * 1024), 1)
        raise UserValidationError(f"File exceeds the maximum allowed size of {limit_mb} MiB.")
    if ext == ".xlsx":
        validate_xlsx_content(filepath)
    elif ext == ".csv":
        validate_csv_content(filepath)
    return ext


def create_private_staged_file(staging_subdir: str, ext: str, data_bytes: bytes | None = None) -> str:
    """
    Creates a uniquely named staged file (uuid4) in a per-user ACL-restricted directory
    using exclusive creation (O_CREAT | O_EXCL) so existing files can never be overwritten.
    """
    ext_low = ext.lower() if ext.startswith(".") else f".{ext.lower()}"
    if ext_low not in ALLOWED_UPLOAD_EXTENSIONS:
        raise UserValidationError(f"Unsupported staging extension '{ext_low}'.")
    stage_dir = get_secure_subdir(staging_subdir)
    for _ in range(10):
        random_name = f"staged_{uuid.uuid4().hex}{ext_low}"
        full_path = os.path.join(stage_dir, random_name)
        flags = os.O_WRONLY | os.O_CREAT | os.O_EXCL
        if hasattr(os, "O_BINARY"):
            flags |= os.O_BINARY
        try:
            fd = os.open(full_path, flags, 0o600)
            try:
                if data_bytes is not None:
                    os.write(fd, data_bytes)
            finally:
                os.close(fd)
            restrict_path_acl(full_path, is_dir=False)
            return full_path
        except FileExistsError:
            continue
    raise RuntimeError("Could not allocate a unique staged file.")


def safe_remove_file(path: str | None) -> bool:
    """Safely removes a single app-staged file if it exists inside our private staging directories."""
    if not path:
        return False
    try:
        staging_root = get_secure_subdir("staging")
        fabric_root = get_secure_subdir("fabric_staging")
        if not (is_within_root(path, staging_root) or is_within_root(path, fabric_root)):
            return False
        if os.path.isfile(path):
            os.remove(path)
            return True
    except Exception:
        pass
    return False


def cleanup_stale_staged_files(max_age_seconds: int = 3600) -> int:
    """Removes stale app-created staged files from previous/crashed sessions. Never touches user files."""
    removed = 0
    now = time.time()
    for subdir in ("staging", "fabric_staging"):
        try:
            d = get_secure_subdir(subdir)
            for fname in os.listdir(d):
                fpath = os.path.join(d, fname)
                if not os.path.isfile(fpath) or not fname.startswith("staged_"):
                    continue
                try:
                    age = now - os.path.getmtime(fpath)
                    if age >= max_age_seconds:
                        os.remove(fpath)
                        removed += 1
                except OSError:
                    pass
        except Exception:
            pass
    return removed


# ==============================================================================
# SERVER-SIDE SELECTION REGISTRY (F-06)
# ==============================================================================
class SelectionRegistry:
    """
    Authoritative server-side registry for file and directory selections.
    Assigns opaque IDs to native file/folder selections, staged uploads, Fabric extracts,
    and app-generated outputs so frontend JavaScript cannot pass arbitrary paths.
    """

    def __init__(self):
        self._lock = threading.RLock()
        self._sources: dict[str, dict] = {}
        self._dirs: dict[str, dict] = {}
        self._outputs: dict[str, dict] = {}
        atexit.register(self.cleanup_all_staged)

    def register_source(self, filepath: str, display_name: str | None = None, created_by_app: bool = False, kind: str = "native_source") -> str:
        real_path = os.path.realpath(filepath)
        validate_file_content(real_path)
        file_id = f"src_{uuid.uuid4().hex}"
        with self._lock:
            self._sources[file_id] = {
                "path": real_path,
                "display_name": display_name or os.path.basename(real_path),
                "created_by_app": bool(created_by_app),
                "kind": kind,
                "ext": os.path.splitext(real_path)[1].lower(),
            }
        return file_id

    def resolve_source(self, file_id: str, revalidate: bool = True) -> dict:
        if not isinstance(file_id, str) or not file_id.startswith("src_"):
            raise UserValidationError("Unauthorized or invalid file reference. Please select the file using the picker.")
        with self._lock:
            entry = self._sources.get(file_id)
            if not entry:
                raise UserValidationError("File reference is not registered or has expired. Please re-select the file.")
            entry_copy = dict(entry)
        if revalidate:
            # TOCTOU protection: re-verify existence, extension, size, and parser validity right before use
            validate_file_content(entry_copy["path"], expected_ext=entry_copy["ext"])
        return entry_copy

    def remove_source(self, file_id: str) -> bool:
        with self._lock:
            entry = self._sources.pop(file_id, None)
        if entry and entry.get("created_by_app"):
            safe_remove_file(entry.get("path"))
            return True
        return entry is not None

    def clear_sources(self) -> int:
        with self._lock:
            entries = list(self._sources.values())
            self._sources.clear()
        removed = 0
        for entry in entries:
            if entry.get("created_by_app") and safe_remove_file(entry.get("path")):
                removed += 1
        return removed

    def register_output_dir(self, dirpath: str, is_default: bool = False) -> str:
        real_dir = os.path.realpath(dirpath)
        os.makedirs(real_dir, exist_ok=True)
        if not os.path.isdir(real_dir):
            raise UserValidationError("Selected destination is not a valid directory.")
        with self._lock:
            for existing_id, meta in self._dirs.items():
                if meta["path"] == real_dir:
                    return existing_id
            dir_id = f"dir_{uuid.uuid4().hex}"
            self._dirs[dir_id] = {"path": real_dir, "is_default": is_default}
        return dir_id

    def resolve_output_dir(self, dir_id: str | None) -> str:
        with self._lock:
            if dir_id is None or str(dir_id).strip() == "":
                for meta in self._dirs.values():
                    if meta.get("is_default"):
                        return meta["path"]
                raise UserValidationError("No approved output directory is registered.")
            if not isinstance(dir_id, str) or not dir_id.startswith("dir_"):
                raise UserValidationError("Unauthorized output directory reference. Please select a folder via the folder picker.")
            meta = self._dirs.get(dir_id)
            if not meta:
                raise UserValidationError("Output directory reference is not registered. Please re-select the folder.")
            real_dir = meta["path"]
        if not os.path.isdir(real_dir):
            os.makedirs(real_dir, exist_ok=True)
        return real_dir

    def register_output_file(self, filepath: str, approved_dir: str) -> str:
        real_path = os.path.realpath(filepath)
        if not is_within_root(real_path, approved_dir):
            raise UserValidationError("Generated output path is outside the approved destination directory.")
        out_id = f"out_{uuid.uuid4().hex}"
        with self._lock:
            self._outputs[out_id] = {"path": real_path, "dir": os.path.realpath(approved_dir)}
        return out_id

    def resolve_open_target(self, target_id: str | None) -> str:
        with self._lock:
            if not target_id:
                for meta in self._dirs.values():
                    if meta.get("is_default"):
                        return meta["path"]
                raise UserValidationError("No authorized output location is available.")
            if not isinstance(target_id, str):
                raise UserValidationError("Invalid target reference.")
            if target_id.startswith("out_"):
                meta = self._outputs.get(target_id)
                if not meta or not os.path.isfile(meta["path"]) or not is_within_root(meta["path"], meta["dir"]):
                    raise UserValidationError("Authorized output file was not found.")
                return meta["path"]
            if target_id.startswith("dir_"):
                meta = self._dirs.get(target_id)
                if not meta or not os.path.isdir(meta["path"]):
                    raise UserValidationError("Authorized destination folder was not found.")
                return meta["path"]
            raise UserValidationError("Unauthorized target path. Only application outputs and selected folders may be opened.")

    def cleanup_all_staged(self) -> None:
        self.clear_sources()


# ==============================================================================
# DENY-BY-DEFAULT PYWEBVIEW NAVIGATION ALLOWLIST (F-05)
# ==============================================================================
def is_allowed_navigation_url(url: str, allowed_html_path: str, allowed_loopback_origin: str | None = None) -> bool:
    """
    Deny-by-default navigation allowlist for the privileged pywebview window.
    Allows ONLY the exact local frontend entry page (and local assets within its directory
    when served from pywebview's loopback origin or exact file URI).
    Rejects remote http/https, javascript:, data:, blob:, vbscript:, and arbitrary file:// paths.
    """
    if not url or not isinstance(url, str):
        return False
    raw = url.strip()
    parsed = urllib.parse.urlparse(raw)
    scheme = (parsed.scheme or "").lower()

    if scheme in ("javascript", "data", "blob", "vbscript", "ftp", "ws", "wss", "mailto"):
        return False

    allowed_html_real = os.path.realpath(allowed_html_path)
    allowed_frontend_dir = os.path.dirname(allowed_html_real)

    if scheme == "file":
        # Reject remote UNC hosts on file:// URLs
        if parsed.netloc and parsed.netloc.lower() not in ("", "localhost"):
            return False
        path_part = urllib.parse.unquote(parsed.path or "")
        # On Windows, file:///C:/... has leading slash before drive letter
        if os.name == "nt" and len(path_part) >= 3 and path_part[0] == "/" and path_part[2] == ":":
            path_part = path_part[1:]
        candidate_real = os.path.realpath(path_part)
        # Allow only the exact application HTML file (or static assets inside frontend_dir)
        if os.path.normcase(candidate_real) == os.path.normcase(allowed_html_real):
            return True
        return False

    if scheme in ("http", "https"):
        if allowed_loopback_origin:
            allowed_parsed = urllib.parse.urlparse(allowed_loopback_origin)
            if (
                scheme == allowed_parsed.scheme.lower()
                and (parsed.hostname or "").lower() in ("127.0.0.1", "localhost")
                and parsed.port == allowed_parsed.port
                and (parsed.path in ("", "/", "/index.html"))
            ):
                return True
        return False

    return False
