import csv
import datetime
from decimal import Decimal
import json
import os
import re
import struct
import time

try:
    import pyodbc
except ImportError:
    pyodbc = None

try:
    import msal
except ImportError:
    msal = None

try:
    from msal_extensions import FilePersistenceWithDataProtection, PersistedTokenCache
except ImportError:
    FilePersistenceWithDataProtection = None
    PersistedTokenCache = None

try:
    import keyring
    from keyring.errors import PasswordDeleteError
except ImportError:
    keyring = None
    PasswordDeleteError = Exception

from security_utils import (
    CredentialStoreError,
    KEYRING_SERVICE,
    UserValidationError,
    create_private_staged_file,
    get_secure_subdir,
    get_security_logger,
    neutralize_formula_cell,
    restrict_path_acl,
    safe_error,
)

# Official Microsoft first-party public client ID (same as Azure CLI / azure-identity InteractiveBrowserCredential)
FABRIC_PUBLIC_CLIENT_ID = "04b07795-8ddb-461a-bbee-02f9e1bf7b46"
FABRIC_AUTHORITY = "https://login.microsoftonline.com/organizations"
FABRIC_SQL_SCOPES = ["https://database.windows.net/.default"]
SQL_COPT_SS_ACCESS_TOKEN = 1256

DEFAULT_WORKSPACE = "OneView-Prod"
DEFAULT_DATABASE = "wh_oneview"
DEFAULT_AUTH_MODE = "ActiveDirectoryInteractive"

SUPPORTED_AUTH_MODES = [
    ("ActiveDirectoryInteractive", "Microsoft Entra ID — Interactive SSO (Browser Login)"),
    ("ActiveDirectoryIntegrated", "Microsoft Entra ID — Integrated Windows SSO"),
    ("ActiveDirectoryServicePrincipal", "Microsoft Entra ID — Service Principal (Client ID + Secret)"),
    ("SqlPassword", "SQL Authentication (Username + Password)"),
]
_VALID_AUTH_MODE_IDS = frozenset(m[0] for m in SUPPORTED_AUTH_MODES)
_CONN_STR_UNSAFE_RE = re.compile(r"[;\r\n\x00{}]")

DEFAULT_COMPANIES = [
    {"company_key": 1, "company_code": "01", "label": "LE01 (CompanyKey 1 / Code 01)"},
    {"company_key": 2, "company_code": "02", "label": "LE02 (CompanyKey 2 / Code 02)"},
    {"company_key": 3, "company_code": "03", "label": "LE03 (CompanyKey 3 / Code 03)"},
    {"company_key": 4, "company_code": "04", "label": "LE04 (CompanyKey 4 / Code 04)"},
    {"company_key": 5, "company_code": "05", "label": "LE05 (CompanyKey 5 / Code 05)"},
    {"company_key": 6, "company_code": "06", "label": "LE06 (CompanyKey 6 / Code 06)"},
    {"company_key": 7, "company_code": "07", "label": "LE07 (CompanyKey 7 / Code 07)"},
    {"company_key": 8, "company_code": "08", "label": "LE08 (CompanyKey 8 / Code 08)"},
]

# Exact T-SQL query located in Microsoft Fabric > OneView-Prod > wh_oneview
# Uses strict parameter placeholders (?) — never concatenate user inputs into SQL (Section 4.3)
FABRIC_GL_QUERY_SQL = """
SET NOCOUNT ON;

DECLARE @CompanyKey INT = ?;
DECLARE @CompanyCode VARCHAR(2) = ?;
DECLARE @FromFiscalYearPeriod INT = ?;
DECLARE @ToFiscalYearPeriod INT = ?;

WITH GLActivity AS
(
    SELECT
        CONCAT(
            cm.CompanyCode,
            '-',
            CASE
                WHEN CHARINDEX(
                    '-',
                    ga.JournalSequenceNumber,
                    CHARINDEX('-', ga.JournalSequenceNumber) + 1
                ) > 0
                THEN LEFT(
                    ga.JournalSequenceNumber,
                    CHARINDEX(
                        '-',
                        ga.JournalSequenceNumber,
                        CHARINDEX('-', ga.JournalSequenceNumber) + 1
                    ) - 1
                )
                ELSE ga.JournalSequenceNumber
            END
        ) AS JournalKey,

        cm.CompanyCode,

        TRY_CONVERT(DATE, fc.DayDate, 105) AS AccountingDate,

        'USD' AS CurrencyCode,

        CASE
            WHEN CHARINDEX(
                '-',
                ga.JournalSequenceNumber,
                CHARINDEX('-', ga.JournalSequenceNumber) + 1
            ) > 0
            THEN LEFT(
                ga.JournalSequenceNumber,
                CHARINDEX(
                    '-',
                    ga.JournalSequenceNumber,
                    CHARINDEX('-', ga.JournalSequenceNumber) + 1
                ) - 1
            )
            ELSE ga.JournalSequenceNumber
        END AS JournalEntryMemo,

        tru.TruSourceAccountNumber,

        ga.DebitAmount,
        ga.CreditAmount,

        ga.JournalDescription AS LineMemo,

        cc.CostCenterCode,

        TRY_CAST(
            PARSENAME(
                REPLACE(ga.JournalSequenceNumber, '-', '.'),
                1
            ) AS BIGINT
        ) AS SourceLineOrder,

        CAST(
            ga.JournalSequenceNumber AS VARCHAR(250)
        ) AS SourceLineID,

        'GLActivity' AS RecordSource

    FROM [gold].[FactGLActivity] AS ga

    INNER JOIN [gold].[DimChartofAccountsTruSource] AS tru
        ON tru.TruSourceAccountKey = ga.TruSourceAccountKey

    INNER JOIN [gold].[DimCostCenter] AS cc
        ON cc.CostCenterKey = ga.CostCenterKey

    INNER JOIN [gold].[DimFiscalCalendar] AS fc
        ON fc.DateKey = ga.PostingDateKey

    INNER JOIN [gold].[DimCompany] AS cm
        ON cm.CompanyKey = ga.CompanyKey

    WHERE ga.CompanyKey = @CompanyKey
      AND cm.CompanyCode = @CompanyCode
      AND fc.FiscalYearPeriod BETWEEN
          @FromFiscalYearPeriod AND @ToFiscalYearPeriod
),

GLAdjustments AS
(
    SELECT
        CONCAT(
            adj.CompanyCode,
            '-',
            adj.JournalEntryNumber
        ) AS JournalKey,

        adj.CompanyCode,

        adj.AccountingDate,

        adj.CurrencyCode,

        adj.JournalDescription AS JournalEntryMemo,

        adj.TruSourceAccountNumber,

        adj.DebitAmount,
        adj.CreditAmount,

        adj.JournalDescription AS LineMemo,

        adj.CostCenterCode,

        adj.AdjustmentLineId AS SourceLineOrder,

        CAST(
            adj.AdjustmentLineId AS VARCHAR(250)
        ) AS SourceLineID,

        'GLAdjustments' AS RecordSource

    FROM [gold].[FactWDAdaptiveGLAdjustments] AS adj

    INNER JOIN [gold].[DimFiscalCalendar] AS fc
        ON TRY_CONVERT(DATE, fc.DayDate, 105)
           = adj.AccountingDate

    WHERE adj.CompanyCode = @CompanyCode
      AND fc.FiscalYearPeriod BETWEEN
          @FromFiscalYearPeriod AND @ToFiscalYearPeriod
),

CombinedGL AS
(
    SELECT
        JournalKey,
        CompanyCode,
        AccountingDate,
        CurrencyCode,
        JournalEntryMemo,
        TruSourceAccountNumber,
        DebitAmount,
        CreditAmount,
        LineMemo,
        CostCenterCode,
        SourceLineOrder,
        SourceLineID,
        RecordSource
    FROM GLActivity

    UNION ALL

    SELECT
        JournalKey,
        CompanyCode,
        AccountingDate,
        CurrencyCode,
        JournalEntryMemo,
        TruSourceAccountNumber,
        DebitAmount,
        CreditAmount,
        LineMemo,
        CostCenterCode,
        SourceLineOrder,
        SourceLineID,
        RecordSource
    FROM GLAdjustments
),

NumberedGL AS
(
    SELECT
        *,

        DENSE_RANK() OVER
        (
            ORDER BY JournalKey
        ) AS HeaderKey,

        ROW_NUMBER() OVER
        (
            PARTITION BY JournalKey
            ORDER BY
                SourceLineOrder,
                SourceLineID
        ) AS RowID

    FROM CombinedGL
)

SELECT
    gl.JournalKey AS [JournalKey],

    gl.JournalKey AS [AccountingJournalID],

    '' AS [AccountingJournalReferenceID],

    'Y' AS [Submit],

    'N' AS [AddOnlyJournal],

    '' AS [JournalNumber],

    gl.HeaderKey AS [HeaderKey],

    'Organization_Reference_ID'
        AS [CompanyReferenceIDType],

    CONCAT('LE', gl.CompanyCode)
        AS [CompanyReferenceID],

    gl.CurrencyCode AS [Currency],

    'ACTUALS' AS [LedgerType],

    '' AS [BookCode],

    CONVERT(
        VARCHAR(10),
        gl.AccountingDate,
        23
    ) AS [AccountingDate],

    'Conversion' AS [JournalSource],

    0 AS [Record_Quantity],

    gl.JournalEntryMemo AS [JournalEntryMemo],

    '' AS [OptionalBalancingWorktags_Business_Unit_ID],

    '' AS [JournalExternalReferenceID],

    gl.RowID AS [ROW_ID],

    CASE
        WHEN gl.RecordSource = 'GLActivity'
        THEN gl.SourceLineOrder
        ELSE gl.RowID
    END AS [LineOrder],

    '' AS [LineCompanyReferenceIDType],

    CONCAT('LE', gl.CompanyCode)
        AS [LineCompanyReferenceID],

    'Account_Set_ID'
        AS [LedgerAccountReferenceID_ParentIDType],

    'TruSource'
        AS [LedgerAccountReferenceID_ParentID],

    'Ledger_Account_ID'
        AS [LedgerAccountReferenceIDType],

    gl.TruSourceAccountNumber
        AS [LedgerAccountReference],

    CASE
        WHEN CHARINDEX('_', gl.TruSourceAccountNumber) > 0
        THEN LEFT(
            gl.TruSourceAccountNumber,
            CHARINDEX('_', gl.TruSourceAccountNumber) - 1
        )
        ELSE gl.TruSourceAccountNumber
    END AS [LedgerAccountReferenceID],

    CASE
        WHEN gl.TruSourceAccountNumber
             LIKE '%[_][0-9][0-9][_][0-9][0-9]'
        THEN CONCAT(
            'LE',
            RIGHT(gl.TruSourceAccountNumber, 2)
        )
        ELSE ''
    END AS [IntercompanyAffiliate],

    gl.DebitAmount AS [DebitAmount],

    gl.CreditAmount AS [CreditAmount],

    gl.CurrencyCode AS [LineCurrency],

    gl.LineMemo AS [LineMemo],

    '' AS [JournalLineExternalReferenceID],

    '' AS [BudgetDate],

    gl.CostCenterCode
        AS [Worktag_Cost_Center_Reference_ID],

    '' AS [Worktag_Spend_Category_ID],

    '' AS [Worktag_Business_Unit_ID],

    '' AS [Worktag_Region_Reference_ID],

    '' AS [Worktag_Custom_Organization_Reference_ID],

    '' AS [Worktag_Custom_Worktag_4_ID],

    '' AS [Worktag_Custom_Worktag_5_ID],

    '' AS [Worktag_Custom_Worktag_1_ID],

    '' AS [Worktag_Revenue_Category_ID],

    '' AS [Worktag_Bank_Account_ID],

    '' AS [Worktag_Loan_ID],

    '' AS [Worktag_Custom_Worktag_2_ID]

FROM NumberedGL AS gl

ORDER BY
    [AccountingJournalID],
    [ROW_ID];
"""

logger = get_security_logger("fabric_connector")


def _get_config_file_path() -> str:
    return os.path.join(get_secure_subdir("config"), "fabric_config.json")


def _get_dpapi_token_cache_path() -> str:
    return os.path.join(get_secure_subdir("cache"), "fabric_msal_cache.dpapi")


def _get_legacy_plaintext_cache_path() -> str:
    return os.path.join(os.path.abspath("."), "fabric_token_cache.bin")


def _get_legacy_config_path() -> str:
    return os.path.join(os.path.abspath("."), "fabric_config.json")


def _secret_account_name(auth_mode: str) -> str:
    safe_mode = re.sub(r"[^a-zA-Z0-9_]", "", (auth_mode or DEFAULT_AUTH_MODE).lower())
    return f"fabric_secret_{safe_mode}"


def _require_keyring():
    if keyring is None:
        raise CredentialStoreError(
            "Windows Credential Manager backend ('keyring') is not installed. "
            "Plaintext credential storage is disabled."
        )
    return keyring


def save_fabric_secret(auth_mode: str, secret: str) -> None:
    kr = _require_keyring()
    account = _secret_account_name(auth_mode)
    try:
        kr.set_password(KEYRING_SERVICE, account, secret)
    except Exception as exc:
        logger.error("event=fabric_secret_save_failed auth_mode=%s exc_type=%s", auth_mode, type(exc).__name__)
        raise CredentialStoreError(
            "Unable to save Fabric secret in Windows Credential Manager. Plaintext fallback is disabled."
        ) from exc


def load_fabric_secret(auth_mode: str) -> str | None:
    if keyring is None:
        return None
    account = _secret_account_name(auth_mode)
    try:
        val = keyring.get_password(KEYRING_SERVICE, account)
        return val.strip() if isinstance(val, str) and val.strip() else None
    except Exception as exc:
        logger.error("event=fabric_secret_load_failed auth_mode=%s exc_type=%s", auth_mode, type(exc).__name__)
        return None


def delete_fabric_secret(auth_mode: str) -> None:
    if keyring is None:
        return
    account = _secret_account_name(auth_mode)
    try:
        keyring.delete_password(KEYRING_SERVICE, account)
    except PasswordDeleteError:
        pass
    except Exception as exc:
        logger.error("event=fabric_secret_delete_failed auth_mode=%s exc_type=%s", auth_mode, type(exc).__name__)


def _serialize_cell(val):
    """Converts SQL driver values to clean CSV strings with formula-injection neutralization (4.1)."""
    if val is None:
        return ""
    if isinstance(val, Decimal):
        return format(val, "f")
    if isinstance(val, (int, float)):
        return str(val)
    if isinstance(val, datetime.datetime):
        return val.strftime("%Y-%m-%d")
    if isinstance(val, datetime.date):
        return val.strftime("%Y-%m-%d")
    return neutralize_formula_cell(str(val), preserve_numeric=True)


def detect_odbc_driver():
    """Finds the best installed Microsoft SQL Server ODBC driver on Windows."""
    if pyodbc is None:
        return None, []
    try:
        installed = list(pyodbc.drivers())
    except Exception:
        installed = []
    preferred = [
        "ODBC Driver 18 for SQL Server",
        "ODBC Driver 17 for SQL Server",
        "SQL Server Native Client 11.0",
        "SQL Server",
    ]
    for drv in preferred:
        if drv in installed:
            return drv, installed
    return (installed[0] if installed else None), installed


def _validate_conn_field(name: str, value: str, allow_empty: bool = False) -> str:
    cleaned = str(value or "").strip()
    if not cleaned:
        if allow_empty:
            return ""
        raise UserValidationError(f"Fabric {name} is required.")
    if _CONN_STR_UNSAFE_RE.search(cleaned):
        raise UserValidationError(f"Fabric {name} contains disallowed characters.")
    return cleaned


class FabricConnector:
    """Manages hardened Fabric config, DPAPI MSAL cache, and parameterized T-SQL queries."""

    def __init__(self):
        self._config_path = _get_config_file_path()
        self._cache_path = _get_dpapi_token_cache_path()
        self._migration_notice = None
        self._config = self._load_config()
        self._migrate_legacy_files()
        self._persistence = None
        self._token_cache = None

    def _build_protected_token_cache(self):
        """
        F-03: Builds a Windows DPAPI-protected MSAL persistent token cache via msal-extensions.
        Fails closed if DPAPI persistence cannot be initialized (never falls back to plaintext files).
        """
        if msal is None:
            raise CredentialStoreError("MSAL package is not installed.")
        if FilePersistenceWithDataProtection is None or PersistedTokenCache is None:
            raise CredentialStoreError(
                "MSAL Extensions DPAPI persistence ('msal-extensions') is not available. "
                "Unencrypted token-cache storage is disabled."
            )
        try:
            cache_dir = os.path.dirname(self._cache_path)
            os.makedirs(cache_dir, exist_ok=True)
            restrict_path_acl(cache_dir, is_dir=True)
            persistence = FilePersistenceWithDataProtection(self._cache_path)
            token_cache = PersistedTokenCache(persistence)
            if os.path.exists(self._cache_path):
                restrict_path_acl(self._cache_path, is_dir=False)
            self._persistence = persistence
            self._token_cache = token_cache
            return token_cache
        except Exception as exc:
            logger.error("event=dpapi_token_cache_init_failed exc_type=%s", type(exc).__name__)
            raise CredentialStoreError(
                "Unable to initialize Windows DPAPI-protected MSAL token cache. "
                "Plaintext token storage is disabled."
            ) from exc

    def _clear_token_cache(self):
        """Removes the DPAPI-protected token cache on logout or account change."""
        self._token_cache = None
        self._persistence = None
        for path in (self._cache_path, f"{self._cache_path}.lockfile", _get_legacy_plaintext_cache_path()):
            if os.path.exists(path):
                try:
                    os.remove(path)
                except OSError:
                    pass

    def _load_config(self) -> dict:
        cfg = {
            "workspace": os.environ.get("FABRIC_WORKSPACE", DEFAULT_WORKSPACE).strip() or DEFAULT_WORKSPACE,
            "database": os.environ.get("FABRIC_DATABASE", DEFAULT_DATABASE).strip() or DEFAULT_DATABASE,
            "server": os.environ.get("FABRIC_SQL_ENDPOINT", "").strip(),
            "auth_mode": os.environ.get("FABRIC_AUTH_MODE", DEFAULT_AUTH_MODE).strip() or DEFAULT_AUTH_MODE,
            "username": os.environ.get("FABRIC_USERNAME", "").strip(),
        }
        if cfg["auth_mode"] not in _VALID_AUTH_MODE_IDS:
            cfg["auth_mode"] = DEFAULT_AUTH_MODE

        if os.path.isfile(self._config_path):
            try:
                with open(self._config_path, "r", encoding="utf-8") as f:
                    saved = json.load(f)
                if isinstance(saved, dict):
                    for k in ("workspace", "database", "server", "auth_mode", "username"):
                        if saved.get(k) is not None and str(saved.get(k)).strip() != "":
                            cfg[k] = str(saved[k]).strip()
                    if cfg["auth_mode"] not in _VALID_AUTH_MODE_IDS:
                        cfg["auth_mode"] = DEFAULT_AUTH_MODE
            except Exception:
                pass
        return cfg

    def _persist_non_secret_config(self) -> None:
        safe_payload = {
            "workspace": self._config.get("workspace", DEFAULT_WORKSPACE),
            "database": self._config.get("database", DEFAULT_DATABASE),
            "server": self._config.get("server", ""),
            "auth_mode": self._config.get("auth_mode", DEFAULT_AUTH_MODE),
            "username": self._config.get("username", ""),
            "credential_ref": f"keyring:{KEYRING_SERVICE}/{_secret_account_name(self._config.get('auth_mode', DEFAULT_AUTH_MODE))}",
        }
        os.makedirs(os.path.dirname(self._config_path), exist_ok=True)
        with open(self._config_path, "w", encoding="utf-8") as f:
            json.dump(safe_payload, f, indent=2)
        restrict_path_acl(self._config_path, is_dir=False)

    def _migrate_legacy_files(self) -> None:
        # 1. Remove legacy plaintext fabric_token_cache.bin (F-03)
        legacy_cache = _get_legacy_plaintext_cache_path()
        if os.path.isfile(legacy_cache):
            try:
                os.remove(legacy_cache)
                logger.info("event=removed_legacy_plaintext_token_cache")
            except OSError:
                logger.warning("event=failed_removing_legacy_plaintext_token_cache")

        # 2. Migrate legacy fabric_config.json (F-02): move any secret to Credential Manager, strip from JSON
        for cand in (_get_legacy_config_path(), self._config_path):
            if not os.path.isfile(cand):
                continue
            try:
                with open(cand, "r", encoding="utf-8") as f:
                    saved = json.load(f)
            except Exception:
                continue
            if not isinstance(saved, dict):
                continue

            migrated_fields = False
            legacy_auth_mode = str(saved.get("auth_mode") or "").strip()
            if legacy_auth_mode in _VALID_AUTH_MODE_IDS:
                self._config["auth_mode"] = legacy_auth_mode
                migrated_fields = True
            for k in ("workspace", "database", "server", "username"):
                if not self._config.get(k) and saved.get(k) is not None and str(saved.get(k)).strip():
                    self._config[k] = str(saved[k]).strip()
                    migrated_fields = True

            legacy_secret = str(saved.get("secret", "") or "").strip()
            if "secret" in saved:
                if legacy_secret:
                    try:
                        target_auth = legacy_auth_mode if legacy_auth_mode in _VALID_AUTH_MODE_IDS else self._config.get("auth_mode", DEFAULT_AUTH_MODE)
                        save_fabric_secret(target_auth, legacy_secret)
                        saved.pop("secret", None)
                        saved["credential_ref"] = f"keyring:{KEYRING_SERVICE}/{_secret_account_name(target_auth)}"
                        with open(cand, "w", encoding="utf-8") as f:
                            json.dump(saved, f, indent=2)
                        self._persist_non_secret_config()
                        self._migration_notice = "Migrated Fabric secret to Windows Credential Manager."
                        logger.info("event=fabric_secret_migrated_to_keyring")
                    except Exception as exc:
                        self._migration_notice = (
                            "Failed to migrate legacy Fabric secret into Windows Credential Manager. "
                            "Please remove fabric_config.json and re-enter credentials."
                        )
                        logger.error("event=fabric_secret_migration_failed exc_type=%s", type(exc).__name__)
                else:
                    saved.pop("secret", None)
                    try:
                        with open(cand, "w", encoding="utf-8") as f:
                            json.dump(saved, f, indent=2)
                    except OSError:
                        pass
            elif migrated_fields and not os.path.isfile(self._config_path):
                try:
                    self._persist_non_secret_config()
                except OSError:
                    pass

    def _has_secret(self) -> bool:
        auth_mode = self._config.get("auth_mode", DEFAULT_AUTH_MODE)
        if load_fabric_secret(auth_mode):
            return True
        return bool(os.environ.get("FABRIC_SECRET", "").strip())

    def _resolve_secret_for_connection(self, auth_mode: str) -> str:
        """Reads secret from Windows Credential Manager only when needed for connection construction."""
        sec = load_fabric_secret(auth_mode)
        if sec:
            return sec
        env_sec = os.environ.get("FABRIC_SECRET", "").strip()
        return env_sec

    def save_config(self, server=None, database=None, workspace=None, auth_mode=None, username=None, secret=None):
        """
        Persists non-secret Fabric connection settings in restricted JSON and stores
        any secret/password ONLY in Windows Credential Manager (never plaintext JSON).
        """
        if server is not None:
            clean_srv = str(server).strip()
            if clean_srv.lower().startswith("tcp:"):
                clean_srv = clean_srv[4:].strip()
            self._config["server"] = _validate_conn_field("server", clean_srv, allow_empty=True)
        if database is not None and str(database).strip():
            self._config["database"] = _validate_conn_field("database", database)
        if workspace is not None and str(workspace).strip():
            self._config["workspace"] = _validate_conn_field("workspace", workspace)
        if auth_mode is not None and str(auth_mode).strip():
            am = str(auth_mode).strip()
            if am not in _VALID_AUTH_MODE_IDS:
                raise UserValidationError("Unsupported Fabric authentication mode.")
            if am != self._config.get("auth_mode"):
                self._clear_token_cache()
            self._config["auth_mode"] = am
        if username is not None:
            new_user = _validate_conn_field("username", username, allow_empty=True)
            if new_user != self._config.get("username", ""):
                self._clear_token_cache()
            self._config["username"] = new_user

        active_auth = self._config.get("auth_mode", DEFAULT_AUTH_MODE)
        if secret is not None:
            sec_str = str(secret).strip()
            if sec_str != "__UNCHANGED__":
                if sec_str == "":
                    delete_fabric_secret(active_auth)
                else:
                    if "\x00" in sec_str or "\r" in sec_str or "\n" in sec_str:
                        raise UserValidationError("Fabric secret contains invalid control characters.")
                    save_fabric_secret(active_auth, sec_str)

        self._persist_non_secret_config()
        logger.info("event=fabric_config_saved auth_mode=%s", active_auth)
        return True

    def logout(self) -> bool:
        """Clears persisted DPAPI MSAL token cache and deletes stored Fabric credentials."""
        self._clear_token_cache()
        for mode_id, _ in SUPPORTED_AUTH_MODES:
            delete_fabric_secret(mode_id)
        logger.info("event=fabric_logout_completed")
        return True

    def get_status(self) -> dict:
        driver, installed = detect_odbc_driver()
        srv = self._config.get("server", "")
        return {
            "pyodbc_installed": pyodbc is not None,
            "odbc_driver": driver,
            "installed_drivers": installed,
            "configured": bool(srv),
            "workspace": self._config.get("workspace", DEFAULT_WORKSPACE),
            "database": self._config.get("database", DEFAULT_DATABASE),
            "server": srv,
            "auth_mode": self._config.get("auth_mode", DEFAULT_AUTH_MODE),
            "username": self._config.get("username", ""),
            "has_secret": self._has_secret(),
            "storage_backend": "Windows Credential Manager + DPAPI Token Cache",
            "default_companies": DEFAULT_COMPANIES,
            "auth_modes": [{"id": m[0], "label": m[1]} for m in SUPPORTED_AUTH_MODES],
            "migration_notice": self._migration_notice,
        }

    def _acquire_interactive_token(self, force_refresh=False):
        """Acquires an Entra ID access token using DPAPI-protected MSAL Extensions cache."""
        if msal is None:
            return None
        if force_refresh:
            self._clear_token_cache()
        if self._token_cache is None:
            self._token_cache = self._build_protected_token_cache()

        app = msal.PublicClientApplication(
            client_id=FABRIC_PUBLIC_CLIENT_ID,
            authority=FABRIC_AUTHORITY,
            token_cache=self._token_cache,
        )

        login_hint = (self._config.get("username") or "").strip() or None
        result = None

        if not force_refresh:
            accounts = app.get_accounts(username=login_hint) if login_hint else app.get_accounts()
            if accounts:
                result = app.acquire_token_silent(FABRIC_SQL_SCOPES, account=accounts[0])

        if not result or "access_token" not in result:
            result = app.acquire_token_interactive(
                scopes=FABRIC_SQL_SCOPES,
                login_hint=login_hint,
                timeout=120,
            )

        if os.path.exists(self._cache_path):
            restrict_path_acl(self._cache_path, is_dir=False)

        if not result or "access_token" not in result:
            logger.error("event=msal_token_acquire_failed error=%s", (result or {}).get("error", "unknown"))
            raise RuntimeError("Microsoft Entra ID sign-in was cancelled or failed.")

        return result["access_token"]

    def _build_token_struct(self, access_token):
        token_bytes = access_token.encode("utf-16-le")
        return struct.pack(f"<I{len(token_bytes)}s", len(token_bytes), token_bytes)

    def _build_base_connection_string(self, timeout=30):
        if pyodbc is None:
            raise UserValidationError("Microsoft SQL ODBC driver support ('pyodbc') is not installed.")
        driver, _ = detect_odbc_driver()
        if not driver:
            raise UserValidationError(
                "Microsoft ODBC Driver 18 (or 17) for SQL Server was not found on this PC."
            )
        server = _validate_conn_field("server", self._config.get("server", ""))
        database = _validate_conn_field("database", self._config.get("database") or DEFAULT_DATABASE)
        return ";".join([
            f"DRIVER={{{driver}}}",
            f"SERVER={server}",
            f"DATABASE={database}",
            "Encrypt=yes",
            "TrustServerCertificate=no",
            f"Connection Timeout={int(timeout)}",
        ])

    def _build_connection_string(self):
        base_str = self._build_base_connection_string(timeout=30)
        auth_mode = (self._config.get("auth_mode") or DEFAULT_AUTH_MODE).strip()
        if auth_mode not in _VALID_AUTH_MODE_IDS:
            raise UserValidationError("Unsupported Fabric authentication mode.")

        username = _validate_conn_field("username", self._config.get("username", ""), allow_empty=True)
        parts = [base_str]
        if auth_mode == "ActiveDirectoryInteractive":
            parts.append("Authentication=ActiveDirectoryInteractive")
            if username:
                parts.append(f"UID={username}")
        elif auth_mode == "ActiveDirectoryIntegrated":
            parts.append("Authentication=ActiveDirectoryIntegrated")
        elif auth_mode == "ActiveDirectoryServicePrincipal":
            secret = self._resolve_secret_for_connection(auth_mode)
            if not username or not secret:
                raise UserValidationError("Service Principal authentication requires both Client ID and Client Secret.")
            parts.append("Authentication=ActiveDirectoryServicePrincipal")
            parts.append(f"UID={username}")
            parts.append(f"PWD={{{secret.replace('}', '}}')}}}")
        elif auth_mode == "SqlPassword":
            secret = self._resolve_secret_for_connection(auth_mode)
            if not username or not secret:
                raise UserValidationError("SQL Authentication requires both Username and Password.")
            parts.append(f"UID={username}")
            parts.append(f"PWD={{{secret.replace('}', '}}')}}}")

        return ";".join(parts)

    def _connect(self, timeout=30):
        auth_mode = (self._config.get("auth_mode") or DEFAULT_AUTH_MODE).strip()
        if auth_mode == "ActiveDirectoryInteractive" and msal is not None:
            base_conn_str = self._build_base_connection_string(timeout=timeout)
            access_token = self._acquire_interactive_token(force_refresh=False)
            token_struct = self._build_token_struct(access_token)
            try:
                return pyodbc.connect(
                    base_conn_str,
                    attrs_before={SQL_COPT_SS_ACCESS_TOKEN: token_struct},
                    timeout=timeout,
                )
            except Exception as first_err:
                err_txt = str(first_err).lower()
                if any(k in err_txt for k in ("token", "expired", "login failed", "fa004", "18456")):
                    access_token = self._acquire_interactive_token(force_refresh=True)
                    token_struct = self._build_token_struct(access_token)
                    return pyodbc.connect(
                        base_conn_str,
                        attrs_before={SQL_COPT_SS_ACCESS_TOKEN: token_struct},
                        timeout=timeout,
                    )
                raise

        conn_str = self._build_connection_string()
        return pyodbc.connect(conn_str, timeout=timeout)

    def test_connection(self):
        """Tests live connectivity to Microsoft Fabric warehouse (returns generic safe errors)."""
        start_t = time.time()
        try:
            with self._connect(timeout=30) as conn:
                cur = conn.cursor()
                cur.execute("SELECT DB_NAME() AS CurrentDB, SYSTEM_USER AS LoginUser")
                row = cur.fetchone()
                db_name = row[0] if row else self._config.get("database")
                elapsed = round(time.time() - start_t, 2)
                return {
                    "success": True,
                    "database": str(db_name),
                    "elapsed_seconds": elapsed,
                    "message": f"Connected to {db_name} ({elapsed}s)",
                }
        except Exception as e:
            return safe_error(
                "fabric_test_connection",
                e,
                "Unable to connect to Microsoft Fabric. Verify your endpoint, authentication, and network.",
            )

    def fetch_companies(self):
        """Fetches live CompanyKey & CompanyCode list from [gold].[DimCompany] in Fabric."""
        try:
            with self._connect(timeout=30) as conn:
                cur = conn.cursor()
                cur.execute(
                    "SELECT DISTINCT CompanyKey, CompanyCode FROM [gold].[DimCompany] "
                    "WHERE CompanyCode IS NOT NULL ORDER BY CompanyKey"
                )
                companies = []
                for row in cur.fetchall():
                    ckey = int(row[0])
                    ccode = str(row[1]).strip().zfill(2)
                    companies.append({
                        "company_key": ckey,
                        "company_code": ccode,
                        "label": f"LE{ccode} (CompanyKey {ckey} / Code {ccode})",
                    })
                if not companies:
                    return {"success": True, "companies": DEFAULT_COMPANIES, "live": False}
                return {"success": True, "companies": companies, "live": True}
        except Exception as e:
            err = safe_error(
                "fabric_fetch_companies",
                e,
                "Unable to load company list from Microsoft Fabric. Check connection settings.",
            )
            return {**err, "companies": DEFAULT_COMPANIES}

    def execute_journal_query(self, company_key, company_code, from_year, from_period, to_year=None, to_period=None):
        """
        Executes the parameterized OneView-Prod wh_oneview GL query and stages the result
        into a per-user ACL-restricted private file with a random server-side name (F-08).
        """
        try:
            c_key = int(company_key)
        except (TypeError, ValueError):
            raise UserValidationError("Invalid CompanyKey.")
        if c_key < 1 or c_key > 999999:
            raise UserValidationError("CompanyKey is out of allowed range.")

        c_code = str(company_code).strip()
        if c_code.upper().startswith("LE"):
            c_code = c_code[2:]
        if not c_code.isdigit() or len(c_code) > 2:
            raise UserValidationError("Invalid CompanyCode.")
        c_code = c_code.zfill(2)

        try:
            fy_from = int(from_year)
            fp_from = int(from_period)
            fy_to = int(to_year) if to_year not in (None, "") else fy_from
            fp_to = int(to_period) if to_period not in (None, "") else fp_from
        except (TypeError, ValueError):
            raise UserValidationError("Invalid fiscal year or period.")

        if not (2000 <= fy_from <= 2100) or not (2000 <= fy_to <= 2100):
            raise UserValidationError("Fiscal year is out of valid range.")
        if not (1 <= fp_from <= 12) or not (1 <= fp_to <= 12):
            raise UserValidationError("Fiscal period must be between 01 and 12.")

        from_fyp = fy_from * 100 + fp_from
        to_fyp = fy_to * 100 + fp_to
        if from_fyp > to_fyp:
            raise UserValidationError(f"From Period ({from_fyp}) cannot be later than To Period ({to_fyp}).")

        start_t = time.time()
        with self._connect(timeout=60) as conn:
            cur = conn.cursor()
            cur.execute(FABRIC_GL_QUERY_SQL, (c_key, c_code, from_fyp, to_fyp))

            while cur.description is None and cur.nextset():
                pass

            if cur.description is None:
                raise RuntimeError("Query returned no result set.")

            columns = [col[0] for col in cur.description]
            rows = cur.fetchall()

        elapsed = round(time.time() - start_t, 2)

        if not rows:
            return {
                "success": False,
                "error": (
                    f"No accounting journal records found for LE{c_code} "
                    f"in FiscalYearPeriod {from_fyp}–{to_fyp}."
                ),
                "total_rows": 0,
                "elapsed_seconds": elapsed,
            }

        if from_fyp == to_fyp:
            period_tag = f"{fy_from}P{fp_from:02d}"
        else:
            period_tag = f"{fy_from}P{fp_from:02d}_to_{fy_to}P{fp_to:02d}"

        display_filename = f"Fabric_Accounting_Journal_LE{c_code}_{period_tag}.csv"
        staged_path = create_private_staged_file("fabric_staging", ".csv")

        header_key_idx = columns.index("HeaderKey") if "HeaderKey" in columns else (
            columns.index("JournalKey") if "JournalKey" in columns else 0
        )
        unique_journals = set()

        try:
            with open(staged_path, "w", encoding="utf-8", newline="") as f:
                writer = csv.writer(f)
                writer.writerow(columns)
                for row in rows:
                    serialized = [_serialize_cell(v) for v in row]
                    writer.writerow(serialized)
                    if header_key_idx < len(serialized) and serialized[header_key_idx]:
                        unique_journals.add(serialized[header_key_idx])
        except Exception:
            try:
                os.remove(staged_path)
            except OSError:
                pass
            raise

        suggested_output = f"Import_Accounting_Journal_LE{c_code}_{period_tag}"

        return {
            "success": True,
            "filepath": staged_path,
            "filename": display_filename,
            "size": os.path.getsize(staged_path),
            "format": "FABRIC-SQL",
            "total_rows": len(rows),
            "total_journals": max(len(unique_journals), 1),
            "columns": columns,
            "elapsed_seconds": elapsed,
            "suggested_output_name": suggested_output,
            "query_params": {
                "workspace": self._config.get("workspace", DEFAULT_WORKSPACE),
                "database": self._config.get("database", DEFAULT_DATABASE),
                "company_key": c_key,
                "company_code": c_code,
                "from_fiscal_year_period": from_fyp,
                "to_fiscal_year_period": to_fyp,
            },
        }


# Singleton accessor
_fabric_instance = None


def get_fabric_connector():
    global _fabric_instance
    if _fabric_instance is None:
        _fabric_instance = FabricConnector()
    return _fabric_instance
