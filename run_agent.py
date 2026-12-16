import os
import sys
import csv
import math
import re
import time
import argparse
import datetime
import shutil
import openpyxl

from claude_agent import (
    get_claude_agent,
    ClaudeAgent,
    validate_ai_mapping_response,
    CRITICAL_SOURCE_TOKENS,
    AI_MAPPABLE_TARGET_HEADERS_NORM,
    MIN_AI_AUTO_APPLY_CONFIDENCE,
    CLAUDE_TO_INTERNAL_CORE_KEY,
)
from security_utils import (
    neutralize_formula_cell,
    validate_file_content,
    UserValidationError,
    get_security_logger,
    safe_error,
)

_run_logger = get_security_logger("run_agent")

MAX_BULK_FILES = 12

class _IlocIndexer:
    def __init__(self, parent_df, rows):
        self._parent = parent_df
        self._rows = rows
    def __getitem__(self, idx):
        res = self._rows[idx]
        if isinstance(res, list):
            return _LightweightDataFrame(res, columns=self._parent.columns)
        return res

class _LightweightDataFrame:
    def __init__(self, rows, columns=None):
        self._rows = rows
        self.iloc = _IlocIndexer(self, rows)
        if columns is not None:
            self.columns = list(columns)
        elif rows:
            self.columns = list(rows[0].keys())
        else:
            self.columns = []
    def __len__(self):
        return len(self._rows)
    def iterrows(self):
        for idx, r in enumerate(self._rows):
            yield idx, r

def _extract_sample_rows(df, n=3):
    if df is None or len(df) == 0:
        return []
    if hasattr(df, "_rows"):
        return [dict(r) for r in df._rows[:n]]
    try:
        if hasattr(df, "iloc"):
            sliced = df.iloc[:n]
            if hasattr(sliced, "iterrows"):
                return [dict(r) for _, r in sliced.iterrows()]
            if isinstance(sliced, list):
                return [dict(r) for r in sliced]
    except Exception:
        pass
    sample = []
    if hasattr(df, "iterrows"):
        for _, r in df.iterrows():
            sample.append(dict(r))
            if len(sample) >= n:
                break
    return sample

def _parse_csv_val(v):
    if v is None:
        return None
    s = v.strip()
    if s == "" or s.upper() in ("NAN", "NULL", "NONE"):
        return None
    try:
        if "." in s:
            return float(s)
        return int(s)
    except ValueError:
        return s

class _PandasLite:
    Timestamp = datetime.datetime

    @staticmethod
    def isna(val):
        if val is None:
            return True
        if isinstance(val, float) and math.isnan(val):
            return True
        return False

    @staticmethod
    def notna(val):
        return not _PandasLite.isna(val)

    @staticmethod
    def _extract_excel_sheet(ws):
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            return [], []

        # 1. Check if this is a Workday EIB sheet with 'Fields' in Col A (Row 5)
        # or where a row explicitly contains 'Header Key' or 'Spreadsheet Key'
        fields_row_idx = None
        for idx, r in enumerate(rows[:10]):
            if not r:
                continue
            c0 = str(r[0]).strip().lower() if r[0] is not None else ""
            if c0 in ("fields", "field"):
                fields_row_idx = idx
                break
            if any(v and ("header key" in str(v).lower() or "spreadsheet key" in str(v).lower()) for v in r):
                fields_row_idx = idx
                break

        if fields_row_idx is not None:
            header_row = rows[fields_row_idx]
            data_rows = rows[fields_row_idx + 1:]
        else:
            # 2. Standard sheet: search for first row with >= 2 non-empty cells that is not an Area/Restrictions/Format row
            header_row = None
            data_rows = []
            for idx, r in enumerate(rows[:10]):
                if not r:
                    continue
                c0 = str(r[0]).strip().lower() if r[0] is not None else ""
                if c0 in ("area", "restrictions", "format"):
                    continue
                non_empty = [v for v in r if v is not None and str(v).strip() != ""]
                if len(non_empty) >= 2:
                    header_row = r
                    data_rows = rows[idx + 1:]
                    break
            if not header_row:
                header_row = rows[0]
                data_rows = rows[1:]

        headers = []
        seen = {}
        for i, h in enumerate(header_row):
            val = str(h).strip().rstrip("*+") if h is not None and str(h).strip() != "" else f"Col_{i+1}"
            if val in seen:
                seen[val] += 1
                val = f"{val}_{seen[val]}"
            else:
                seen[val] = 1
            headers.append(val)

        records = []
        for r in data_rows:
            if not r or all(v is None or (isinstance(v, str) and v.strip() == "") for v in r):
                continue
            row_dict = {}
            for i, h in enumerate(headers):
                val = r[i] if i < len(r) else None
                if isinstance(val, str) and val.strip() == "":
                    val = None
                row_dict[h] = val
            records.append(row_dict)
        return records, headers

    @staticmethod
    def read_excel(path, *args, **kwargs):
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
        snames = wb.sheetnames

        # Case 1: Two-sheet Workday EIB (has 'Journal Entry Line Replacement' and optionally 'Import Accounting Journal')
        if "Journal Entry Line Replacement" in snames:
            line_records, line_headers = _PandasLite._extract_excel_sheet(wb["Journal Entry Line Replacement"])
            all_headers = list(line_headers)
            if "Import Accounting Journal" in snames:
                hdr_records, hdr_headers = _PandasLite._extract_excel_sheet(wb["Import Accounting Journal"])
                hdr_map = {}
                for hr in hdr_records:
                    k = hr.get("Header Key") or hr.get("HeaderKey") or hr.get("Header Key*")
                    if k is not None:
                        hdr_map[str(k).strip()] = hr
                for lr in line_records:
                    k = lr.get("Header Key") or lr.get("HeaderKey")
                    matching_hr = hdr_map.get(str(k).strip()) if k is not None else (hdr_records[0] if len(hdr_records) == 1 else None)
                    if matching_hr:
                        for hk, hv in matching_hr.items():
                            if hk not in lr or lr[hk] is None:
                                lr[hk] = hv
                            if hk not in all_headers:
                                all_headers.append(hk)
            wb.close()
            return _LightweightDataFrame(line_records, columns=all_headers)

        # Case 2: Standard active sheet or best populated sheet
        ws = wb.active
        records, headers = _PandasLite._extract_excel_sheet(ws)
        if not records and len(snames) > 1:
            for sname in snames:
                cand_records, cand_headers = _PandasLite._extract_excel_sheet(wb[sname])
                if len(cand_headers) >= 2 and (cand_records or not headers):
                    records, headers = cand_records, cand_headers
                    if cand_records:
                        break
        wb.close()
        return _LightweightDataFrame(records, columns=headers)

    @staticmethod
    def read_csv(path):
        records = []
        headers = []
        with open(path, mode="r", encoding="utf-8-sig", newline="") as f:
            reader = csv.DictReader(f)
            if reader.fieldnames:
                headers = [h.strip() for h in reader.fieldnames if h is not None]
            for r in reader:
                if not r or all(v is None or str(v).strip() == "" for v in r.values()):
                    continue
                row_dict = {}
                for k, v in r.items():
                    if k is not None:
                        row_dict[k.strip()] = _parse_csv_val(v)
                records.append(row_dict)
        return _LightweightDataFrame(records, columns=headers)

pd = _PandasLite()

def find_source_file(filename):
    if not filename:
        return filename
    if os.path.exists(str(filename)):
        return str(filename)
    bname = os.path.basename(str(filename))
    base_dirs = ["."]
    if getattr(sys, 'frozen', False):
        base_dirs.append(os.path.dirname(sys.executable))
    if hasattr(sys, '_MEIPASS'):
        base_dirs.append(sys._MEIPASS)
    user_home = os.path.expanduser("~")
    for extra in [
        os.path.join(user_home, "Downloads"),
        os.path.join(user_home, "Downloads", "EIB files"),
        os.path.join(user_home, "Desktop"),
        os.path.join(user_home, "Documents")
    ]:
        if os.path.exists(extra):
            base_dirs.append(extra)
    for b_dir in base_dirs:
        for folder in [".", "source", "target"]:
            candidate = os.path.join(b_dir, folder, bname)
            if os.path.exists(candidate):
                return candidate
    # Fallback matching for 2025 / 2026 raw source variations (e.g., Accounting_Journal_Raw_LE01_2025.xlsx -> 202501.xlsx)
    low_name = bname.lower()
    if "2025" in low_name:
        for b_dir in base_dirs:
            for folder in ["source", "."]:
                cand = os.path.join(b_dir, folder, "Accounting_Journal_Raw_LE01_202501.xlsx")
                if os.path.exists(cand):
                    return cand
    elif "2026" in low_name:
        for b_dir in base_dirs:
            for folder in ["source", "."]:
                cand = os.path.join(b_dir, folder, "Accounting_Journal_Raw_LE01_202601.xlsx")
                if os.path.exists(cand):
                    return cand
    return str(filename)

def find_target_file(filename):
    if not filename:
        return filename
    base_dirs = ["."]
    if hasattr(sys, '_MEIPASS'):
        base_dirs.append(sys._MEIPASS)
    for b_dir in base_dirs:
        for folder in ["target", ".", "source"]:
            candidate = os.path.join(b_dir, folder, os.path.basename(str(filename)))
            if os.path.exists(candidate):
                return candidate
    if os.path.exists(str(filename)):
        return str(filename)
    return str(filename)

DEFAULT_SOURCE_FILES = [
    find_source_file("Accounting_Journal_Raw_LE01_202601.xlsx"),
    find_source_file("Accounting_Journal_Raw_LE01_202501.xlsx"),
    find_source_file("Accounting_Journal_Raw_02_202601.xlsx"),
    find_source_file("Accounting_Journal_RawAgg_01_202501.xlsx"),
    find_source_file("FPEAST_HSTBAL_155_2023P05_20230711071408.csv")
]

TARGET_TEMPLATES = [
    {
        "id": "v45",
        "version": "v45.1",
        "title": "Workday Import Accounting Journal v45.1",
        "filename": "Import_Accounting_Journal_v45.1.template.xlsx",
        "badge": "Two-Sheet",
        "type": "two-sheet",
        "sheets": ["Import Accounting Journal", "Journal Entry Line Replacement"],
        "description": "Two-sheet layout: Sheet 1 (Headers) & Sheet 2 (Replacement Lines)."
    }
]

DEFAULT_TARGET_FILES = [
    find_target_file("Import_Accounting_Journal_v45.1.template.xlsx"),
    find_target_file("Import_Accounting_Journal_v45.1.xlsx")
]

def resolve_target_file(requested=None):
    """Resolves target template file by ID, version string, or filename."""
    if requested:
        for tpl in TARGET_TEMPLATES:
            if requested.lower() in (tpl["id"].lower(), tpl["version"].lower(), tpl["filename"].lower()):
                cand = find_target_file(tpl["filename"])
                if os.path.exists(cand):
                    return cand
        cand = find_target_file(requested)
        if os.path.exists(cand):
            return cand
    return find_target_file("Import_Accounting_Journal_v45.1.template.xlsx")

SPEND_MAPPING_FILE = "Spend Categories.xlsx"

# Sheet names in target v45.1 workbook
SHEET_HEADER = "Import Accounting Journal"
SHEET_LINES = "Journal Entry Line Replacement"

def load_spend_category_map(mapping_file=None):
    """Loads ledger account -> spend category lookup dictionary from Excel.
    Prefers 'Spend Categories.xlsx' (159 accounts) with fallback to
    'spend category 1.xlsx' (155 accounts), 'spend category.xlsx' (154 accounts),
    and 'Spend Category Mapped Ledger Account.xlsx'.
    """
    if mapping_file is None:
        mapping_file = find_source_file("Spend Categories.xlsx")
        if not mapping_file or not os.path.exists(mapping_file):
            mapping_file = find_source_file("spend category 1.xlsx")
        if not mapping_file or not os.path.exists(mapping_file):
            mapping_file = find_source_file("spend category.xlsx")
        if not mapping_file or not os.path.exists(mapping_file):
            mapping_file = find_source_file("Spend Category Mapped Ledger Account.xlsx")
    spend_map = {}
    if not mapping_file or not os.path.exists(mapping_file):
        print(f"Warning: Spend mapping file '{mapping_file}' not found.")
        return spend_map
    try:
        df = pd.read_excel(mapping_file)
        cols = list(df.columns)
        acct_col = None
        sc_col = None
        for c in cols:
            cl = str(c).strip().lower()
            if "legacy" in cl or ("ledger" in cl and "account" in cl) or cl == "account":
                acct_col = c
            elif "spend" in cl or "category" in cl:
                sc_col = c
        if acct_col is None and len(cols) >= 1:
            acct_col = cols[0]
        if sc_col is None and len(cols) >= 2:
            sc_col = cols[1]

        for _, row in df.iterrows():
            acct = str(row.get(acct_col, "")).strip()
            if acct.endswith(".0"):
                acct = acct[:-2]
            sc = str(row.get(sc_col, "")).strip()
            if acct and sc and sc.lower() not in ("nan", "none", ""):
                spend_map[acct] = sc
        print(f"Loaded {len(spend_map)} spend category mappings from '{mapping_file}'.")
    except Exception as e:
        print(f"Error loading spend category map: {e}")
    return spend_map

def _detect_template_version_tag(template_file=None):
    return "v45.1"

def get_output_filename(source_file, template_file=None):
    """Returns official Workday EIB filename for standard LE01 files, or unique filename for custom uploads."""
    bname = os.path.basename(str(source_file or ""))
    low = bname.lower()
    tpl_ver = _detect_template_version_tag(template_file)
    if "accounting_journal_raw" in low and "2025" in low:
        return "Import_Accounting_Journal_v45.0_LE01_2025_P1.xlsx"
    if "accounting_journal_raw" in low and "2026" in low:
        return "Import_Accounting_Journal_v45.0_LE01_2026_P2.xlsx"
    stem = os.path.splitext(bname)[0] or "Accounting_Journal"
    return f"{stem}_Import_Accounting_Journal_{tpl_ver}.xlsx"

def get_datewise_output_path(source_file, target_dir=None, template_file=None):
    """Generates the output path. If target_dir is given by user, writes directly there.
    Otherwise defaults to date-wise output/YYYY-MM-DD/ and synchronized root copy."""
    filename = get_output_filename(source_file, template_file=template_file)
    if target_dir and os.path.exists(target_dir) and os.path.isdir(target_dir):
        return os.path.join(target_dir, filename)
    date_str = datetime.date.today().strftime("%Y-%m-%d")
    output_dir = os.path.join("output", date_str)
    os.makedirs(output_dir, exist_ok=True)
    return os.path.join(output_dir, filename)

def to_yn(val):
    if pd.isna(val) or val is None:
        return None
    val_str = str(val).strip()
    if val_str in ("1", "1.0", "Y", "y", "True", "true", "YES", "yes"):
        return "Y"
    elif val_str in ("0", "0.0", "N", "n", "False", "false", "NO", "no"):
        return "N"
    return None

def clean_val(val, as_int=False, neutralize_formula=True):
    if pd.isna(val) or val is None or str(val).strip() == "" or str(val).strip().upper() in ("NULL", "NONE", "NAN"):
        return None
    s = str(val).strip()
    if as_int:
        if s.endswith(".0"):
            s = s[:-2]
        if s.isdigit():
            return str(int(s))
    if neutralize_formula:
        return neutralize_formula_cell(s, preserve_numeric=True)
    return s

def clean_memo(val):
    """Cleans LineMemo for Workday EIB mapping.
    If the value is None, NaN, empty/whitespace, or 'NULL'/'NONE'/'NAN' (case-insensitive),
    returns None so the target cell under 'Memo' column remains strictly blank.
    Applies formula-injection neutralization (Section 4.1).
    """
    if pd.isna(val) or val is None:
        return None
    s = str(val).strip()
    if s == "" or s.upper() in ("NULL", "NONE", "NAN", "N/A"):
        return None
    return neutralize_formula_cell(s, preserve_numeric=True)

def clean_intercompany_affiliate(val):
    """Cleans Intercompany Affiliate value for Workday EIB mapping.
    Removes underscores directly with no space added (e.g., 'LE_04' -> 'LE04', 'US_AFF_01' -> 'USAFF01').
    """
    v = clean_val(val)
    if v is None:
        return None
    s = str(v).strip().replace("_", "").strip()
    return s if s else None

def clean_amount(val):
    """Populates amounts including zero (0.0), matching the source file."""
    if pd.isna(val) or val is None or str(val).strip() == "" or str(val).strip().upper() in ("NULL", "NONE", "NAN"):
        return None
    try:
        if isinstance(val, str):
            val = val.replace(",", "").replace("$", "").strip()
        return round(float(val), 2)
    except (ValueError, TypeError):
        return None

def clean_ledger_account(val):
    """Cleans Ledger Account ID for Workday EIB mapping.
    Pure numeric ledger accounts must be 5 digits only (e.g. legacy 9-digit
    intercompany codes like '129900106' or '209900102' are normalized to their
    5-digit Workday base account '12990' / '20990'). Alphanumeric subaccounts
    containing letters or underscores (e.g. '18000_01_02') are preserved as text.
    """
    if pd.isna(val) or val is None or str(val).strip() == "" or str(val).strip().upper() in ("NULL", "NONE", "NAN"):
        return None
    s = str(val).strip()
    if s.endswith(".0"):
        s = s[:-2]
    # Keep alphanumeric codes with letters or underscores as strings
    if s.isdigit():
        if len(s) > 5:
            s = s[:5]
        try:
            return int(s)
        except ValueError:
            return s
    return s

def clean_cost_center(val):
    """Formats Cost Center as a 3-digit number/string (e.g., '000', '090', '070', '200')."""
    if pd.isna(val) or val is None or str(val).strip() == "" or str(val).strip().upper() in ("NULL", "NONE", "NAN"):
        return None
    s = str(val).strip()
    if s.endswith(".0"):
        s = s[:-2]
    try:
        num = int(s)
        return f"{num:03d}"
    except ValueError:
        return s

def parse_date(val):
    if pd.isna(val) or val is None or str(val).strip() == "":
        return None
    if isinstance(val, (datetime.datetime, datetime.date)):
        return val.date() if isinstance(val, datetime.datetime) else val
    val_str = str(val).strip().split()[0]
    for sep in ("-", "/"):
        if sep in val_str:
            parts = val_str.split(sep)
            if len(parts) == 3 and all(p.isdigit() for p in parts):
                try:
                    if len(parts[0]) == 4:
                        return datetime.date(int(parts[0]), int(parts[1]), int(parts[2]))
                    if len(parts[2]) == 4:
                        return datetime.date(int(parts[2]), int(parts[0]), int(parts[1]))
                except Exception:
                    pass
    return val_str

# ==============================================================================
# PYTHON MAPPING VALIDATOR & EXECUTION BINDING (ALL MAPPING HANDLED BY CLAUDE + SKILL.MD)
# ==============================================================================
def _norm_token(name):
    if name is None:
        return ""
    s = str(name).strip().rstrip("*+").strip().lower()
    return re.sub(r"[^a-z0-9]+", "", s)


def _build_col_lookup(source_columns):
    """Stores exact source column headers and validated Claude AI column bindings (no local aliases)."""
    return {
        "exact": {str(c): c for c in source_columns},
        "claude_bindings": {},
    }


def _pick_source_val(row, col_lookup, core_key):
    """Reads a source cell strictly using the column bound by Claude AI's validated mapping plan."""
    src_col = col_lookup.get("claude_bindings", {}).get(core_key)
    if src_col is not None:
        return row.get(src_col)
    return None


def _inspect_target_sheet(ws):
    """Reads Row 3 (restrictions), Row 4 (Workday format ID), Row 5 (column header) for every column."""
    cols = []
    for c in range(1, ws.max_column + 1):
        r3 = ws.cell(row=3, column=c).value
        r4 = ws.cell(row=4, column=c).value
        r5 = ws.cell(row=5, column=c).value
        if r5 is None and r4 is None:
            continue
        cols.append({
            "col_idx": c,
            "col_letter": openpyxl.utils.get_column_letter(c),
            "restriction": str(r3).strip() if r3 is not None else "",
            "format": str(r4).strip() if r4 is not None else "",
            "header": str(r5).strip() if r5 is not None else "",
            "norm": _norm_token(r5),
        })
    return cols


def _coerce_auto_val(val, target_format):
    fmt = (target_format or "").lower()
    if fmt == "y/n":
        return to_yn(val) or clean_val(val)
    if "yyyy-mm-dd" in fmt:
        return parse_date(val)
    if fmt.startswith("number"):
        return clean_amount(val)
    return clean_val(val)


def _apply_claude_core_mappings(col_lookup, source_cols, safe_claude_plan):
    """
    Binds Claude AI Agent's validated core_mappings directly into col_lookup['claude_bindings'].
    No hardcoded local alias tables are consulted.
    Returns count of core fields bound by Claude.
    """
    bindings = col_lookup.setdefault("claude_bindings", {})
    if not safe_claude_plan or not isinstance(safe_claude_plan, dict):
        return 0
    core = safe_claude_plan.get("core_mappings") or {}
    bound = 0
    for ai_key, src_col in core.items():
        if not src_col or src_col not in source_cols:
            continue
        internal_key = CLAUDE_TO_INTERNAL_CORE_KEY.get(ai_key)
        if not internal_key:
            continue
        bindings[internal_key] = src_col
        bound += 1
        # Keep line-level company/currency synchronized if Claude mapped only the primary key
        if internal_key == "company" and "linecompany" not in bindings and not core.get("line_company"):
            bindings["linecompany"] = src_col
        if internal_key == "currency" and "linecurrency" not in bindings and not core.get("line_currency"):
            bindings["linecurrency"] = src_col
    return bound


def _validate_claude_plan_for_template(claude_plan, source_cols, template_schema):
    """
    Python mapping validation gate (F-11):
    Validates Claude's JSON mapping plan against exact source columns, Workday v45.1 template headers,
    anti-swap Debit/Credit guards, and confidence thresholds.
    """
    if not claude_plan or not isinstance(claude_plan, dict):
        raise UserValidationError("Claude AI Agent did not return a mapping plan.")
    if claude_plan.get("success") is False:
        raise UserValidationError(claude_plan.get("error") or "Claude AI Agent mapping failed.")
    candidate = {
        "reasoning_summary": claude_plan.get("reasoning_summary", ""),
        "core_mappings": claude_plan.get("core_mappings", {}),
        "auto_discovered_mappings": claude_plan.get("auto_discovered_mappings", []),
        "special_rules": claude_plan.get("special_rules", {}),
    }
    validated = validate_ai_mapping_response(candidate, source_cols, template_schema)
    validated["model"] = claude_plan.get("model", "Claude AI")
    if not validated.get("core_mappings"):
        raise UserValidationError("Claude AI Agent returned an empty core_mappings plan.")
    return validated


def _plan_two_sheet_mappings(source_cols, ws_hdr, ws_line, col_lookup, claude_plan):
    """
    Validates Claude AI's full-schema mapping plan against the Workday v45.1 two-sheet template
    and returns validated target column locations and extra column bindings.
    Zero local mapping aliases or heuristics are executed here.
    """
    all_hdr_tcs = _inspect_target_sheet(ws_hdr)
    all_line_tcs = _inspect_target_sheet(ws_line)
    tpl_schema = {
        "is_two_sheet": True,
        "header_sheet": [{"col_idx": tc["col_idx"], "col": tc["col_letter"], "header": tc["header"], "format": tc["format"]} for tc in all_hdr_tcs],
        "lines_sheet": [{"col_idx": tc["col_idx"], "col": tc["col_letter"], "header": tc["header"], "format": tc["format"]} for tc in all_line_tcs],
    }
    safe_claude_plan = _validate_claude_plan_for_template(claude_plan, source_cols, tpl_schema)
    _apply_claude_core_mappings(col_lookup, source_cols, safe_claude_plan)

    hdr_by_norm = {_norm_token(tc["header"]): tc for tc in all_hdr_tcs}
    line_by_norm = {_norm_token(tc["header"]): tc for tc in all_line_tcs}

    col_intercompany = line_by_norm["intercompanyaffiliate"]["col_idx"] if "intercompanyaffiliate" in line_by_norm else None
    col_balancing_affiliate = line_by_norm["balancingworktagaffiliate"]["col_idx"] if "balancingworktagaffiliate" in line_by_norm else 31

    handled_hdr_tgt = {2, 3, 5, 6, 12, 13, 14, 16, 17, 21, 22, 23, 33}
    handled_line_tgt = {2, 3, 4, 5, 6, 7, 10, 11, 12, 20, 21, 22, 23, 25, 27}
    if col_intercompany:
        handled_line_tgt.add(col_intercompany)
    if col_balancing_affiliate:
        handled_line_tgt.add(col_balancing_affiliate)

    hdr_auto = []
    line_auto = []
    existing_hdr_targets = set(handled_hdr_tgt)
    existing_line_targets = set(handled_line_tgt)
    bindings = col_lookup.get("claude_bindings", {})

    # Optional core fields that map cleanly to dynamic Row 5 columns when present in Claude's core_mappings
    optional_core_targets = (
        ("journalnumber", SHEET_HEADER, "journalnumber"),
        ("bookcode", SHEET_HEADER, "bookcode"),
        ("customorganization", SHEET_LINES, "customorganization"),
        ("customworktag1", SHEET_LINES, "customworktag1"),
    )
    for internal_key, sheet_name, tgt_norm in optional_core_targets:
        src_col = bindings.get(internal_key)
        if not src_col:
            continue
        if sheet_name == SHEET_HEADER and tgt_norm in hdr_by_norm:
            tc = hdr_by_norm[tgt_norm]
            if tc["col_idx"] not in existing_hdr_targets:
                hdr_auto.append({
                    "source_col": src_col,
                    "target_sheet": SHEET_HEADER,
                    "target_col_idx": tc["col_idx"],
                    "target_col_letter": tc["col_letter"],
                    "target_header": tc["header"],
                    "target_format": tc["format"],
                    "match_method": f"claude_ai ({safe_claude_plan.get('model', 'Claude AI')})",
                    "provenance": "ai_core",
                })
                existing_hdr_targets.add(tc["col_idx"])
        elif sheet_name == SHEET_LINES and tgt_norm in line_by_norm:
            tc = line_by_norm[tgt_norm]
            if tc["col_idx"] not in existing_line_targets:
                line_auto.append({
                    "source_col": src_col,
                    "target_sheet": SHEET_LINES,
                    "target_col_idx": tc["col_idx"],
                    "target_col_letter": tc["col_letter"],
                    "target_header": tc["header"],
                    "target_format": tc["format"],
                    "match_method": f"claude_ai ({safe_claude_plan.get('model', 'Claude AI')})",
                    "provenance": "ai_core",
                })
                existing_line_targets.add(tc["col_idx"])

    existing_sources = {m["source_col"] for m in (hdr_auto + line_auto)} | set(bindings.values())

    for ca in safe_claude_plan.get("auto_discovered_mappings", []):
        src_col = ca.get("source_col")
        if not src_col or src_col not in source_cols or src_col in existing_sources:
            continue
        if float(ca.get("confidence", 0.0)) < MIN_AI_AUTO_APPLY_CONFIDENCE:
            continue
        tgt_sheet = ca.get("target_sheet", "")
        tgt_norm = _norm_token(ca.get("target_header"))
        if tgt_norm not in AI_MAPPABLE_TARGET_HEADERS_NORM:
            continue

        if tgt_sheet == SHEET_HEADER:
            tc = hdr_by_norm.get(tgt_norm)
            if tc and tc["col_idx"] not in existing_hdr_targets:
                hdr_auto.append({
                    "source_col": src_col,
                    "target_sheet": SHEET_HEADER,
                    "target_col_idx": tc["col_idx"],
                    "target_col_letter": tc["col_letter"],
                    "target_header": tc["header"],
                    "target_format": tc["format"],
                    "match_method": f"claude_ai ({safe_claude_plan.get('model', 'Claude AI')})",
                    "provenance": "ai_suggestion",
                    "confidence": ca.get("confidence", 0.95),
                    "reasoning": ca.get("reasoning", "Claude AI Agent semantic mapping"),
                })
                existing_hdr_targets.add(tc["col_idx"])
                existing_sources.add(src_col)
        elif tgt_sheet == SHEET_LINES:
            tc = line_by_norm.get(tgt_norm)
            if tc and tc["col_idx"] not in existing_line_targets:
                line_auto.append({
                    "source_col": src_col,
                    "target_sheet": SHEET_LINES,
                    "target_col_idx": tc["col_idx"],
                    "target_col_letter": tc["col_letter"],
                    "target_header": tc["header"],
                    "target_format": tc["format"],
                    "match_method": f"claude_ai ({safe_claude_plan.get('model', 'Claude AI')})",
                    "provenance": "ai_suggestion",
                    "confidence": ca.get("confidence", 0.95),
                    "reasoning": ca.get("reasoning", "Claude AI Agent semantic mapping"),
                })
                existing_line_targets.add(tc["col_idx"])
                existing_sources.add(src_col)

    return col_intercompany, col_balancing_affiliate, hdr_auto, line_auto


def analyze_schema(source_file, excel_template=None, use_claude=False, claude_api_key=None, claude_model=None):
    """
    Inspects source columns and target v45.1 template structure.
    When use_claude=True, invokes Claude AI Agent (SKILL.md) to produce and validate the mapping plan.
    No local mapping aliases or heuristics are used.
    """
    resolved_src = find_source_file(source_file)
    if not resolved_src or not os.path.exists(resolved_src):
        resolved_src = str(source_file)
    tpl_path = resolve_target_file(excel_template) if excel_template else resolve_target_file("v45")

    df = load_source_dataframe(resolved_src)
    source_cols = list(df.columns) if hasattr(df, "columns") and df.columns else (list(df.iloc[0].keys()) if len(df) > 0 else [])

    populated_cols = [
        c for c in source_cols
        if any(pd.notna(r.get(c)) and str(r.get(c)).strip() != "" for _, r in df.iterrows())
    ]

    wb = openpyxl.load_workbook(tpl_path, data_only=True, read_only=True)
    if SHEET_HEADER not in wb.sheetnames or SHEET_LINES not in wb.sheetnames:
        wb.close()
        raise ValueError(f"Unsupported Workday EIB template '{tpl_path}': expected sheets '{SHEET_HEADER}' and '{SHEET_LINES}'.")

    ws_hdr = wb[SHEET_HEADER]
    ws_line = wb[SHEET_LINES]
    target_col_summary = {
        SHEET_HEADER: ws_hdr.max_column,
        SHEET_LINES: ws_line.max_column,
    }
    col_lookup = _build_col_lookup(source_cols)

    claude_res = None
    auto_mappings = []
    if use_claude:
        agent = get_claude_agent()
        if claude_api_key or claude_model:
            agent.set_config(api_key=claude_api_key, model=claude_model)
        if agent.is_available():
            sample_rows = _extract_sample_rows(df, 3)
            tpl_summary = {
                "is_two_sheet": True,
                "header_sheet": [{"col_idx": tc["col_idx"], "col": tc["col_letter"], "header": tc["header"], "format": tc["format"]} for tc in _inspect_target_sheet(ws_hdr)],
                "lines_sheet": [{"col_idx": tc["col_idx"], "col": tc["col_letter"], "header": tc["header"], "format": tc["format"]} for tc in _inspect_target_sheet(ws_line)],
            }
            claude_res = agent.analyze_and_map(source_cols, sample_rows, tpl_summary)
            if claude_res.get("success"):
                _, _, hdr_auto, line_auto = _plan_two_sheet_mappings(source_cols, ws_hdr, ws_line, col_lookup, claude_plan=claude_res)
                auto_mappings.extend(hdr_auto)
                auto_mappings.extend(line_auto)

    wb.close()

    mapped_src_set = set(col_lookup.get("claude_bindings", {}).values())
    mapped_src_set.update(m["source_col"] for m in auto_mappings)
    unmapped_populated = [c for c in populated_cols if c not in mapped_src_set] if use_claude else []
    interco_src = col_lookup.get("claude_bindings", {}).get("intercompanyaffiliate")

    return {
        "source_file": resolved_src,
        "template_file": tpl_path,
        "template_version": _detect_template_version_tag(tpl_path),
        "total_rows": len(df),
        "source_columns": source_cols,
        "populated_source_columns": populated_cols,
        "target_sheets": target_col_summary,
        "intercompany_source_col": interco_src,
        "auto_discovered_mappings": auto_mappings,
        "unmapped_populated_columns": unmapped_populated,
        "claude_ai": claude_res,
    }

def select_file_interactive(prompt_title, options, default_index=0):
    """Displays a numbered menu in terminal and returns the selected option."""
    print(f"\n{prompt_title}")
    for idx, opt in enumerate(options, 1):
        extra = ""
        if os.path.exists(opt):
            sz_kb = round(os.path.getsize(opt) / 1024, 1)
            extra = f" ({sz_kb} KB)"
        print(f"  [{idx}] {opt}{extra}")

    default_val = options[default_index]

    # Non-interactive check (pipes, automated tasks, server subagent)
    if not sys.stdin.isatty():
        print(f">> Non-interactive terminal: auto-selected [{default_index + 1}] {default_val}")
        return default_val

    try:
        user_input = input(f">> Enter number [1-{len(options)}] (default {default_index + 1}): ").strip()
        if not user_input:
            print(f">> Selected default: {default_val}")
            return default_val
        if user_input.isdigit() and 1 <= int(user_input) <= len(options):
            chosen = options[int(user_input) - 1]
            print(f">> Selected: {chosen}")
            return chosen
        for opt in options:
            if user_input.lower() in opt.lower():
                print(f">> Selected: {opt}")
                return opt
        print(f">> Unrecognized input '{user_input}'. Using default: {default_val}")
        return default_val
    except (EOFError, KeyboardInterrupt):
        print(f"\n>> Using default: {default_val}")
        return default_val

def load_source_dataframe(source_path):
    """Validates and loads a single source Excel or CSV file into a _LightweightDataFrame."""
    if not os.path.exists(source_path):
        raise FileNotFoundError(f"Cannot find source file: {source_path}")

    validate_file_content(source_path)

    print(f"Reading source file: {source_path}...")
    if source_path.lower().endswith(".csv"):
        df = pd.read_csv(source_path)
    else:
        df = pd.read_excel(source_path)
    print(f"Loaded {len(df)} records from {source_path}.")
    return df


def _validate_accounting_invariants(total_lines, total_debits, total_credits, missing_ledger_rows=0, invalid_date_rows=0):
    """
    Post-mapping accounting integrity checks (F-11 / T-14).
    Never silently repairs financial values; returns a list of invariant violations.
    """
    errors = []
    if total_lines <= 0:
        errors.append("No accounting journal line rows were produced.")
    variance = round(total_debits - total_credits, 2)
    if abs(variance) >= 0.005:
        errors.append(
            f"Debit/Credit imbalance detected: Total Debits (${total_debits:,.2f}) != "
            f"Total Credits (${total_credits:,.2f}), variance ${variance:,.2f}."
        )
    if missing_ledger_rows > 0:
        errors.append(f"{missing_ledger_rows} line(s) are missing a required Ledger Account.")
    if invalid_date_rows > 0:
        errors.append(f"{invalid_date_rows} header/line record(s) have invalid Accounting Date values.")
    return errors, variance

# ==============================================================================
# CODE FOR 2026 MAPPING
# ==============================================================================
def _safe_int_or_val(val, fallback):
    if val is None or pd.isna(val):
        return fallback
    s = str(val).strip()
    if s.endswith(".0") and s[:-2].isdigit():
        return int(s[:-2])
    if s.isdigit():
        return int(s)
    return s or fallback

def process_journal_2026(source_file, excel_template, output_file=None, output_dir=None, use_claude=True, claude_api_key=None, claude_model=None, claude_plan=None):
    t_total_start = time.perf_counter()
    claude_mapping_sec = 0.0
    validation_sec = 0.0

    # Load Spend Category lookup map
    spend_map = load_spend_category_map()

    # Determine date-wise or user-selected output path
    custom_output = output_file is not None
    datewise_target = get_datewise_output_path(source_file, target_dir=output_dir, template_file=excel_template)
    if output_file is None:
        output_file = datewise_target

    if not os.path.exists(excel_template):
        raise FileNotFoundError(f"Cannot find target template: {excel_template}")

    # Check lock on destination
    try:
        if os.path.exists(output_file):
            with open(output_file, "r+b"):
                pass
    except (PermissionError, FileNotFoundError):
        print(f"\n[ERROR] '{output_file}' is currently open in Microsoft Excel.")
        print("Please close Microsoft Excel and re-run.\n")
        raise PermissionError(f"'{output_file}' is open in Excel.")

    df = load_source_dataframe(source_file)
    source_cols = list(df.columns) if hasattr(df, "columns") and df.columns else (list(df.iloc[0].keys()) if len(df) > 0 else [])
    col_lookup = _build_col_lookup(source_cols)

    print(f"Loading base Excel template: {excel_template}...")
    wb = openpyxl.load_workbook(excel_template)

    is_two_sheet = (SHEET_HEADER in wb.sheetnames and SHEET_LINES in wb.sheetnames)

    if is_two_sheet:
        print(f"Detected Workday EIB Template: v45.1 Two-Sheet ('{SHEET_HEADER}' & '{SHEET_LINES}')")
        ws_hdr = wb[SHEET_HEADER]
        ws_line = wb[SHEET_LINES]

        if ws_hdr.max_row >= 6:
            print(f"Clearing Sheet '{SHEET_HEADER}' data rows 6 to {ws_hdr.max_row}...")
            ws_hdr.delete_rows(6, ws_hdr.max_row - 5)

        if ws_line.max_row >= 6:
            print(f"Clearing Sheet '{SHEET_LINES}' data rows 6 to {ws_line.max_row}...")
            ws_line.delete_rows(6, ws_line.max_row - 5)

        # 1. MAPPING: Delegated 100% to Claude AI Agent (guided by skills/workday-eib-mapper/SKILL.md)
        claude_res = claude_plan
        if claude_res is None:
            if not use_claude:
                wb.close()
                return {
                    "success": False,
                    "integrity_passed": False,
                    "integrity_errors": [],
                    "error": "Claude AI Agent is required for schema mapping (skills/workday-eib-mapper/SKILL.md). Enable Claude AI in Engine Settings.",
                    "mapping_engine": "claude_ai",
                    "claude_core_fields_mapped": 0,
                    "template_version": "v45.1",
                    "source_file": source_file,
                    "target_file": None,
                    "output_file": None,
                }
            agent = get_claude_agent()
            if claude_api_key or claude_model:
                agent.set_config(api_key=claude_api_key, model=claude_model)
            sample_rows = _extract_sample_rows(df, 3)
            tpl_summary = {
                "is_two_sheet": True,
                "header_sheet": [{"col_idx": tc["col_idx"], "col": tc["col_letter"], "header": tc["header"], "format": tc["format"]} for tc in _inspect_target_sheet(ws_hdr)],
                "lines_sheet": [{"col_idx": tc["col_idx"], "col": tc["col_letter"], "header": tc["header"], "format": tc["format"]} for tc in _inspect_target_sheet(ws_line)],
            }
            t_claude_start = time.perf_counter()
            claude_res = agent.analyze_and_map(source_cols, sample_rows, tpl_summary)
            claude_mapping_sec = round(time.perf_counter() - t_claude_start, 2)
            if claude_res.get("success"):
                print(f"\n[Claude AI Agent] Domain Skill Active: {agent.skill_source}")
                print(f"[Claude AI Agent] Model: {claude_res.get('model')} ({claude_mapping_sec:.2f}s)")
                print(f"[Claude AI Agent] Reasoning: {claude_res.get('reasoning_summary')}\n")

        # 2. MAPPING VALIDATION (Python): Validate Claude's plan strictly against source & v45.1 template
        t_val_start = time.perf_counter()
        try:
            col_intercompany, col_balancing_affiliate, hdr_auto_mappings, line_auto_mappings = _plan_two_sheet_mappings(
                source_cols, ws_hdr, ws_line, col_lookup, claude_plan=claude_res
            )
            validation_sec = round(time.perf_counter() - t_val_start, 3)
        except Exception as val_err:
            validation_sec = round(time.perf_counter() - t_val_start, 3)
            total_sec = round(time.perf_counter() - t_total_start, 2)
            wb.close()
            err_msg = str(val_err)
            _run_logger.warning("event=claude_mapping_validation_failed detail=%s", type(val_err).__name__)
            return {
                "success": False,
                "integrity_passed": False,
                "integrity_errors": [err_msg],
                "error": err_msg,
                "mapping_engine": "claude_ai",
                "claude_core_fields_mapped": 0,
                "template_version": "v45.1",
                "source_file": source_file,
                "target_file": None,
                "output_file": None,
                "timings": {
                    "claude_mapping_sec": claude_mapping_sec,
                    "validation_sec": validation_sec,
                    "transform_exec_sec": 0.0,
                    "total_sec": total_sec,
                },
                "claude_ai": claude_res,
            }

        t_exec_start = time.perf_counter()

        all_auto_mappings = hdr_auto_mappings + line_auto_mappings

        if all_auto_mappings:
            print(f"Claude Mapped {len(all_auto_mappings)} Additional Column(s):")
            for am in all_auto_mappings:
                print(f"  + [{am['target_sheet']}] '{am['source_col']}' -> Col {am['target_col_letter']} ({am['target_header']}) via {am['match_method']}")

        # Identify unique journals while preserving appearance order
        unique_headers = []
        seen_keys = []
        for _, row in df.iterrows():
            hk_raw = _pick_source_val(row, col_lookup, "headerkey")
            jk_raw = _pick_source_val(row, col_lookup, "journalkey")
            key = hk_raw if pd.notna(hk_raw) else (jk_raw or "1")
            if key not in seen_keys:
                seen_keys.append(key)
                unique_headers.append(row)

        hdr_row = 6
        header_key_map = {}
        for h_row in unique_headers:
            hk_raw = _pick_source_val(h_row, col_lookup, "headerkey")
            jk_raw = _pick_source_val(h_row, col_lookup, "journalkey")
            h_key = hk_raw if pd.notna(hk_raw) else (jk_raw or "1")
            hk_val = _safe_int_or_val(hk_raw, hdr_row - 5) if pd.notna(hk_raw) else (hdr_row - 5)
            header_key_map[h_key] = hk_val

            # Col B (2): Header Key*
            ws_hdr.cell(row=hdr_row, column=2, value=hk_val)

            # Col C (3): Add Only
            ws_hdr.cell(row=hdr_row, column=3, value=to_yn(_pick_source_val(h_row, col_lookup, "addonly")) or "Y")

            # Col F (6): Accounting Journal ID
            j_id = clean_val(jk_raw)
            ws_hdr.cell(row=hdr_row, column=6, value=j_id)

            # Col E (5): Accounting Journal -> Strictly left blank
            ws_hdr.cell(row=hdr_row, column=5, value=None)

            # Col L (12): Company*
            ws_hdr.cell(row=hdr_row, column=12, value=clean_val(_pick_source_val(h_row, col_lookup, "company")) or "LE01")

            # Col M (13): Currency*
            ws_hdr.cell(row=hdr_row, column=13, value=clean_val(_pick_source_val(h_row, col_lookup, "currency")) or "USD")

            # Col N (14): Ledger Type*
            lt = clean_val(_pick_source_val(h_row, col_lookup, "ledgertype")) or "Actuals"
            ws_hdr.cell(row=hdr_row, column=14, value="Actuals" if lt.upper() == "ACTUALS" else lt)

            # Col P (16): Accounting Date*
            ws_hdr.cell(row=hdr_row, column=16, value=parse_date(_pick_source_val(h_row, col_lookup, "accountingdate")))

            # Col Q (17): Journal Source*
            ws_hdr.cell(row=hdr_row, column=17, value=clean_val(_pick_source_val(h_row, col_lookup, "journalsource")) or "Manual_Journal")

            # Col U (21): Record Quantity -> Strictly left blank
            ws_hdr.cell(row=hdr_row, column=21, value=None)

            # Col V (22): Journal Entry Memo
            ws_hdr.cell(row=hdr_row, column=22, value=clean_val(_pick_source_val(h_row, col_lookup, "journalentrymemo")))

            # Col W (23): External Reference ID
            ws_hdr.cell(row=hdr_row, column=23, value=clean_val(_pick_source_val(h_row, col_lookup, "journalextref")))

            # Col AG (33): Auto Complete
            ws_hdr.cell(row=hdr_row, column=33, value="Y")

            # Auto-discovered header columns
            for am in hdr_auto_mappings:
                val = _coerce_auto_val(h_row.get(am["source_col"]), am["target_format"])
                if val is not None:
                    ws_hdr.cell(row=hdr_row, column=am["target_col_idx"], value=val)

            hdr_row += 1

        line_row = 6
        total_debits = 0.0
        total_credits = 0.0
        spend_matched_count = 0
        interco_mapped_count = 0
        missing_ledger_rows = 0

        for idx, row in df.iterrows():
            hk_raw = _pick_source_val(row, col_lookup, "headerkey")
            jk_raw = _pick_source_val(row, col_lookup, "journalkey")
            r_key = hk_raw if pd.notna(hk_raw) else (jk_raw or "1")
            if pd.notna(hk_raw):
                hk_val = _safe_int_or_val(hk_raw, header_key_map.get(r_key, 1))
            else:
                hk_val = header_key_map.get(r_key, 1)

            ws_line.cell(row=line_row, column=2, value=hk_val)

            raw_rid = _pick_source_val(row, col_lookup, "row_id")
            line_key_val = _safe_int_or_val(raw_rid, idx + 1) if pd.notna(raw_rid) else (idx + 1)
            ws_line.cell(row=line_row, column=3, value=line_key_val)

            raw_lo = _pick_source_val(row, col_lookup, "lineorder")
            line_order_val = _safe_int_or_val(raw_lo, line_key_val) if pd.notna(raw_lo) else line_key_val
            ws_line.cell(row=line_row, column=4, value=line_order_val)

            ws_line.cell(row=line_row, column=5, value=clean_val(_pick_source_val(row, col_lookup, "linecompany")) or "LE01")

            acct_clean = clean_ledger_account(_pick_source_val(row, col_lookup, "ledgeraccount"))
            if acct_clean is None:
                missing_ledger_rows += 1
            ws_line.cell(row=line_row, column=6, value=acct_clean)
            ws_line.cell(row=line_row, column=7, value=clean_val(_pick_source_val(row, col_lookup, "accountset")) or "ACCOUNT_SET")

            deb_val = clean_amount(_pick_source_val(row, col_lookup, "debitamount"))
            crd_val = clean_amount(_pick_source_val(row, col_lookup, "creditamount"))

            if deb_val is not None:
                ws_line.cell(row=line_row, column=10, value=deb_val)
                total_debits += deb_val

            if crd_val is not None:
                ws_line.cell(row=line_row, column=11, value=crd_val)
                total_credits += crd_val

            ws_line.cell(row=line_row, column=12, value=clean_val(_pick_source_val(row, col_lookup, "linecurrency")) or "USD")

            # Col T (20): Memo - mapped directly from LineMemo. If empty or "NULL", left blank with no value (no fallback)
            memo = clean_memo(_pick_source_val(row, col_lookup, "linememo"))
            ws_line.cell(row=line_row, column=20, value=memo)

            ws_line.cell(row=line_row, column=21, value=clean_val(_pick_source_val(row, col_lookup, "lineextref")))
            ws_line.cell(row=line_row, column=22, value=parse_date(_pick_source_val(row, col_lookup, "budgetdate")))
            ws_line.cell(row=line_row, column=23, value=clean_val(_pick_source_val(row, col_lookup, "revenuecategory")))

            # Map Spend Category using Spend Categories.xlsx
            acct_key = str(acct_clean).strip() if acct_clean is not None else ""
            mapped_sc = spend_map.get(acct_key) or clean_val(_pick_source_val(row, col_lookup, "spendcategory"))
            ws_line.cell(row=line_row, column=25, value=mapped_sc)
            if mapped_sc:
                spend_matched_count += 1

            cc_3digit = clean_cost_center(_pick_source_val(row, col_lookup, "costcenter"))
            cell_cc = ws_line.cell(row=line_row, column=27, value=cc_3digit)
            if cc_3digit is not None:
                cell_cc.number_format = "@"

            if col_intercompany:
                interco_val = clean_intercompany_affiliate(_pick_source_val(row, col_lookup, "intercompanyaffiliate"))
                ws_line.cell(row=line_row, column=col_intercompany, value=interco_val)
                if interco_val is not None:
                    interco_mapped_count += 1

            ws_line.cell(row=line_row, column=col_balancing_affiliate, value=clean_val(_pick_source_val(row, col_lookup, "balancingworktagaffiliate")))

            # Auto-discovered line columns (any extra source or target columns)
            for am in line_auto_mappings:
                raw_v = row.get(am["source_col"])
                tgt_h = (am.get("target_header") or "").lower()
                if "affiliate" in tgt_h or "affliate" in tgt_h or am.get("field_key") == "intercompanyaffiliate":
                    val = clean_intercompany_affiliate(raw_v)
                else:
                    val = _coerce_auto_val(raw_v, am["target_format"])
                if val is not None:
                    ws_line.cell(row=line_row, column=am["target_col_idx"], value=val)

            line_row += 1

        total_journals = len(unique_headers)
        total_lines_written = len(df)
        integrity_errors, variance = _validate_accounting_invariants(
            total_lines=total_lines_written,
            total_debits=total_debits,
            total_credits=total_credits,
            missing_ledger_rows=missing_ledger_rows,
        )

        print(f"\n[2026 MAPPING SUMMARY] Mapped '{source_file}':")
        print(f"  - Sheet 1 ('{SHEET_HEADER}'): {total_journals} journal header rows written (Rows 6 to {hdr_row - 1})")
        print(f"  - Sheet 2 ('{SHEET_LINES}'): {total_lines_written} journal line rows written (Rows 6 to {line_row - 1})")
        print(f"  - Spend Categories Mapped: {spend_matched_count} / {total_lines_written} lines from '{SPEND_MAPPING_FILE}'")
        if col_intercompany:
            print(f"  - Intercompany Affiliate Mapped: {interco_mapped_count} / {total_lines_written} lines (Col {openpyxl.utils.get_column_letter(col_intercompany)})")
        print(f"  - Auto-Discovered Extra Mappings: {len(all_auto_mappings)}")
        print(f"  - Total Debits:  ${total_debits:,.2f}")
        print(f"  - Total Credits: ${total_credits:,.2f}")
        print(f"  - Net Variance:  ${variance:,.2f} ({'BALANCED' if variance == 0 else 'UNBALANCED'})")

    else:
        raise ValueError(f"Target '{excel_template}' must be a two-sheet template ('{SHEET_HEADER}' and '{SHEET_LINES}').")

    # Strictly enforce Column E (5) and Column U (21) blank in Import Accounting Journal sheet
    for r_idx in range(6, ws_hdr.max_row + 1):
        ws_hdr.cell(row=r_idx, column=5, value=None)
        ws_hdr.cell(row=r_idx, column=21, value=None)

    # F-11 / T-14: Reject output if accounting integrity invariants fail (never silently repair or claim success)
    if integrity_errors:
        wb.close()
        err_msg = "Accounting integrity check failed: " + " ".join(integrity_errors)
        _run_logger.warning("event=accounting_integrity_failed variance=%s errors=%d", variance, len(integrity_errors))
        return {
            "success": False,
            "integrity_passed": False,
            "integrity_errors": integrity_errors,
            "error": err_msg,
            "template_version": "v45.1",
            "source_file": source_file,
            "target_file": None,
            "total_journals": total_journals,
            "total_lines_written": total_lines_written,
            "total_source_rows": len(df),
            "spend_categories_mapped": spend_matched_count,
            "intercompany_mapped_count": interco_mapped_count,
            "auto_mapped_columns": all_auto_mappings,
            "total_debit": round(total_debits, 2),
            "total_credit": round(total_credits, 2),
            "variance": variance,
            "is_balanced": False,
            "output_file": None,
            "claude_ai": claude_res,
        }

    # Ensure target parent directory exists
    os.makedirs(os.path.dirname(output_file) if os.path.dirname(output_file) else ".", exist_ok=True)
    print(f"Saving workbook to output: {output_file}...")
    wb.save(output_file)

    # Only save synchronized root/output copies if no custom output_file was specified
    if not custom_output:
        for sync_path in [os.path.basename(output_file), os.path.join("output", os.path.basename(output_file))]:
            if os.path.abspath(output_file) != os.path.abspath(sync_path):
                try:
                    os.makedirs(os.path.dirname(sync_path) if os.path.dirname(sync_path) else ".", exist_ok=True)
                    wb.save(sync_path)
                    print(f"Also saved synchronized copy: {sync_path}")
                except Exception:
                    pass

    wb.close()
    transform_exec_sec = round(time.perf_counter() - t_exec_start, 2)
    total_sec = round(time.perf_counter() - t_total_start, 2)
    timings_payload = {
        "claude_mapping_sec": claude_mapping_sec,
        "validation_sec": validation_sec,
        "transform_exec_sec": transform_exec_sec,
        "total_sec": total_sec,
    }
    print(f"SUCCESS: Workday v45.1 file transformed and saved in {total_sec:.2f}s (Claude Mapping: {claude_mapping_sec:.2f}s | Python Exec: {transform_exec_sec:.2f}s).\n")

    claude_core_count = len(col_lookup.get("claude_bindings", {}))

    return {
        "success": True,
        "integrity_passed": True,
        "integrity_errors": [],
        "mapping_engine": "claude_ai",
        "claude_core_fields_mapped": claude_core_count,
        "fallback_reason": None,
        "template_version": "v45.1",
        "source_file": source_file,
        "target_file": output_file,
        "total_journals": total_journals,
        "total_lines_written": total_lines_written,
        "total_source_rows": len(df),
        "spend_categories_mapped": spend_matched_count,
        "intercompany_mapped_count": interco_mapped_count,
        "auto_mapped_columns": all_auto_mappings,
        "total_debit": round(total_debits, 2),
        "total_credit": round(total_credits, 2),
        "variance": variance,
        "is_balanced": variance == 0,
        "output_file": output_file,
        "timings": timings_payload,
        "claude_ai": claude_res,
    }

# ==============================================================================
# CODE FOR 2025 MAPPING (UNIFIED WITH TWO-SHEET V45.1 EXECUTION ENGINE)
# ==============================================================================
def process_journal_2025(source_file, excel_template, output_file=None, output_dir=None, use_claude=True, claude_api_key=None, claude_model=None, claude_plan=None):
    """
    Uses the exact same Claude-mapped two-sheet Import Accounting Journal (v45.1) execution pipeline.
    """
    return process_journal_2026(source_file, excel_template, output_file=output_file, output_dir=output_dir, use_claude=use_claude, claude_api_key=claude_api_key, claude_model=claude_model, claude_plan=claude_plan)

# ==============================================================================
# MAIN DISPATCHER & BULK PROCESSOR (MAX 12 FILES)
# ==============================================================================
def resolve_template_path(template_name):
    """Resolves Workday v45.1 Import Accounting Journal template ID or filename to full path."""
    if not template_name:
        return find_target_file("Import_Accounting_Journal_v45.1.template.xlsx")
    req = str(template_name).strip()
    for tpl in TARGET_TEMPLATES:
        if req.lower() in (tpl["id"].lower(), tpl["version"].lower(), tpl["filename"].lower()):
            return find_target_file(tpl["filename"])
    return find_target_file(req)

def process_journal(source_file=None, excel_template=None, output_file=None, output_dir=None, use_claude=True, claude_api_key=None, claude_model=None, claude_plan=None):
    if excel_template is None:
        excel_template = find_target_file("Import_Accounting_Journal_v45.1.template.xlsx")
    else:
        excel_template = resolve_template_path(excel_template)

    if source_file is None or str(source_file).lower() in ("all", "both"):
        print("\n=== Processing BOTH 2025 and 2026 Accounting Journal Files ===")
        src_2026 = find_source_file("Accounting_Journal_Raw_LE01_202601.xlsx")
        if not os.path.exists(src_2026):
            src_2026 = find_source_file("Accounting_Journal_Raw_02_202601.xlsx")

        src_2025 = find_source_file("Accounting_Journal_Raw_LE01_202501.xlsx")
        if not os.path.exists(src_2025):
            src_2025 = find_source_file("Accounting_Journal_RawAgg_01_202501.xlsx")

        res_2026 = process_journal(source_file=src_2026, excel_template=excel_template, output_dir=output_dir, use_claude=use_claude, claude_api_key=claude_api_key, claude_model=claude_model)
        res_2025 = process_journal(source_file=src_2025, excel_template=excel_template, output_dir=output_dir, use_claude=use_claude, claude_api_key=claude_api_key, claude_model=claude_model)
        return {"2026": res_2026, "2025": res_2025}

    resolved_source = find_source_file(source_file)
    if not os.path.exists(resolved_source):
        resolved_source = source_file

    if not os.path.exists(excel_template):
        raise FileNotFoundError(f"Cannot find target template: {excel_template}")

    # Verify required v45.1 Import Accounting Journal two-sheet structure
    wb = openpyxl.load_workbook(excel_template, read_only=True)
    sheets = wb.sheetnames
    wb.close()

    if SHEET_HEADER not in sheets or SHEET_LINES not in sheets:
        raise ValueError(
            f"Unsupported Workday EIB template '{excel_template}': expected two-sheet v45.1 sheets "
            f"'{SHEET_HEADER}' and '{SHEET_LINES}'."
        )

    if "2025" in str(resolved_source):
        return process_journal_2025(resolved_source, excel_template, output_file, output_dir=output_dir, use_claude=use_claude, claude_api_key=claude_api_key, claude_model=claude_model, claude_plan=claude_plan)
    return process_journal_2026(resolved_source, excel_template, output_file, output_dir=output_dir, use_claude=use_claude, claude_api_key=claude_api_key, claude_model=claude_model, claude_plan=claude_plan)

def process_bulk(source_files, excel_template=None, output_dir=None, output_prefix=None, use_claude=True, claude_api_key=None, claude_model=None):
    """Processes up to 12 source files sequentially into the selected Workday EIB template."""
    if not source_files:
        raise ValueError("No source files provided for bulk processing.")
    if len(source_files) > MAX_BULK_FILES:
        raise ValueError(f"Bulk processing supports a maximum of {MAX_BULK_FILES} files per batch (received {len(source_files)}).")

    tpl_path = resolve_template_path(excel_template) if excel_template else resolve_template_path("v45")
    tpl_ver = _detect_template_version_tag(tpl_path)
    out_dir = output_dir if (output_dir and os.path.isdir(output_dir)) else os.path.join("output", datetime.date.today().strftime("%Y-%m-%d"))
    os.makedirs(out_dir, exist_ok=True)

    results = []
    used_names = set()
    total_lines = 0
    total_debits = 0.0
    total_credits = 0.0
    succeeded = 0
    failed = 0

    for idx, src in enumerate(source_files, 1):
        bname = os.path.basename(str(src))
        stem = os.path.splitext(bname)[0] or f"File_{idx}"
        if output_prefix and str(output_prefix).strip():
            clean_pfx = os.path.splitext(os.path.basename(str(output_prefix).strip()))[0]
            candidate_name = f"{clean_pfx}_{stem}.xlsx"
        else:
            candidate_name = f"{stem}_{tpl_ver}.xlsx"

        # Prevent collisions if duplicate basenames exist in the batch
        if candidate_name.lower() in used_names:
            candidate_name = f"{os.path.splitext(candidate_name)[0]}_{idx}.xlsx"
        used_names.add(candidate_name.lower())
        out_path = os.path.join(out_dir, candidate_name)

        try:
            res = process_journal(source_file=src, excel_template=tpl_path, output_file=out_path, output_dir=out_dir, use_claude=use_claude, claude_api_key=claude_api_key, claude_model=claude_model)
            results.append(res)
            total_lines += res.get("total_lines_written", 0)
            total_debits += float(res.get("total_debit", 0.0))
            total_credits += float(res.get("total_credit", 0.0))
            if res.get("success"):
                succeeded += 1
            else:
                failed += 1
        except Exception as e:
            failed += 1
            err = safe_error("process_bulk_item", e, "Failed to process file. Check the application log.")
            results.append({
                **err,
                "source_file": os.path.basename(str(src)),
                "output_file": None
            })

    return {
        "success": failed == 0,
        "max_bulk_files": MAX_BULK_FILES,
        "total_files": len(source_files),
        "succeeded": succeeded,
        "failed": failed,
        "template_version": tpl_ver,
        "output_dir": out_dir,
        "total_lines_written": total_lines,
        "total_debit": round(total_debits, 2),
        "total_credit": round(total_credits, 2),
        "variance": round(total_debits - total_credits, 2),
        "results": results
    }

def main():
    parser = argparse.ArgumentParser(description="Workday Accounting Journal EIB Ingest Agent")
    parser.add_argument("--source", "-s", help="Source file (Excel or CSV), or 'all' to process both", default=None)
    parser.add_argument("--target", "-t", help="Target Excel base template", default=None)
    parser.add_argument("--all", "-a", action="store_true", help="Process both 2025 and 2026 files")
    parser.add_argument("--bulk", "-b", nargs="+", help=f"Bulk process up to {MAX_BULK_FILES} source files", default=None)
    parser.add_argument("--output-dir", "-o", help="Destination folder for output files", default=None)
    parser.add_argument("--analyze", action="store_true", help="Analyze source and target schemas without generating files")
    parser.add_argument("--claude", "--ai", action="store_true", help="Enable Claude AI Agent mapping")
    parser.add_argument("--api-key", help="Anthropic / Claude API Key", default=None)
    parser.add_argument("--model", help="Claude model name", default=None)
    args = parser.parse_args()

    if args.analyze and args.source:
        import json
        report = analyze_schema(args.source, args.target, use_claude=args.claude, claude_api_key=args.api_key, claude_model=args.model)
        print(json.dumps(report, indent=2, default=str))
        return

    if args.bulk:
        summary = process_bulk(args.bulk, excel_template=args.target, output_dir=args.output_dir, use_claude=args.claude, claude_api_key=args.api_key, claude_model=args.model)
        print(f"\n[BULK SUMMARY] {summary['succeeded']}/{summary['total_files']} files processed -> {summary['output_dir']}")
        return

    if args.all:
        process_journal(source_file="all", excel_template=args.target, output_dir=args.output_dir, use_claude=args.claude, claude_api_key=args.api_key, claude_model=args.model)
        return

    # Discover available files in source and target directories as well as root
    existing_sources = [f for f in DEFAULT_SOURCE_FILES if os.path.exists(f)]
    for folder in [".", "source"]:
        if os.path.exists(folder):
            for fname in os.listdir(folder):
                full_p = os.path.join(folder, fname) if folder != "." else fname
                if (fname.endswith(".xlsx") or fname.endswith(".csv")) and "raw" in fname.lower() and full_p not in existing_sources:
                    existing_sources.append(full_p)
    existing_sources.append("Process BOTH 2025 and 2026 files")

    existing_targets = [f for f in DEFAULT_TARGET_FILES if os.path.exists(f)]
    for folder in [".", "target"]:
        if os.path.exists(folder):
            for fname in os.listdir(folder):
                full_p = os.path.join(folder, fname) if folder != "." else fname
                if fname.endswith(".xlsx") and "import" in fname.lower() and full_p not in existing_targets:
                    existing_targets.append(full_p)

    # 1. Ask user which file to select (show source file names)
    if args.source:
        chosen_source = args.source
    else:
        chosen_source = select_file_interactive(
            "Select source accounting file to process:",
            existing_sources,
            default_index=0
        )

    if "both" in chosen_source.lower() or "all" in chosen_source.lower():
        process_journal(source_file="all", excel_template=args.target, output_dir=args.output_dir, use_claude=args.claude, claude_api_key=args.api_key, claude_model=args.model)
        return

    # 2. Ask user where to map the data (show base template name)
    if args.target:
        chosen_target = args.target
    else:
        chosen_target = select_file_interactive(
            "Select base Workday EIB template to map data into:",
            existing_targets,
            default_index=0
        )

    # 3. Execute mapping individually via dispatcher
    process_journal(source_file=chosen_source, excel_template=chosen_target, output_dir=args.output_dir, use_claude=args.claude, claude_api_key=args.api_key, claude_model=args.model)

if __name__ == "__main__":
    main()