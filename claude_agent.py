import json
import os
import re
import sys
import time
import urllib.error
import urllib.request

try:
    import keyring
    from keyring.errors import KeyringError, PasswordDeleteError
except ImportError:
    keyring = None
    KeyringError = Exception
    PasswordDeleteError = Exception

from security_utils import (
    CredentialStoreError,
    KEYRING_SERVICE,
    UserValidationError,
    get_secure_subdir,
    get_security_logger,
    redact_sensitive_text,
    restrict_path_acl,
    safe_error,
)

# Support PyInstaller runtime extraction path
if hasattr(sys, "_MEIPASS"):
    BASE_DIR = sys._MEIPASS
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

KEYRING_ACCOUNT_ANTHROPIC = "anthropic_api_key"
ANTHROPIC_ENDPOINT = "https://api.anthropic.com/v1/messages"
HTTP_TIMEOUT_SECONDS = 30
MAX_HTTP_RETRIES = 1
MAX_AI_RESPONSE_BYTES = 256 * 1024  # 256 KiB cap on AI response payload
MIN_AI_AUTO_APPLY_CONFIDENCE = 0.85

DEFAULT_MODEL = "claude-sonnet-5-5"
FALLBACK_MODEL = "claude-haiku-5-5"
SUPPORTED_MODELS = [
    "claude-sonnet-5-5",
    "claude-haiku-5-5",
    "claude-opus-5-5",
    "claude-fable-5-2",
]

SKILL_RELATIVE_PATH = os.path.join("skills", "workday-eib-mapper", "SKILL.md")

# F-07: Strict allowlist of non-sensitive structural/categorical fields that may ever have
# sanitized enum samples included when allowlisted preview is enabled (default is schema-only).
# Unknown fields are default-denied.
ALLOWLISTED_ENUM_SOURCE_FIELDS = frozenset({
    "currency",
    "currencycode",
    "linecurrency",
    "ledgertype",
    "addonlyjournal",
    "addonly",
    "recordquantity",
    "journalsource",
})
_SAFE_ENUM_VALUE_RE = re.compile(r"^[A-Za-z0-9_\-]{1,24}$")

# Complete Workday EIB core mapping schema that Claude AI Agent maps end-to-end
# (Local deterministic engine acts as automatic fallback and enforces post-mapping invariants).
ALLOWED_AI_CORE_KEYS = frozenset({
    "header_key",
    "journal_key",
    "add_only",
    "company",
    "line_company",
    "currency",
    "line_currency",
    "ledger_type",
    "book_code",
    "accounting_date",
    "journal_source",
    "journal_entry_memo",
    "journal_ext_ref",
    "journal_number",
    "line_key",
    "line_order",
    "ledger_account",
    "account_set",
    "debit",
    "credit",
    "memo",
    "line_ext_ref",
    "budget_date",
    "cost_center",
    "intercompany_affiliate",
    "spend_category",
    "revenue_category",
    "balancing_worktag",
    "custom_organization",
    "custom_worktag_1",
})

# Anti-swap token sets used for independent validation of AI-proposed debit/credit columns (F-11)
_EXPLICIT_DEBIT_TOKENS = frozenset({"debit", "debitamount", "dramount", "dr", "debitusd", "amountdebit", "dramt"})
_EXPLICIT_CREDIT_TOKENS = frozenset({"credit", "creditamount", "cramount", "cr", "creditusd", "amountcredit", "cramt"})

# Mapping from Claude JSON core_mappings keys -> run_agent._CORE_SOURCE_ALIASES keys
CLAUDE_TO_INTERNAL_CORE_KEY = {
    "header_key": "headerkey",
    "journal_key": "journalkey",
    "add_only": "addonly",
    "company": "company",
    "line_company": "linecompany",
    "currency": "currency",
    "line_currency": "linecurrency",
    "ledger_type": "ledgertype",
    "book_code": "bookcode",
    "accounting_date": "accountingdate",
    "journal_source": "journalsource",
    "journal_entry_memo": "journalentrymemo",
    "journal_ext_ref": "journalextref",
    "journal_number": "journalnumber",
    "line_key": "row_id",
    "line_order": "lineorder",
    "ledger_account": "ledgeraccount",
    "account_set": "accountset",
    "debit": "debitamount",
    "credit": "creditamount",
    "memo": "linememo",
    "line_ext_ref": "lineextref",
    "budget_date": "budgetdate",
    "cost_center": "costcenter",
    "intercompany_affiliate": "intercompanyaffiliate",
    "spend_category": "spendcategory",
    "revenue_category": "revenuecategory",
    "balancing_worktag": "balancingworktagaffiliate",
    "custom_organization": "customorganization",
    "custom_worktag_1": "customworktag1",
}

# Target Workday headers AI is allowed to map non-critical source columns to (normalized tokens)
AI_MAPPABLE_TARGET_HEADERS_NORM = frozenset({
    "intercompanyaffiliate",
    "balancingworktag",
    "balancingworktagaffiliate",
    "costcenter",
    "spendcategory",
    "revenuecategory",
    "customorganization",
    "region",
    "bankaccount",
    "loan",
    "customworktag1",
    "customworktag2",
    "customworktag3",
    "customworktag4",
    "customworktag5",
    "supplier",
    "customer",
    "fund",
    "grant",
    "program",
    "project",
    "location",
    "taxcode",
    "taxrate",
    "taxtype",
    "taxapplicability",
    "documentlink",
    "bookcode",
    "journalnumber",
    "adjustmentjournal",
    "includetaxlines",
    "createreversal",
    "reversaldate",
    "currencyratetype",
    "excludefromspendreport",
    "externalbusinessentityname",
    "externalbusinessentityaddress",
    "externalbusinessentitytaxid",
    "externalsupplierinvoicesource",
    "unitofmeasure",
})

# Normalized source column tokens that are critical and must NEVER be re-targeted by AI
CRITICAL_SOURCE_TOKENS = frozenset({
    "debit", "debitamount", "dramount", "dr",
    "credit", "creditamount", "cramount", "cr",
    "company", "companyreferenceid", "companycode", "linecompany", "linecompanyreferenceid",
    "currency", "currencycode", "linecurrency",
    "ledgeraccount", "ledgeraccountreferenceid", "glaccount", "accountnumber",
    "accountingdate", "postingdate",
    "headerkey", "journalkey", "accountingjournalid",
})

_SUSPICIOUS_OUTPUT_RE = re.compile(
    r"(?:^[\s]*[=+@]|__import__|eval\s*\(|exec\s*\(|\.\.[/\\]|;\s*(?:drop|select|insert|delete|update)\b)",
    re.IGNORECASE,
)

logger = get_security_logger("claude_agent")


def _norm_token(name) -> str:
    if name is None:
        return ""
    s = str(name).strip().rstrip("*+").strip().lower()
    return re.sub(r"[^a-z0-9]+", "", s)


def _get_config_file_path() -> str:
    return os.path.join(get_secure_subdir("config"), "claude_config.json")


def _get_legacy_config_candidates() -> list[str]:
    cwd_cfg = os.path.join(os.path.abspath("."), "claude_config.json")
    return [cwd_cfg]


def is_external_ai_disabled_by_policy() -> bool:
    """
    Organization kill-switch (F-07): disables external AI entirely when
    WORKDAY_EIB_DISABLE_EXTERNAL_AI=1/true or policy.json sets disable_external_ai=true.
    """
    env_flag = os.environ.get("WORKDAY_EIB_DISABLE_EXTERNAL_AI", "").strip().lower()
    if env_flag in ("1", "true", "yes", "on"):
        return True
    for candidate in (
        os.path.join(get_secure_subdir("config"), "policy.json"),
        os.path.join(os.path.abspath("."), "policy.json"),
    ):
        if os.path.isfile(candidate):
            try:
                with open(candidate, "r", encoding="utf-8") as f:
                    pol = json.load(f)
                if isinstance(pol, dict) and pol.get("disable_external_ai") is True:
                    return True
            except Exception:
                pass
    return False


def _require_keyring():
    if keyring is None:
        raise CredentialStoreError(
            "Windows Credential Manager backend ('keyring') is not installed. "
            "Plaintext secret storage is disabled. Install 'keyring' to configure credentials."
        )
    return keyring


def save_api_key(value: str) -> None:
    """Stores the Anthropic API key in Windows Credential Manager (fails closed if unavailable)."""
    if not isinstance(value, str) or not value.strip():
        raise UserValidationError("API key is required.")
    cleaned = value.strip()
    if len(cleaned) < 10 or any(c in cleaned for c in ("\r", "\n", "\x00")):
        raise UserValidationError("Invalid Anthropic API key format.")
    kr = _require_keyring()
    try:
        kr.set_password(KEYRING_SERVICE, KEYRING_ACCOUNT_ANTHROPIC, cleaned)
    except Exception as exc:
        logger.error("event=keyring_save_failed target=anthropic_api_key exc_type=%s", type(exc).__name__)
        raise CredentialStoreError(
            "Unable to store Anthropic API key in Windows Credential Manager. "
            "Plaintext fallback is disabled; verify OS credential storage access."
        ) from exc


def load_api_key() -> str | None:
    """Reads the Anthropic API key from Windows Credential Manager (never plaintext JSON)."""
    if keyring is None:
        return None
    try:
        val = keyring.get_password(KEYRING_SERVICE, KEYRING_ACCOUNT_ANTHROPIC)
        return val.strip() if isinstance(val, str) and val.strip() else None
    except Exception as exc:
        logger.error("event=keyring_load_failed target=anthropic_api_key exc_type=%s", type(exc).__name__)
        return None


def delete_api_key() -> None:
    """Removes the Anthropic API key from Windows Credential Manager."""
    kr = _require_keyring()
    try:
        kr.delete_password(KEYRING_SERVICE, KEYRING_ACCOUNT_ANTHROPIC)
    except PasswordDeleteError:
        pass
    except Exception as exc:
        logger.error("event=keyring_delete_failed target=anthropic_api_key exc_type=%s", type(exc).__name__)
        raise CredentialStoreError("Unable to delete Anthropic API key from Windows Credential Manager.") from exc


def load_skill_text():
    """Loads the Workday EIB Mapping Skill instructions from disk or bundled resource."""
    candidates = [
        os.path.join(BASE_DIR, SKILL_RELATIVE_PATH),
        os.path.join(".", SKILL_RELATIVE_PATH),
        os.path.join(os.path.dirname(os.path.abspath(__file__)), SKILL_RELATIVE_PATH),
    ]
    for cand in candidates:
        if os.path.exists(cand):
            try:
                with open(cand, "r", encoding="utf-8") as f:
                    return f.read(), cand
            except Exception:
                pass

    fallback_skill = """
# Workday Accounting Journal EIB Mapping Skill (v45.1 Two-Sheet)
- Claude AI handles 100% of schema mapping; Python handles validation, transformation, and execution.
- Sheet 1 (Import Accounting Journal): headers; Sheet 2 (Journal Entry Line Replacement): lines.
- Prefer AccountingJournalID for journal_key (Col F); HeaderKey for header_key (Col B).
- Leave Col E (Accounting Journal) and Col U (Record Quantity) strictly blank; ignore *IDType columns.
- Map OptionalBalancingWorktags_Business_Unit_ID to Sheet 1 'Balancing Worktag' in auto_discovered_mappings.
- Never swap Debit and Credit columns.
"""
    return fallback_skill, "embedded_builtin"


# ==============================================================================
# F-07: PRIVACY TRANSFORMATION & SCHEMA-ONLY METADATA BUILDER
# ==============================================================================
def _infer_value_category(val) -> str:
    if val is None:
        return "null"
    if isinstance(val, bool):
        return "boolean"
    if isinstance(val, (int, float)):
        return "numeric"
    s = str(val).strip()
    if not s or s.upper() in ("NULL", "NONE", "NAN"):
        return "null"
    if re.match(r"^\d{4}[-/]\d{2}[-/]\d{2}", s) or re.match(r"^\d{2}[-/]\d{2}[-/]\d{4}", s):
        return "date"
    if re.match(r"^[+-]?[\d,]+(?:\.\d+)?$", s):
        return "numeric"
    if s.upper() in ("Y", "N", "YES", "NO", "TRUE", "FALSE"):
        return "flag_yn"
    return "text"


def _synthetic_example_for_type(inferred_type: str) -> str:
    return {
        "numeric": "100.00",
        "date": "2026-01-31",
        "flag_yn": "Y",
        "boolean": "true",
        "text": "<SYNTHETIC_TEXT>",
        "null": "<EMPTY>",
    }.get(inferred_type, "<SYNTHETIC_TEXT>")


def build_privacy_safe_ai_payload(
    source_columns: list[str],
    sample_rows: list[dict] | None,
    template_summary: dict,
    include_allowlisted_samples: bool = False,
) -> dict:
    """
    F-07 privacy transformation function:
    - Defaults to schema-only metadata (column names, inferred types, null counts, synthetic examples).
    - Never transmits raw accounting rows, memos, amounts, account/bank numbers, emails, phone numbers,
      employee/supplier/customer IDs, or any unknown column values.
    - When include_allowlisted_samples=True, ONLY strictly allowlisted structural/enum fields
      matching a short safe token regex may emit distinct normalized values.
    """
    safe_columns = [str(c).strip() for c in (source_columns or []) if c is not None and str(c).strip()]
    rows = sample_rows if isinstance(sample_rows, list) else []

    column_profiles = []
    allowlisted_preview = {}

    for col in safe_columns:
        type_counts: dict[str, int] = {}
        null_count = 0
        non_null_count = 0
        safe_enum_values = set()
        col_norm = _norm_token(col)
        is_allowlisted = include_allowlisted_samples and (col_norm in ALLOWLISTED_ENUM_SOURCE_FIELDS)

        for r in rows[:25]:
            if not isinstance(r, dict):
                continue
            v = r.get(col)
            cat = _infer_value_category(v)
            if cat == "null":
                null_count += 1
            else:
                non_null_count += 1
                type_counts[cat] = type_counts.get(cat, 0) + 1
                if is_allowlisted:
                    sv = str(v).strip()
                    # Defense-in-depth: scrub and enforce short strict alphanumeric/enum token
                    if sv and _SAFE_ENUM_VALUE_RE.match(sv) and redact_sensitive_text(sv) == sv:
                        safe_enum_values.add(sv)

        dominant_type = max(type_counts, key=type_counts.get) if type_counts else "null"
        profile = {
            "name": col,
            "inferred_type": dominant_type,
            "non_null_count": non_null_count,
            "null_count": null_count,
            "synthetic_example": _synthetic_example_for_type(dominant_type),
        }
        column_profiles.append(profile)
        if is_allowlisted and safe_enum_values:
            allowlisted_preview[col] = sorted(safe_enum_values)[:5]

    payload = {
        "task": "Propose semantic column mappings from source accounting schema to Workday EIB template.",
        "privacy_mode": "schema_only_plus_allowlisted_enums" if allowlisted_preview else "schema_only",
        "source_columns": safe_columns,
        "column_profiles": column_profiles,
        "target_template_info": template_summary,
    }
    if allowlisted_preview:
        payload["allowlisted_structural_values"] = allowlisted_preview
    return payload


# ==============================================================================
# F-11: STRICT AI MAPPING RESPONSE SCHEMA & ALLOWLIST VALIDATION
# ==============================================================================
def _contains_suspicious_payload(text: str) -> bool:
    if not isinstance(text, str):
        return False
    return bool(_SUSPICIOUS_OUTPUT_RE.search(text))


def validate_ai_mapping_response(
    parsed: dict,
    source_columns: list[str],
    target_template_schema: dict | None = None,
) -> dict:
    """
    Validates AI model output against a strict JSON schema, template headers, and allowlists (F-11).
    - Rejects non-objects, extra top-level keys, wrong types, unknown source columns,
      invalid sheet names, invalid target headers, out-of-range column indices, and code/formula strings.
    - Never permits AI to remap critical accounting fields (debit, credit, company, currency,
      ledger account, accounting date, journal/header key).
    - Separates high-confidence mappings (>= 0.85) from low-confidence items flagged for human review.
    """
    if not isinstance(parsed, dict):
        raise UserValidationError("AI mapping response must be a JSON object.")

    allowed_top_keys = {"reasoning_summary", "core_mappings", "auto_discovered_mappings", "special_rules"}
    extra_top = set(parsed.keys()) - allowed_top_keys
    if extra_top:
        raise UserValidationError(f"AI mapping response contained unexpected keys: {sorted(extra_top)}")

    source_col_set = set(source_columns or [])

    reasoning_summary = parsed.get("reasoning_summary", "")
    if not isinstance(reasoning_summary, str) or len(reasoning_summary) > 4000:
        raise UserValidationError("AI mapping response has invalid reasoning_summary.")
    if _contains_suspicious_payload(reasoning_summary):
        raise UserValidationError("AI mapping response contained unsafe content.")

    # Validate full-schema core_mappings proposed by Claude AI with independent safety invariants (F-11)
    raw_core = parsed.get("core_mappings", {})
    if raw_core is None:
        raw_core = {}
    if not isinstance(raw_core, dict):
        raise UserValidationError("AI mapping response 'core_mappings' must be an object.")
    extra_core = set(raw_core.keys()) - ALLOWED_AI_CORE_KEYS
    if extra_core:
        raise UserValidationError(f"AI mapping response contained disallowed core_mappings keys: {sorted(extra_core)}")

    validated_core = {}
    for k, v in raw_core.items():
        if v is None:
            continue
        if not isinstance(v, str) or _contains_suspicious_payload(v):
            raise UserValidationError(f"AI mapping response referenced invalid value for '{k}'.")
        v_clean = v.strip()
        if not v_clean:
            continue
        if v_clean not in source_col_set:
            # Skip optional unpresent column hints without failing the entire plan
            continue
        v_norm = _norm_token(v_clean)
        # Anti-swap safety guard: never allow Debit/Credit inversion
        if k == "debit" and v_norm in _EXPLICIT_CREDIT_TOKENS:
            raise UserValidationError(f"AI mapping attempted to map credit column '{v_clean}' to Debit Amount.")
        if k == "credit" and v_norm in _EXPLICIT_DEBIT_TOKENS:
            raise UserValidationError(f"AI mapping attempted to map debit column '{v_clean}' to Credit Amount.")
        # Prevent debit/credit columns from being hijacked into non-amount fields
        if k not in ("debit", "credit") and (v_norm in _EXPLICIT_DEBIT_TOKENS or v_norm in _EXPLICIT_CREDIT_TOKENS):
            raise UserValidationError(f"AI mapping attempted to reassign amount column '{v_clean}' to '{k}'.")
        validated_core[k] = v_clean

    if validated_core.get("debit") and validated_core.get("credit") and validated_core["debit"] == validated_core["credit"]:
        raise UserValidationError("AI mapping mapped both Debit Amount and Credit Amount to the same source column.")

    # Build authoritative lookup of valid target sheets & headers from the actual loaded v45.1 template
    valid_sheets: dict[str, dict[str, dict]] = {}
    if isinstance(target_template_schema, dict):
        for s_name, key in (
            ("Import Accounting Journal", "header_sheet"),
            ("Journal Entry Line Replacement", "lines_sheet"),
        ):
            entries = target_template_schema.get(key, [])
            valid_sheets[s_name] = {
                _norm_token(e.get("header")): e
                for e in entries
                if isinstance(e, dict) and e.get("header")
            }

    # Validate auto_discovered_mappings strictly
    raw_auto = parsed.get("auto_discovered_mappings", [])
    if raw_auto is None:
        raw_auto = []
    if not isinstance(raw_auto, list) or len(raw_auto) > 50:
        raise UserValidationError("AI mapping response 'auto_discovered_mappings' must be a bounded list.")

    allowed_item_keys = {
        "source_col",
        "target_sheet",
        "target_header",
        "target_col_idx",
        "target_col_letter",
        "confidence",
        "reasoning",
        "provenance",
    }
    accepted_mappings = []
    review_required_mappings = []
    core_mapped_sources = set(validated_core.values())

    for item in raw_auto:
        if not isinstance(item, dict):
            raise UserValidationError("AI auto_discovered_mappings entry must be an object.")
        extra_item = set(item.keys()) - allowed_item_keys
        if extra_item:
            raise UserValidationError(f"AI mapping entry contained unexpected keys: {sorted(extra_item)}")

        src_col = item.get("source_col")
        tgt_sheet = item.get("target_sheet")
        tgt_header = item.get("target_header")
        tgt_col_idx = item.get("target_col_idx")
        confidence = item.get("confidence", 0.0)
        reasoning = item.get("reasoning", "")

        if not isinstance(src_col, str) or src_col not in source_col_set or _contains_suspicious_payload(src_col):
            raise UserValidationError("AI mapping entry referenced unknown or invalid source column.")

        src_norm = _norm_token(src_col)
        # Always reject any attempt to remap explicit Debit/Credit columns via auto_discovered_mappings (F-11)
        if src_norm in _EXPLICIT_DEBIT_TOKENS or src_norm in _EXPLICIT_CREDIT_TOKENS:
            raise UserValidationError(f"AI mapping cannot remap critical financial source column '{src_col}'.")

        # If Claude already mapped this source column in core_mappings, or it is a non-amount core
        # companion column (e.g. AccountingJournalID alongside JournalKey) while core_mappings is active,
        # skip the duplicate auto_discovered entry cleanly instead of discarding Claude's valid plan.
        if src_col in core_mapped_sources:
            continue

        if src_norm in CRITICAL_SOURCE_TOKENS:
            if validated_core:
                continue
            raise UserValidationError(f"AI mapping cannot remap critical financial source column '{src_col}'.")

        if not isinstance(tgt_sheet, str) or not tgt_sheet.strip() or _contains_suspicious_payload(tgt_sheet):
            raise UserValidationError("AI mapping entry has invalid target_sheet.")
        if not isinstance(tgt_header, str) or not tgt_header.strip() or _contains_suspicious_payload(tgt_header):
            raise UserValidationError("AI mapping entry has invalid target_header.")
        if not isinstance(reasoning, str) or len(reasoning) > 1000 or _contains_suspicious_payload(reasoning):
            raise UserValidationError("AI mapping entry has invalid reasoning.")
        if not isinstance(confidence, (int, float)) or isinstance(confidence, bool) or not (0.0 <= float(confidence) <= 1.0):
            raise UserValidationError("AI mapping entry confidence must be a number between 0.0 and 1.0.")

        tgt_header_norm = _norm_token(tgt_header)

        # Validate against actual Workday template schema when provided
        resolved_col_idx = None
        resolved_header = tgt_header.strip()
        resolved_sheet = tgt_sheet.strip()

        if valid_sheets:
            if resolved_sheet not in valid_sheets:
                raise UserValidationError(f"AI mapping referenced invalid target sheet '{resolved_sheet}'.")
            sheet_hdrs = valid_sheets[resolved_sheet]
            if tgt_header_norm not in sheet_hdrs:
                raise UserValidationError(
                    f"AI mapping target header '{resolved_header}' does not exist in sheet '{resolved_sheet}'."
                )
            tpl_entry = sheet_hdrs[tgt_header_norm]
            resolved_header = tpl_entry.get("header", resolved_header)
            resolved_col_idx = tpl_entry.get("col_idx")
            if tgt_col_idx is not None:
                if not isinstance(tgt_col_idx, int) or isinstance(tgt_col_idx, bool) or tgt_col_idx < 1 or tgt_col_idx > 200:
                    raise UserValidationError("AI mapping target_col_idx is out of range.")
                if resolved_col_idx is not None and tgt_col_idx != resolved_col_idx:
                    # Prefer authoritative template column index if header matches cleanly
                    resolved_col_idx = tpl_entry.get("col_idx")
        elif tgt_col_idx is not None:
            if not isinstance(tgt_col_idx, int) or isinstance(tgt_col_idx, bool) or tgt_col_idx < 1 or tgt_col_idx > 200:
                raise UserValidationError("AI mapping target_col_idx is out of range.")
            resolved_col_idx = tgt_col_idx

        # If target header is not in the optional AI allowlist (e.g., already a core template column),
        # ignore it silently when valid in the template, or reject when not backed by a template header.
        if tgt_header_norm not in AI_MAPPABLE_TARGET_HEADERS_NORM:
            if valid_sheets:
                continue
            raise UserValidationError(f"AI mapping target header '{tgt_header}' is not in the permitted AI mapping allowlist.")

        clean_entry = {
            "source_col": src_col,
            "target_sheet": resolved_sheet,
            "target_header": resolved_header,
            "target_col_idx": resolved_col_idx,
            "confidence": round(float(confidence), 4),
            "reasoning": reasoning,
            "provenance": "ai_suggestion" if float(confidence) >= MIN_AI_AUTO_APPLY_CONFIDENCE else "review_required",
        }
        if float(confidence) >= MIN_AI_AUTO_APPLY_CONFIDENCE:
            accepted_mappings.append(clean_entry)
        else:
            review_required_mappings.append(clean_entry)

    # Validate special_rules
    raw_rules = parsed.get("special_rules", {})
    if raw_rules is None:
        raw_rules = {}
    if not isinstance(raw_rules, dict):
        raise UserValidationError("AI mapping response 'special_rules' must be an object.")
    allowed_rule_keys = {"strip_intercompany_underscores", "pad_cost_center_3_digits", "zero_amounts_as_float"}
    extra_rules = set(raw_rules.keys()) - allowed_rule_keys
    if extra_rules:
        raise UserValidationError(f"AI mapping response contained unexpected special_rules keys: {sorted(extra_rules)}")
    validated_rules = {}
    for rk, rv in raw_rules.items():
        if not isinstance(rv, bool):
            raise UserValidationError(f"AI mapping special_rule '{rk}' must be boolean.")
        validated_rules[rk] = rv

    return {
        "reasoning_summary": reasoning_summary,
        "core_mappings": validated_core,
        "auto_discovered_mappings": accepted_mappings,
        "review_required_mappings": review_required_mappings,
        "special_rules": validated_rules,
    }


class ClaudeAgent:
    """Claude AI Agent dedicated to Workday Accounting Journal EIB Schema Mapping (Hardened)."""

    def __init__(self, api_key=None, model=None):
        self._explicit_api_key = api_key.strip() if isinstance(api_key, str) and api_key.strip() else None
        self._migration_notice = None
        self._config_path = _get_config_file_path()
        self._settings = self._load_non_secret_settings()
        self._migrate_legacy_plaintext_config()
        self._model = model or self._settings.get("model") or os.environ.get("ANTHROPIC_MODEL", DEFAULT_MODEL)
        if self._model not in SUPPORTED_MODELS:
            self._model = DEFAULT_MODEL
        self.skill_text, self.skill_source = load_skill_text()

    def _load_non_secret_settings(self) -> dict:
        defaults = {
            "model": DEFAULT_MODEL,
            "ai_enabled": False,
            "ai_consent_acknowledged": False,
            "credential_ref": f"keyring:{KEYRING_SERVICE}/{KEYRING_ACCOUNT_ANTHROPIC}",
        }
        if os.path.isfile(self._config_path):
            try:
                with open(self._config_path, "r", encoding="utf-8") as f:
                    saved = json.load(f)
                if isinstance(saved, dict):
                    if saved.get("model") in SUPPORTED_MODELS:
                        defaults["model"] = saved["model"]
                    defaults["ai_enabled"] = bool(saved.get("ai_enabled", False))
                    defaults["ai_consent_acknowledged"] = bool(saved.get("ai_consent_acknowledged", False))
                    # Never leave an api_key field in our config file
                    if "api_key" in saved:
                        self._migrate_single_json_file(self._config_path)
            except Exception:
                pass
        return defaults

    def _save_non_secret_settings(self) -> None:
        payload = {
            "model": self._model,
            "ai_enabled": bool(self._settings.get("ai_enabled", False)),
            "ai_consent_acknowledged": bool(self._settings.get("ai_consent_acknowledged", False)),
            "credential_ref": f"keyring:{KEYRING_SERVICE}/{KEYRING_ACCOUNT_ANTHROPIC}",
        }
        os.makedirs(os.path.dirname(self._config_path), exist_ok=True)
        with open(self._config_path, "w", encoding="utf-8") as f:
            json.dump(payload, f, indent=2)
        restrict_path_acl(self._config_path, is_dir=False)

    def _migrate_single_json_file(self, path: str) -> None:
        if not os.path.isfile(path):
            return
        try:
            with open(path, "r", encoding="utf-8") as f:
                data = json.load(f)
        except Exception:
            return
        if not isinstance(data, dict) or not data.get("api_key"):
            return

        legacy_key = str(data.get("api_key", "")).strip()
        legacy_model = data.get("model")
        if legacy_model in SUPPORTED_MODELS:
            self._settings["model"] = legacy_model

        if legacy_key:
            try:
                save_api_key(legacy_key)
                # Strip plaintext api_key immediately after successful Credential Manager migration
                data.pop("api_key", None)
                data["credential_ref"] = f"keyring:{KEYRING_SERVICE}/{KEYRING_ACCOUNT_ANTHROPIC}"
                with open(path, "w", encoding="utf-8") as f:
                    json.dump(data, f, indent=2)
                self._save_non_secret_settings()
                self._migration_notice = "Migrated legacy Anthropic API key into Windows Credential Manager."
                logger.info("event=claude_key_migrated_to_keyring")
            except Exception as exc:
                self._migration_notice = (
                    "Migration of legacy claude_config.json key to Windows Credential Manager failed. "
                    "Please remove the old file and re-enter your API key."
                )
                logger.error("event=claude_key_migration_failed exc_type=%s", type(exc).__name__)

    def _migrate_legacy_plaintext_config(self) -> None:
        for cand in _get_legacy_config_candidates():
            if os.path.abspath(cand) != os.path.abspath(self._config_path):
                self._migrate_single_json_file(cand)

    def _get_active_api_key(self) -> str | None:
        """Resolves API key from explicit runtime argument, OS Credential Manager, or environment variable."""
        if self._explicit_api_key:
            return self._explicit_api_key
        key = load_api_key()
        if key:
            return key
        for var in ("ANTHROPIC_API_KEY", "CLAUDE_API_KEY", "ANTHROPIC_KEY"):
            val = os.environ.get(var)
            if val and val.strip():
                return val.strip()
        return None

    def set_config(self, api_key=None, model=None, ai_enabled=None, ai_consent_acknowledged=None):
        """
        Updates Claude settings. Stores API key ONLY in Windows Credential Manager (never JSON).
        Fails closed if Credential Manager is unavailable.
        """
        if model is not None and str(model).strip():
            m_clean = str(model).strip()
            if m_clean not in SUPPORTED_MODELS:
                raise UserValidationError(f"Unsupported Claude model '{m_clean}'.")
            self._model = m_clean
            self._settings["model"] = m_clean

        if api_key is not None:
            raw_key = str(api_key).strip()
            if raw_key == "":
                delete_api_key()
                self._explicit_api_key = None
            else:
                save_api_key(raw_key)
                self._explicit_api_key = None

        if ai_consent_acknowledged is not None:
            self._settings["ai_consent_acknowledged"] = bool(ai_consent_acknowledged)

        if ai_enabled is not None:
            want_enable = bool(ai_enabled)
            if want_enable:
                if is_external_ai_disabled_by_policy():
                    raise UserValidationError("External AI mapping is disabled by organization policy.")
                if not self._settings.get("ai_consent_acknowledged"):
                    raise UserValidationError(
                        "Explicit acknowledgement of external AI data transmission notice is required before enabling Claude AI."
                    )
                if not self._get_active_api_key():
                    raise UserValidationError("An Anthropic API key must be configured in Windows Credential Manager first.")
            self._settings["ai_enabled"] = want_enable

        self._save_non_secret_settings()
        return True

    def clear_credentials(self) -> bool:
        """Deletes the Anthropic API key from Windows Credential Manager and disables AI mode."""
        delete_api_key()
        self._explicit_api_key = None
        self._settings["ai_enabled"] = False
        self._save_non_secret_settings()
        logger.info("event=claude_credentials_cleared")
        return True

    def is_available(self) -> bool:
        if is_external_ai_disabled_by_policy():
            return False
        key = self._get_active_api_key()
        return bool(key and len(key) > 5)

    def is_opted_in(self) -> bool:
        return (
            not is_external_ai_disabled_by_policy()
            and bool(self._settings.get("ai_enabled", False))
            and bool(self._settings.get("ai_consent_acknowledged", False))
            and self.is_available()
        )

    def get_status(self) -> dict:
        has_key = bool(self._get_active_api_key())
        disabled_policy = is_external_ai_disabled_by_policy()
        return {
            "available": self.is_available(),
            "has_api_key": has_key,
            "has_key": has_key,
            "masked_key": "Configured (Windows Credential Manager)" if has_key else "",
            "model": self._model,
            "supported_models": list(SUPPORTED_MODELS),
            "ai_enabled": False if disabled_policy else bool(self._settings.get("ai_enabled", False)),
            "ai_consent_acknowledged": bool(self._settings.get("ai_consent_acknowledged", False)),
            "ai_disabled_by_policy": disabled_policy,
            "provider_endpoint": ANTHROPIC_ENDPOINT,
            "privacy_mode": "schema_only",
            "storage_backend": "Windows Credential Manager",
            "skill_loaded": bool(self.skill_text),
            "migration_notice": self._migration_notice,
        }

    def _call_anthropic_api(self, messages, system_prompt="", max_tokens=2500, temperature=None):
        """
        Makes a bounded HTTPS POST to Anthropic Messages API with strict timeout,
        bounded retries, response size limit, and zero sensitive payload logging.
        """
        if is_external_ai_disabled_by_policy():
            raise UserValidationError("External AI mapping is disabled by organization policy.")

        api_key = self._get_active_api_key()
        if not api_key:
            raise UserValidationError("Anthropic API key is not configured.")

        headers = {
            "x-api-key": api_key,
            "anthropic-version": "2023-06-01",
            "content-type": "application/json",
            "user-agent": "WorkdayEIBStudio-ClaudeAgent/2.0",
        }

        payload = {
            "model": self._model,
            "max_tokens": min(int(max_tokens), 8192),
            "messages": messages,
        }
        if system_prompt and system_prompt.strip():
            payload["system"] = system_prompt.strip()

        m_lower = (self._model or "").lower()
        deprecates_temperature = any(
            token in m_lower for token in ("fable", "5-2", "5-5", "-5-", "opus-5", "sonnet-5", "haiku-5")
        )
        if temperature is not None and not deprecates_temperature:
            payload["temperature"] = temperature

        def _execute(data_payload):
            req = urllib.request.Request(
                ANTHROPIC_ENDPOINT,
                data=json.dumps(data_payload).encode("utf-8"),
                headers=headers,
                method="POST",
            )
            with urllib.request.urlopen(req, timeout=HTTP_TIMEOUT_SECONDS) as resp:
                raw_bytes = resp.read(MAX_AI_RESPONSE_BYTES + 1)
                if len(raw_bytes) > MAX_AI_RESPONSE_BYTES:
                    raise RuntimeError("AI provider response exceeded maximum allowed size.")
                resp_data = json.loads(raw_bytes.decode("utf-8"))
                content_blocks = resp_data.get("content", [])
                text_parts = [b.get("text", "") for b in content_blocks if isinstance(b, dict) and b.get("type") == "text"]
                return "".join(text_parts), resp_data

        attempt = 0
        while True:
            try:
                return _execute(payload)
            except urllib.error.HTTPError as e:
                status_code = getattr(e, "code", 0)
                if status_code == 400 and "temperature" in payload:
                    payload.pop("temperature", None)
                    return _execute(payload)
                if status_code in (429, 502, 503, 504) and attempt < MAX_HTTP_RETRIES:
                    attempt += 1
                    time.sleep(1.0)
                    continue
                logger.error("event=anthropic_http_error status=%s", status_code)
                raise RuntimeError(f"Anthropic API request failed with HTTP {status_code}.") from None
            except Exception as e:
                if attempt < MAX_HTTP_RETRIES and isinstance(e, urllib.error.URLError):
                    attempt += 1
                    time.sleep(1.0)
                    continue
                logger.error("event=anthropic_network_error exc_type=%s", type(e).__name__)
                raise RuntimeError("Unable to reach Anthropic API endpoint.") from None

    def test_connection(self):
        """Tests Claude API key validity with a lightweight ping (returns generic safe errors)."""
        if is_external_ai_disabled_by_policy():
            return safe_error("test_claude_connection", UserValidationError("External AI is disabled by organization policy."))
        if not self.is_available():
            return safe_error("test_claude_connection", UserValidationError("No Anthropic API key configured."))
        try:
            msg = [{"role": "user", "content": "Respond with the word READY"}]
            text, _ = self._call_anthropic_api(msg, system_prompt="You are a ping tester.", max_tokens=10)
            return {
                "success": True,
                "message": "READY" if "READY" in (text or "").upper() else "Connected",
                "model": self._model,
            }
        except Exception as e:
            return safe_error("test_claude_connection", e, "Unable to connect to Anthropic API. Check your API key and network settings.")

    def analyze_and_map(self, source_columns, sample_rows, template_summary, include_allowlisted_samples=False):
        """
        Invokes Claude AI Agent using privacy-safe schema metadata (F-07) and validates
        the response against strict JSON schema and Workday template allowlists (F-11).
        """
        if is_external_ai_disabled_by_policy():
            return {
                "success": False,
                "error": "External AI mapping is disabled by organization policy.",
                "used_ai": False,
            }

        if not self.is_available():
            return {
                "success": False,
                "error": "Claude AI Agent is not configured. Open Engine Settings to configure your Anthropic API key and enable Claude AI.",
                "used_ai": False,
            }

        system_prompt = f"""You are the SOLE schema mapping agent for Workday Accounting Journal EIB Ingest Studio (v45.1 Two-Sheet).
Your job is to handle 100% of the semantic column mapping from raw source accounting columns (names + inferred data types) to the official Workday v45.1 EIB spreadsheet columns (Sheet 1: Import Accounting Journal; Sheet 2: Journal Entry Line Replacement).
There is NO local alias mapper in Python: Python ONLY performs mapping validation, data transformation, Spend Category lookup, $0.00 balance verification, and workbook execution using the exact column mappings you return.

You MUST adhere to the following authoritative domain skill instructions:
{self.skill_text}

OUTPUT INSTRUCTION:
Return ONLY a valid JSON object (no markdown code blocks, no preamble, no commentary outside JSON).
Map EVERY applicable core source column in core_mappings using the EXACT source column name (or null if absent).
IMPORTANT:
- Prefer AccountingJournalID for journal_key when both AccountingJournalID and JournalKey exist.
- Do NOT repeat columns already mapped in core_mappings inside auto_discovered_mappings.
- Use auto_discovered_mappings ONLY for extra non-core template columns present in the supplied template headers (e.g. OptionalBalancingWorktags_Business_Unit_ID -> Sheet 1 'Balancing Worktag', Supplier, Customer, Project, Fund, Grant, Location, Document Link, Exclude from Spend Report).
- Keep reasoning concise.
The JSON must strictly follow this exact schema (no extra keys):
{{
  "reasoning_summary": "High-level explanation of source schema and complete mapping strategy",
  "core_mappings": {{
    "header_key": "exact_source_column_name or null",
    "journal_key": "exact_source_column_name or null",
    "add_only": "exact_source_column_name or null",
    "company": "exact_source_column_name or null",
    "line_company": "exact_source_column_name or null",
    "currency": "exact_source_column_name or null",
    "line_currency": "exact_source_column_name or null",
    "ledger_type": "exact_source_column_name or null",
    "book_code": "exact_source_column_name or null",
    "accounting_date": "exact_source_column_name or null",
    "journal_source": "exact_source_column_name or null",
    "journal_entry_memo": "exact_source_column_name or null",
    "journal_ext_ref": "exact_source_column_name or null",
    "journal_number": "exact_source_column_name or null",
    "line_key": "exact_source_column_name or null",
    "line_order": "exact_source_column_name or null",
    "ledger_account": "exact_source_column_name or null",
    "account_set": "exact_source_column_name or null",
    "debit": "exact_source_column_name or null",
    "credit": "exact_source_column_name or null",
    "memo": "exact_source_column_name or null",
    "line_ext_ref": "exact_source_column_name or null",
    "budget_date": "exact_source_column_name or null",
    "cost_center": "exact_source_column_name or null",
    "intercompany_affiliate": "exact_source_column_name or null",
    "spend_category": "exact_source_column_name or null",
    "revenue_category": "exact_source_column_name or null",
    "balancing_worktag": "exact_source_column_name or null",
    "custom_organization": "exact_source_column_name or null",
    "custom_worktag_1": "exact_source_column_name or null"
  }},
  "auto_discovered_mappings": [
    {{
      "source_col": "exact_source_column_name",
      "target_sheet": "Import Accounting Journal or Journal Entry Line Replacement",
      "target_header": "exact_target_column_header_from_template",
      "target_col_idx": 12,
      "confidence": 0.95,
      "reasoning": "Brief semantic explanation"
    }}
  ],
  "special_rules": {{
    "strip_intercompany_underscores": true,
    "pad_cost_center_3_digits": true,
    "zero_amounts_as_float": true
  }}
}}
"""

        # F-07: Transmit ONLY privacy-safe schema metadata (and optionally strict allowlisted enum values)
        user_content = build_privacy_safe_ai_payload(
            source_columns=source_columns,
            sample_rows=sample_rows,
            template_summary=template_summary,
            include_allowlisted_samples=include_allowlisted_samples,
        )

        messages = [
            {"role": "user", "content": json.dumps(user_content, indent=2, default=str)}
        ]

        try:
            start_t = time.time()
            raw_text, _ = self._call_anthropic_api(messages, system_prompt=system_prompt, max_tokens=4096)
            elapsed = round(time.time() - start_t, 2)

            clean_text = (raw_text or "").strip()
            if clean_text.startswith("```"):
                lines = clean_text.splitlines()
                if lines and lines[0].startswith("```"):
                    lines = lines[1:]
                if lines and lines[-1].startswith("```"):
                    lines = lines[:-1]
                clean_text = "\n".join(lines).strip()

            try:
                parsed = json.loads(clean_text)
            except Exception as parse_exc:
                raise UserValidationError("AI provider returned malformed JSON; rejected before workbook modification.") from parse_exc

            # F-11: Strict JSON schema, template header, and allowlist validation
            validated = validate_ai_mapping_response(
                parsed=parsed,
                source_columns=source_columns,
                target_template_schema=template_summary,
            )

            return {
                "success": True,
                "used_ai": True,
                "model": self._model,
                "elapsed_seconds": elapsed,
                "privacy_mode": user_content.get("privacy_mode", "schema_only"),
                "reasoning_summary": validated["reasoning_summary"],
                "core_mappings": validated["core_mappings"],
                "auto_discovered_mappings": validated["auto_discovered_mappings"],
                "review_required_mappings": validated["review_required_mappings"],
                "special_rules": validated["special_rules"],
            }
        except Exception as e:
            err = safe_error("claude_analyze_and_map", e, "AI mapping failed validation. Falling back to local deterministic rules.")
            return {
                **err,
                "used_ai": False,
                "fallback_to_rules": True,
            }


# Singleton accessor
_agent_instance = None


def get_claude_agent():
    global _agent_instance
    if _agent_instance is None:
        _agent_instance = ClaudeAgent()
    return _agent_instance
