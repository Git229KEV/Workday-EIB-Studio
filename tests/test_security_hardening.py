"""
Comprehensive Security Hardening & Regression Test Suite (T-01 through T-17).

Validates remediation of Findings F-01 through F-11 and Cross-Cutting Controls 4.1–4.4.
"""

import base64
import io
import json
import os
import re
import threading
import zipfile
from unittest import mock

import openpyxl
import pytest

import claude_agent
import desktop_app
import fabric_connector
import run_agent
import security_utils


class InMemoryKeyring:
    """Mock OS Credential Manager backend for isolated unit tests."""

    def __init__(self, fail_on_set=False, fail_on_get=False):
        self.store = {}
        self.fail_on_set = fail_on_set
        self.fail_on_get = fail_on_get

    def set_password(self, service, username, password):
        if self.fail_on_set:
            raise RuntimeError("Credential Manager unavailable")
        self.store[(service, username)] = password

    def get_password(self, service, username):
        if self.fail_on_get:
            raise RuntimeError("Credential Manager unavailable")
        return self.store.get((service, username))

    def delete_password(self, service, username):
        if (service, username) not in self.store:
            raise claude_agent.PasswordDeleteError("Not found")
        del self.store[(service, username)]


def _make_valid_csv_bytes(balanced=True, memo="Normal Memo"):
    credit_amt = "100.00" if balanced else "50.00"
    csv_text = (
        "HeaderKey,AccountingJournalID,CompanyReferenceID,Currency,LedgerType,AccountingDate,"
        "JournalSource,ROW_ID,LineOrder,LineCompanyReferenceID,LedgerAccountReferenceID,"
        "LedgerAccountReferenceID_ParentID,DebitAmount,CreditAmount,LineCurrency,LineMemo,"
        "Worktag_Cost_Center_Reference_ID\n"
        f"1,J-001,LE01,USD,Actuals,2026-01-31,Manual_Journal,1,1,LE01,74900,ACCOUNT_SET,100.00,0.00,USD,{memo},90\n"
        f"1,J-001,LE01,USD,Actuals,2026-01-31,Manual_Journal,2,2,LE01,10000,ACCOUNT_SET,0.00,{credit_amt},USD,NULL,0\n"
    )
    return csv_text.encode("utf-8")


def _make_valid_xlsx_bytes():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append([
        "HeaderKey", "AccountingJournalID", "CompanyReferenceID", "Currency", "LedgerType",
        "AccountingDate", "ROW_ID", "LineOrder", "LedgerAccountReferenceID",
        "DebitAmount", "CreditAmount", "LineMemo", "Worktag_Cost_Center_Reference_ID"
    ])
    ws.append([1, "J-002", "LE01", "USD", "Actuals", "2026-01-31", 1, 1, 74900, 250.0, 0.0, "Valid", "90"])
    ws.append([1, "J-002", "LE01", "USD", "Actuals", "2026-01-31", 2, 2, 10000, 0.0, 250.0, "NULL", "0"])
    buf = io.BytesIO()
    wb.save(buf)
    wb.close()
    return buf.getvalue()


def _build_synthetic_v45_template(path):
    """Create a minimal Workday v45.1 two-sheet EIB template for clean CI checkouts."""
    wb = openpyxl.Workbook()
    ws_hdr = wb.active
    ws_hdr.title = run_agent.SHEET_HEADER
    hdr_cols = {
        2: "Header Key*",
        3: "Add Only",
        5: "Accounting Journal",
        6: "Accounting Journal ID",
        12: "Company*",
        13: "Currency*",
        14: "Ledger Type*",
        16: "Accounting Date*",
        17: "Journal Source*",
        21: "Record Quantity",
        22: "Journal Entry Memo",
        23: "External Reference ID",
        33: "Auto Complete",
    }
    for col_idx, name in hdr_cols.items():
        ws_hdr.cell(row=5, column=col_idx, value=name)

    ws_lines = wb.create_sheet(title=run_agent.SHEET_LINES)
    line_cols = {
        2: "Header Key",
        3: "Line Key",
        4: "Line Order",
        5: "Line Company",
        6: "Ledger Account",
        7: "Account Set",
        10: "Debit Amount",
        11: "Credit Amount",
        12: "Currency",
        20: "Memo",
        21: "External Reference ID",
        22: "Budget Date",
        23: "Revenue Category",
        25: "Spend Category",
        27: "Cost Center",
        29: "Intercompany Affiliate",
        31: "Balancing Worktag Affiliate",
    }
    for col_idx, name in line_cols.items():
        ws_lines.cell(row=5, column=col_idx, value=name)

    wb.save(str(path))
    wb.close()


def _build_synthetic_spend_categories(path):
    """Create a minimal Spend Categories lookup workbook for clean CI checkouts."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Ledger Account", "Spend Category"])
    ws.append([74900, "SC098"])
    ws.append([74800, "SC048"])
    ws.append([77100, "SC049"])
    wb.save(str(path))
    wb.close()


@pytest.fixture
def isolated_appdata(tmp_path, monkeypatch):
    app_dir = tmp_path / "appdata"
    monkeypatch.setenv("WORKDAY_EIB_APPDATA_DIR", str(app_dir))
    # Clear env secrets so tests remain deterministic
    for var in ("ANTHROPIC_API_KEY", "CLAUDE_API_KEY", "ANTHROPIC_KEY", "FABRIC_SECRET", "WORKDAY_EIB_DISABLE_EXTERNAL_AI"):
        monkeypatch.delenv(var, raising=False)

    # Support clean GitHub Actions checkouts where reference/template workbooks are excluded from Git
    orig_find_target = run_agent.find_target_file
    orig_find_source = run_agent.find_source_file
    if not os.path.exists(orig_find_target("Import_Accounting_Journal_v45.1.template.xlsx")):
        synth_tpl = tmp_path / "Import_Accounting_Journal_v45.1.template.xlsx"
        _build_synthetic_v45_template(synth_tpl)
        monkeypatch.setattr(run_agent, "find_target_file", lambda filename: str(synth_tpl))

    if not os.path.exists(orig_find_source("Spend Categories.xlsx")):
        synth_sc = tmp_path / "Spend Categories.xlsx"
        _build_synthetic_spend_categories(synth_sc)
        monkeypatch.setattr(
            run_agent,
            "find_source_file",
            lambda filename: str(synth_sc) if "spend" in filename.lower() else orig_find_source(filename),
        )

    return app_dir


# ==============================================================================
# T-01: F-01 — Anthropic API key never stored in plaintext JSON
# ==============================================================================
def test_t01_claude_key_uses_keyring_and_never_plaintext_json(isolated_appdata, monkeypatch):
    fake_kr = InMemoryKeyring()
    monkeypatch.setattr(claude_agent, "keyring", fake_kr)
    monkeypatch.setattr(claude_agent, "_get_legacy_config_candidates", lambda: [])

    agent = claude_agent.ClaudeAgent()
    secret_key = "sk-ant-test-secret-key-999999"
    agent.set_config(api_key=secret_key, model="claude-sonnet-5-5")

    # Key must be stored in Credential Manager mock
    assert fake_kr.store[(security_utils.KEYRING_SERVICE, claude_agent.KEYRING_ACCOUNT_ANTHROPIC)] == secret_key

    # JSON file must NOT contain the API key anywhere
    cfg_path = claude_agent._get_config_file_path()
    assert os.path.isfile(cfg_path)
    raw_json = open(cfg_path, "r", encoding="utf-8").read()
    assert secret_key not in raw_json
    parsed = json.loads(raw_json)
    assert "api_key" not in parsed
    assert parsed["model"] == "claude-sonnet-5-5"

    # Status must never reveal the raw key
    status = agent.get_status()
    assert status["has_api_key"] is True
    assert secret_key not in json.dumps(status)

    # Clear credentials removes it from Credential Manager
    agent.clear_credentials()
    assert (security_utils.KEYRING_SERVICE, claude_agent.KEYRING_ACCOUNT_ANTHROPIC) not in fake_kr.store
    assert agent.get_status()["has_api_key"] is False


def test_t01_claude_fail_closed_and_legacy_migration(isolated_appdata, tmp_path, monkeypatch):
    # Fail closed if Credential Manager fails (never fall back to plaintext JSON)
    failing_kr = InMemoryKeyring(fail_on_set=True)
    monkeypatch.setattr(claude_agent, "keyring", failing_kr)
    monkeypatch.setattr(claude_agent, "_get_legacy_config_candidates", lambda: [])

    agent = claude_agent.ClaudeAgent()
    with pytest.raises(security_utils.CredentialStoreError):
        agent.set_config(api_key="sk-ant-should-never-hit-disk")

    cfg_path = claude_agent._get_config_file_path()
    if os.path.exists(cfg_path):
        assert "sk-ant-should-never-hit-disk" not in open(cfg_path, encoding="utf-8").read()

    # Legacy migration strips plaintext key from old claude_config.json
    working_kr = InMemoryKeyring()
    monkeypatch.setattr(claude_agent, "keyring", working_kr)
    legacy_file = tmp_path / "legacy_claude_config.json"
    legacy_file.write_text(json.dumps({"api_key": "sk-ant-legacy-123456", "model": "claude-haiku-5-5"}), encoding="utf-8")
    monkeypatch.setattr(claude_agent, "_get_legacy_config_candidates", lambda: [str(legacy_file)])

    migrated_agent = claude_agent.ClaudeAgent()
    assert working_kr.store[(security_utils.KEYRING_SERVICE, claude_agent.KEYRING_ACCOUNT_ANTHROPIC)] == "sk-ant-legacy-123456"
    assert "sk-ant-legacy-123456" not in legacy_file.read_text(encoding="utf-8")
    assert "api_key" not in json.loads(legacy_file.read_text(encoding="utf-8"))
    assert migrated_agent.get_status()["has_api_key"] is True


# ==============================================================================
# T-02: F-02 — Fabric database secret never stored in plaintext JSON
# ==============================================================================
def test_t02_fabric_secret_uses_keyring_and_never_plaintext_json(isolated_appdata, tmp_path, monkeypatch):
    fake_kr = InMemoryKeyring()
    monkeypatch.setattr(fabric_connector, "keyring", fake_kr)
    monkeypatch.setattr(fabric_connector, "_get_legacy_config_path", lambda: str(tmp_path / "no_legacy.json"))
    monkeypatch.setattr(fabric_connector, "_get_legacy_plaintext_cache_path", lambda: str(tmp_path / "no_cache.bin"))

    fc = fabric_connector.FabricConnector()
    secret_val = "SuperSecretFabricPass!42"
    fc.save_config(
        server="example.datawarehouse.fabric.microsoft.com",
        database="wh_oneview",
        auth_mode="SqlPassword",
        username="svc_reader",
        secret=secret_val,
    )

    # Stored in Credential Manager under auth-mode-specific account
    expected_acct = fabric_connector._secret_account_name("SqlPassword")
    assert fake_kr.store[(security_utils.KEYRING_SERVICE, expected_acct)] == secret_val

    # Plaintext JSON contains NO secret
    cfg_path = fabric_connector._get_config_file_path()
    raw_cfg = open(cfg_path, "r", encoding="utf-8").read()
    assert secret_val not in raw_cfg
    assert "secret" not in json.loads(raw_cfg)

    # Status returns has_secret=True only, never raw secret
    st = fc.get_status()
    assert st["has_secret"] is True
    assert secret_val not in json.dumps(st)

    # Logout removes secret
    fc.logout()
    assert (security_utils.KEYRING_SERVICE, expected_acct) not in fake_kr.store
    assert fc.get_status()["has_secret"] is False


def test_t02_fabric_fail_closed_and_legacy_migration(isolated_appdata, tmp_path, monkeypatch):
    failing_kr = InMemoryKeyring(fail_on_set=True)
    monkeypatch.setattr(fabric_connector, "keyring", failing_kr)
    monkeypatch.setattr(fabric_connector, "_get_legacy_config_path", lambda: str(tmp_path / "no_legacy.json"))
    monkeypatch.setattr(fabric_connector, "_get_legacy_plaintext_cache_path", lambda: str(tmp_path / "no_cache.bin"))

    fc = fabric_connector.FabricConnector()
    with pytest.raises(security_utils.CredentialStoreError):
        fc.save_config(auth_mode="SqlPassword", username="u", secret="NeverWriteToJson!")

    # Legacy migration removes plaintext secret from old fabric_config.json
    working_kr = InMemoryKeyring()
    monkeypatch.setattr(fabric_connector, "keyring", working_kr)
    legacy_cfg = tmp_path / "fabric_config.json"
    legacy_cfg.write_text(
        json.dumps({
            "server": "srv.fabric.microsoft.com",
            "database": "wh_oneview",
            "auth_mode": "ActiveDirectoryServicePrincipal",
            "username": "client-id-123",
            "secret": "legacy-sp-secret-987",
        }),
        encoding="utf-8",
    )
    monkeypatch.setattr(fabric_connector, "_get_legacy_config_path", lambda: str(legacy_cfg))

    fc2 = fabric_connector.FabricConnector()
    acct = fabric_connector._secret_account_name("ActiveDirectoryServicePrincipal")
    assert working_kr.store[(security_utils.KEYRING_SERVICE, acct)] == "legacy-sp-secret-987"
    assert "legacy-sp-secret-987" not in legacy_cfg.read_text(encoding="utf-8")
    assert "secret" not in json.loads(legacy_cfg.read_text(encoding="utf-8"))
    assert fc2.get_status()["has_secret"] is True


# ==============================================================================
# T-03: F-03 — MSAL token cache uses Windows DPAPI persistence & logout removes it
# ==============================================================================
def test_t03_msal_dpapi_protected_cache_and_logout(isolated_appdata, tmp_path, monkeypatch):
    # Create a legacy plaintext token cache and confirm it is deleted on initialization
    legacy_bin = tmp_path / "fabric_token_cache.bin"
    legacy_bin.write_text('{"AccessToken": {"tok": "plaintext"}}', encoding="utf-8")
    monkeypatch.setattr(fabric_connector, "_get_legacy_plaintext_cache_path", lambda: str(legacy_bin))
    monkeypatch.setattr(fabric_connector, "_get_legacy_config_path", lambda: str(tmp_path / "no_legacy.json"))
    monkeypatch.setattr(fabric_connector, "keyring", InMemoryKeyring())

    fc = fabric_connector.FabricConnector()
    assert not legacy_bin.exists(), "Legacy plaintext token cache must be removed on startup"

    cache = fc._build_protected_token_cache()
    assert isinstance(cache, fabric_connector.PersistedTokenCache)
    assert isinstance(fc._persistence, fabric_connector.FilePersistenceWithDataProtection)

    # Write sample data through DPAPI persistence and verify plaintext is NOT on disk
    fc._persistence.save('{"RefreshToken": {"secret": "super-sensitive-refresh-token"}}')
    assert os.path.isfile(fc._cache_path)
    raw_disk_bytes = open(fc._cache_path, "rb").read()
    assert b"super-sensitive-refresh-token" not in raw_disk_bytes

    # Logout removes persisted DPAPI cache file
    fc.logout()
    assert not os.path.exists(fc._cache_path)

    # Fail closed if DPAPI persistence is unavailable
    monkeypatch.setattr(fabric_connector, "FilePersistenceWithDataProtection", None)
    with pytest.raises(security_utils.CredentialStoreError):
        fc._build_protected_token_cache()


# ==============================================================================
# T-04, T-05, T-06, T-07: F-04 & F-08 — Upload validation, parser limits & private staging
# ==============================================================================
def test_t04_oversized_upload_rejected_with_no_staged_file(isolated_appdata, monkeypatch):
    monkeypatch.setattr(security_utils, "MAX_UPLOAD_BYTES", 1024)
    api = desktop_app.DesktopApi()
    oversized_b64 = base64.b64encode(b"A" * 2048).decode("ascii")

    res = api.stage_uploaded_file("huge.csv", oversized_b64)
    assert res["success"] is False
    assert "error_id" in res
    staging_dir = security_utils.get_secure_subdir("staging")
    assert os.listdir(staging_dir) == [], "No staged file should remain after oversized upload rejection"


def test_t05_invalid_base64_empty_and_malformed_xlsx_rejected(isolated_appdata):
    api = desktop_app.DesktopApi()
    staging_dir = security_utils.get_secure_subdir("staging")

    # Invalid Base64
    res_b64 = api.stage_uploaded_file("bad.csv", "!!!NOT_VALID_BASE64!!!")
    assert res_b64["success"] is False

    # Empty file
    res_empty = api.stage_uploaded_file("empty.csv", "")
    assert res_empty["success"] is False

    # Malformed data URL
    res_dataurl = api.stage_uploaded_file("badurl.csv", "data:text/csv,notbase64")
    assert res_dataurl["success"] is False

    # Malformed XLSX (valid ZIP but missing OpenXML workbook structure)
    bad_zip_buf = io.BytesIO()
    with zipfile.ZipFile(bad_zip_buf, "w") as zf:
        zf.writestr("hello.txt", "not an xlsx")
    bad_xlsx_b64 = base64.b64encode(bad_zip_buf.getvalue()).decode("ascii")
    res_bad_xlsx = api.stage_uploaded_file("corrupt.xlsx", bad_xlsx_b64)
    assert res_bad_xlsx["success"] is False

    assert os.listdir(staging_dir) == [], "No staged files should remain after failed validations"


def test_t06_renamed_exe_wrong_extension_macro_xlsx_and_bad_utf8_rejected(isolated_appdata):
    api = desktop_app.DesktopApi()
    staging_dir = security_utils.get_secure_subdir("staging")

    # Executable renamed to .xlsx
    exe_bytes = b"MZ\x90\x00\x03\x00\x00\x00This program cannot be run in DOS mode."
    res_exe_xlsx = api.stage_uploaded_file("payload.xlsx", base64.b64encode(exe_bytes).decode("ascii"))
    assert res_exe_xlsx["success"] is False

    # Executable renamed to .csv
    res_exe_csv = api.stage_uploaded_file("payload.csv", base64.b64encode(exe_bytes).decode("ascii"))
    assert res_exe_csv["success"] is False

    # Disallowed extensions (.xls, .xlsm, .exe)
    valid_csv_b64 = base64.b64encode(_make_valid_csv_bytes()).decode("ascii")
    for bad_name in ("legacy.xls", "macro.xlsm", "binary.xlsb", "tool.exe"):
        r = api.stage_uploaded_file(bad_name, valid_csv_b64)
        assert r["success"] is False, f"{bad_name} must be rejected"

    # XLSX containing macro part (xl/vbaProject.bin)
    macro_buf = io.BytesIO()
    with zipfile.ZipFile(macro_buf, "w") as zf:
        zf.writestr("[Content_Types].xml", "<Types/>")
        zf.writestr("xl/workbook.xml", "<workbook/>")
        zf.writestr("xl/vbaProject.bin", b"macro-payload")
    res_macro = api.stage_uploaded_file("macro_hidden.xlsx", base64.b64encode(macro_buf.getvalue()).decode("ascii"))
    assert res_macro["success"] is False

    # CSV with invalid UTF-8 bytes
    bad_utf8 = b"Col1,Col2\n\xff\xfe\xfd,123\n"
    res_utf8 = api.stage_uploaded_file("bad_encoding.csv", base64.b64encode(bad_utf8).decode("ascii"))
    assert res_utf8["success"] is False

    assert os.listdir(staging_dir) == []


def test_t07_duplicate_concurrent_and_traversal_filenames_isolated(isolated_appdata):
    api = desktop_app.DesktopApi()
    csv_b64 = base64.b64encode(_make_valid_csv_bytes()).decode("ascii")

    # Upload same filename twice (and concurrently)
    results = []

    def _upload():
        results.append(api.stage_uploaded_file("../../journal.csv", csv_b64))

    t1 = threading.Thread(target=_upload)
    t2 = threading.Thread(target=_upload)
    t1.start()
    t2.start()
    t1.join()
    t2.join()

    assert len(results) == 2
    assert results[0]["success"] is True and results[1]["success"] is True
    assert results[0]["file_id"] != results[1]["file_id"]
    # Physical staging path must NOT be leaked to frontend
    assert "filepath" not in results[0]
    assert results[0]["filename"] == "journal.csv"

    # Both staged records must map to two distinct physical files inside private staging dir
    p1 = api._registry.resolve_source(results[0]["file_id"])["path"]
    p2 = api._registry.resolve_source(results[1]["file_id"])["path"]
    assert p1 != p2
    staging_dir = security_utils.get_secure_subdir("staging")
    assert security_utils.is_within_root(p1, staging_dir)
    assert security_utils.is_within_root(p2, staging_dir)

    # Cleanup removes staged files cleanly
    api.clear_queued_files()
    assert not os.path.exists(p1)
    assert not os.path.exists(p2)


# ==============================================================================
# T-08 & T-09: F-06 — Arbitrary bridge paths & output traversal rejected
# ==============================================================================
def test_t08_arbitrary_paths_rejected_through_bridge(isolated_appdata, tmp_path):
    api = desktop_app.DesktopApi()
    arbitrary_csv = tmp_path / "secret_payroll.csv"
    arbitrary_csv.write_bytes(_make_valid_csv_bytes())

    # Passing raw filesystem paths instead of registered opaque IDs must fail
    assert api.inspect_source_file(str(arbitrary_csv))["success"] is False
    assert api.analyze_schema(str(arbitrary_csv))["success"] is False
    assert api.process_journal(str(arbitrary_csv), "v45")["success"] is False
    assert api.process_bulk([str(arbitrary_csv)], "v45")["success"] is False
    assert api.open_in_explorer(str(tmp_path))["success"] is False
    assert api.open_in_excel(str(arbitrary_csv))["success"] is False


def test_t09_path_traversal_output_names_rejected_and_containment_enforced(isolated_appdata, tmp_path, monkeypatch):
    fake_kr = InMemoryKeyring()
    monkeypatch.setattr(claude_agent, "keyring", fake_kr)
    monkeypatch.setattr(claude_agent, "_get_legacy_config_candidates", lambda: [])
    agent = claude_agent.ClaudeAgent()
    agent.set_config(api_key="sk-ant-t09-containment-test", ai_consent_acknowledged=True, ai_enabled=True)
    plan_payload = {
        k: _make_standard_claude_plan()[k]
        for k in ("reasoning_summary", "core_mappings", "auto_discovered_mappings", "special_rules")
    }
    monkeypatch.setattr(agent, "_call_anthropic_api", lambda *a, **k: (json.dumps(plan_payload), {}))
    monkeypatch.setattr(claude_agent, "_agent_instance", agent)

    api = desktop_app.DesktopApi()
    approved_out = tmp_path / "approved_out"
    dir_id = api._registry.register_output_dir(str(approved_out))

    staged = api.stage_uploaded_file("valid.csv", base64.b64encode(_make_valid_csv_bytes()).decode("ascii"))
    assert staged["success"] is True
    file_id = staged["file_id"]

    for evil_name in ("../escape.xlsx", "..\\escape.xlsx", "sub/file.xlsx", "CON.xlsx", "evil.exe", "evil.bat"):
        res = api.process_journal(file_id, "v45", output_dir_id=dir_id, output_filename=evil_name)
        assert res["success"] is False, f"Output name '{evil_name}' must be rejected"

    # Valid filename writes strictly inside approved_out
    ok = api.process_journal(file_id, "v45", output_dir_id=dir_id, output_filename="Clean_Journal_2026")
    assert ok["success"] is True
    assert ok["output_id"].startswith("out_")
    out_real = api._registry.resolve_open_target(ok["output_id"])
    assert security_utils.is_within_root(out_real, str(approved_out))
    assert os.path.isfile(out_real)


# ==============================================================================
# T-10: F-05 — Webview navigation allowlist, origin guard & self-hosted CSP
# ==============================================================================
def test_t10_webview_navigation_allowlist_and_csp(isolated_appdata):
    html_path = os.path.abspath(os.path.join("frontend", "index.html"))
    file_uri = "file:///" + os.path.realpath(html_path).replace("\\", "/")

    # Allowed: exact local app page or exact loopback origin
    assert security_utils.is_allowed_navigation_url(file_uri, html_path) is True
    assert security_utils.is_allowed_navigation_url(
        "http://127.0.0.1:54321/index.html", html_path, allowed_loopback_origin="http://127.0.0.1:54321"
    ) is True

    # Denied: remote URLs, other file:// paths, javascript:, data:, blob:, other loopback ports
    for blocked in (
        "https://evil.example.com/phish",
        "http://evil.example.com/",
        "http://127.0.0.1:9999/index.html",
        "file:///C:/Windows/win.ini",
        "javascript:alert(1)",
        "data:text/html,<script>alert(1)</script>",
        "blob:null/1234",
    ):
        assert security_utils.is_allowed_navigation_url(
            blocked, html_path, allowed_loopback_origin="http://127.0.0.1:54321"
        ) is False, f"URL '{blocked}' must be blocked"

    # Bridge origin guard rejects calls if window navigated to an untrusted URL
    api = desktop_app.DesktopApi(allowed_html_path=html_path)
    fake_win = mock.MagicMock()
    fake_win.get_current_url.return_value = "https://attacker.example/exploit.html"
    api._window = fake_win
    res = api.get_default_paths()
    assert res["success"] is False

    # Frontend HTML enforces strict CSP and loads ZERO external scripts/stylesheets
    html = open(html_path, "r", encoding="utf-8").read()
    assert "Content-Security-Policy" in html
    assert "script-src 'self'" in html
    assert "connect-src 'none'" in html
    assert "https://cdn.tailwindcss.com" not in html
    assert "https://unpkg.com" not in html
    assert "https://fonts.googleapis.com" not in html


# ==============================================================================
# T-11: F-07 — External AI privacy, explicit opt-in & schema-only transmission
# ==============================================================================
def test_t11_claude_opt_in_policy_and_privacy_safe_transmission(isolated_appdata, monkeypatch):
    fake_kr = InMemoryKeyring()
    monkeypatch.setattr(claude_agent, "keyring", fake_kr)
    monkeypatch.setattr(claude_agent, "_get_legacy_config_candidates", lambda: [])

    agent = claude_agent.ClaudeAgent()
    agent.set_config(api_key="sk-ant-valid-test-key-0001")

    # Merely configuring an API key MUST NOT enable AI (local deterministic default)
    assert agent.is_opted_in() is False
    assert agent.get_status()["ai_enabled"] is False

    # Attempting to enable AI without consent acknowledgement fails
    with pytest.raises(security_utils.UserValidationError):
        agent.set_config(ai_enabled=True, ai_consent_acknowledged=False)

    # Policy kill-switch disables external AI completely
    monkeypatch.setenv("WORKDAY_EIB_DISABLE_EXTERNAL_AI", "1")
    assert claude_agent.is_external_ai_disabled_by_policy() is True
    assert agent.is_available() is False
    monkeypatch.delenv("WORKDAY_EIB_DISABLE_EXTERNAL_AI")

    # Capture actual request sent to Anthropic and confirm ZERO sensitive sample values leave the machine
    captured_payloads = []

    def fake_call(messages, system_prompt="", max_tokens=2500, temperature=None):
        captured_payloads.append(messages)
        return json.dumps({
            "reasoning_summary": "Schema-only mapping complete",
            "core_mappings": {},
            "auto_discovered_mappings": [],
            "special_rules": {},
        }), {}

    monkeypatch.setattr(agent, "_call_anthropic_api", fake_call)

    sensitive_rows = [{
        "Currency": "USD",
        "LedgerAccountReferenceID": "9988776655",
        "DebitAmount": 123456.78,
        "LineMemo": "Executive bonus for jane.doe@company.com SSN 123-45-6789",
        "SupplierName": "Acme Secret Vendor LLC",
        "BankAccount": "IBAN-DE89370400440532013000",
    }]
    res = agent.analyze_and_map(
        source_columns=list(sensitive_rows[0].keys()),
        sample_rows=sensitive_rows,
        template_summary={"is_two_sheet": True, "header_sheet": [], "lines_sheet": []},
    )
    assert res["success"] is True
    assert len(captured_payloads) == 1
    sent_text = json.dumps(captured_payloads[0])

    # None of the sensitive row values may appear in the outbound request
    for forbidden in (
        "9988776655",
        "123456.78",
        "jane.doe@company.com",
        "123-45-6789",
        "Acme Secret Vendor LLC",
        "IBAN-DE89370400440532013000",
        "Executive bonus",
    ):
        assert forbidden not in sent_text, f"Sensitive value '{forbidden}' leaked to Anthropic!"


# ==============================================================================
# T-12 & T-13: F-11 — Malformed AI JSON and malicious/invalid AI mappings rejected
# ==============================================================================
def test_t12_malformed_ai_json_rejected_before_workbook_write(isolated_appdata, monkeypatch):
    fake_kr = InMemoryKeyring()
    monkeypatch.setattr(claude_agent, "keyring", fake_kr)
    monkeypatch.setattr(claude_agent, "_get_legacy_config_candidates", lambda: [])

    agent = claude_agent.ClaudeAgent()
    agent.set_config(api_key="sk-ant-valid-test-key-0002")

    # 1. Invalid JSON syntax
    monkeypatch.setattr(agent, "_call_anthropic_api", lambda *a, **k: ("{not valid json", {}))
    res = agent.analyze_and_map(["ColA"], [], {"is_two_sheet": True, "header_sheet": [], "lines_sheet": []})
    assert res["success"] is False
    assert res["used_ai"] is False

    # 2. Extra unexpected top-level keys
    monkeypatch.setattr(
        agent,
        "_call_anthropic_api",
        lambda *a, **k: (json.dumps({"reasoning_summary": "ok", "evil_exec": "__import__('os')"}), {}),
    )
    res2 = agent.analyze_and_map(["ColA"], [], {"is_two_sheet": True, "header_sheet": [], "lines_sheet": []})
    assert res2["success"] is False


def test_t13_invalid_target_column_and_critical_field_remap_rejected(isolated_appdata):
    tpl_schema = {
        "is_two_sheet": True,
        "header_sheet": [{"col_idx": 12, "col": "L", "header": "Company*", "format": "Company"}],
        "lines_sheet": [
            {"col_idx": 10, "col": "J", "header": "Debit Amount", "format": "Number"},
            {"col_idx": 11, "col": "K", "header": "Credit Amount", "format": "Number"},
            {"col_idx": 32, "col": "AF", "header": "Exclude from Spend Report", "format": "Y/N"},
        ],
    }

    # Mapping to non-existent target column -> rejected
    with pytest.raises(security_utils.UserValidationError):
        claude_agent.validate_ai_mapping_response(
            {
                "reasoning_summary": "test",
                "auto_discovered_mappings": [{
                    "source_col": "CustomCol",
                    "target_sheet": "Journal Entry Line Replacement",
                    "target_header": "NonExistentColumn",
                    "confidence": 0.99,
                    "reasoning": "guess",
                }],
            },
            ["CustomCol"],
            tpl_schema,
        )

    # Attempting to remap DebitAmount -> Credit Amount -> rejected
    with pytest.raises(security_utils.UserValidationError):
        claude_agent.validate_ai_mapping_response(
            {
                "reasoning_summary": "malicious swap",
                "auto_discovered_mappings": [{
                    "source_col": "DebitAmount",
                    "target_sheet": "Journal Entry Line Replacement",
                    "target_header": "Credit Amount",
                    "confidence": 0.99,
                    "reasoning": "swap debit and credit",
                }],
            },
            ["DebitAmount", "CreditAmount"],
            tpl_schema,
        )

    # Low-confidence mapping (<0.85) is withheld for human review rather than auto-applied
    valid_res = claude_agent.validate_ai_mapping_response(
        {
            "reasoning_summary": "low confidence suggestion",
            "auto_discovered_mappings": [{
                "source_col": "Exclude_Spend",
                "target_sheet": "Journal Entry Line Replacement",
                "target_header": "Exclude from Spend Report",
                "target_col_idx": 32,
                "confidence": 0.60,
                "reasoning": "ambiguous column",
            }],
        },
        ["Exclude_Spend"],
        tpl_schema,
    )
    assert valid_res["auto_discovered_mappings"] == []
    assert len(valid_res["review_required_mappings"]) == 1
    assert valid_res["review_required_mappings"][0]["provenance"] == "review_required"


def _make_standard_claude_plan():
    """Returns a validated Claude AI mapping plan matching _make_valid_csv_bytes() columns."""
    return {
        "success": True,
        "used_ai": True,
        "model": "claude-sonnet-5-5",
        "reasoning_summary": "Mapped standard Workday accounting journal schema via SKILL.md.",
        "core_mappings": {
            "header_key": "HeaderKey",
            "journal_key": "AccountingJournalID",
            "company": "CompanyReferenceID",
            "currency": "Currency",
            "ledger_type": "LedgerType",
            "accounting_date": "AccountingDate",
            "journal_source": "JournalSource",
            "line_key": "ROW_ID",
            "line_order": "LineOrder",
            "line_company": "LineCompanyReferenceID",
            "ledger_account": "LedgerAccountReferenceID",
            "account_set": "LedgerAccountReferenceID_ParentID",
            "debit": "DebitAmount",
            "credit": "CreditAmount",
            "line_currency": "LineCurrency",
            "memo": "LineMemo",
            "cost_center": "Worktag_Cost_Center_Reference_ID",
        },
        "auto_discovered_mappings": [],
        "special_rules": {
            "strip_intercompany_underscores": True,
            "pad_cost_center_3_digits": True,
            "zero_amounts_as_float": True,
        },
    }


# ==============================================================================
# T-14: F-11 — Debit/Credit imbalance fails accounting integrity check
# ==============================================================================
def test_t14_debit_credit_imbalance_fails_integrity_check(isolated_appdata, tmp_path):
    unbalanced_csv = tmp_path / "unbalanced.csv"
    unbalanced_csv.write_bytes(_make_valid_csv_bytes(balanced=False))
    out_xlsx = tmp_path / "should_not_succeed.xlsx"

    res = run_agent.process_journal(
        source_file=str(unbalanced_csv),
        excel_template="v45",
        output_file=str(out_xlsx),
        claude_plan=_make_standard_claude_plan(),
    )
    assert res["success"] is False
    assert res["integrity_passed"] is False
    assert res["is_balanced"] is False
    assert abs(res["variance"] - 50.0) < 0.01
    assert not out_xlsx.exists(), "Unbalanced workbook must not be silently committed as successful"


# ==============================================================================
# T-15: F-10 & 4.4 — Generic UI error + correlation ID & redacted logs
# ==============================================================================
def test_t15_db_exception_returns_generic_error_and_redacts_logs(isolated_appdata, monkeypatch):
    monkeypatch.setattr(fabric_connector, "keyring", InMemoryKeyring())
    fc = fabric_connector.FabricConnector()

    def boom_connect(timeout=30):
        raise RuntimeError(
            "ODBC error: Login failed for PWD=TopSecretDbPass99; "
            "x-api-key=sk-ant-secret1234567890; Bearer eyJhbGciOiJIUzI1NiJ9.eyJzdWIiOiIxMjM0NTY3ODkwIn0.signature12345"
        )

    monkeypatch.setattr(fc, "_connect", boom_connect)
    res = fc.test_connection()
    assert res["success"] is False
    assert "error_id" in res and len(res["error_id"]) >= 8
    # Raw secret/DB details must NEVER reach the UI response
    resp_text = json.dumps(res)
    assert "TopSecretDbPass99" not in resp_text
    assert "sk-ant-secret1234567890" not in resp_text
    assert "eyJhbGciOiJIUzI1NiJ9" not in resp_text

    # Redaction function scrubs secrets, JWTs, passwords, and emails from log records
    scrubbed = security_utils.redact_sensitive_text(
        "Failed PWD=MySecret123; api_key=sk-ant-abc123456789 user=alice@corp.example Bearer eyJhbGciOiJIUzI1NiJ9.eyJzdWIiOiIxMjM0NTY3ODkwIn0.abc123456789"
    )
    assert "MySecret123" not in scrubbed
    assert "sk-ant-abc123456789" not in scrubbed
    assert "alice@corp.example" not in scrubbed
    assert "eyJhbGciOiJIUzI1NiJ9" not in scrubbed


# ==============================================================================
# Cross-cutting 4.1: Spreadsheet / CSV formula injection neutralization
# ==============================================================================
def test_formula_injection_neutralized_while_preserving_numbers(isolated_appdata, tmp_path):
    assert security_utils.neutralize_formula_cell("=CMD|' /C calc'!A0") == "'=CMD|' /C calc'!A0"
    assert security_utils.neutralize_formula_cell("+SUM(A1:A2)") == "'+SUM(A1:A2)"
    assert security_utils.neutralize_formula_cell("@HYPERLINK(\"http://evil\")") == "'@HYPERLINK(\"http://evil\")"
    # Numeric values & strings preserved
    assert security_utils.neutralize_formula_cell(0.0) == 0.0
    assert security_utils.neutralize_formula_cell(-125.50) == -125.50
    assert security_utils.neutralize_formula_cell("-125.50") == "-125.50"

    # End-to-end check in generated Workday EIB workbook (Claude mapping -> Python validation/transformation/execution)
    csv_path = tmp_path / "formula_memo.csv"
    csv_path.write_bytes(_make_valid_csv_bytes(balanced=True, memo="=1+1"))
    out_path = tmp_path / "safe_out.xlsx"
    res = run_agent.process_journal(
        str(csv_path),
        "v45",
        output_file=str(out_path),
        claude_plan=_make_standard_claude_plan(),
    )
    assert res["success"] is True

    wb = openpyxl.load_workbook(str(out_path), data_only=False)
    ws_lines = wb[run_agent.SHEET_LINES]
    assert ws_lines.cell(row=6, column=20).value == "'=1+1"
    wb.close()


# ==============================================================================
# CLAUDE-PRIMARY FULL MAPPING + LOCAL RULE ENGINE AUTOMATIC FALLBACK
# ==============================================================================
def test_claude_primary_handles_entire_mapping_on_novel_erp_schema(isolated_appdata, tmp_path, monkeypatch):
    """Proves Claude AI Agent maps ALL header, line, and worktag fields end-to-end on a non-standard ERP schema."""
    fake_kr = InMemoryKeyring()
    monkeypatch.setattr(claude_agent, "keyring", fake_kr)
    monkeypatch.setattr(claude_agent, "_get_legacy_config_candidates", lambda: [])

    agent = claude_agent.ClaudeAgent()
    agent.set_config(api_key="sk-ant-primary-full-test-1234", ai_consent_acknowledged=True, ai_enabled=True)
    monkeypatch.setattr(claude_agent, "_agent_instance", agent)

    # Custom ERP headers that do NOT match any local deterministic alias
    novel_csv = tmp_path / "novel_erp.csv"
    novel_csv.write_text(
        "BatchRef,SeqNum,EntityOrg,CurrISO,TxnDt,GL_Code,Dr_Val,Cr_Val,Narr,DeptNum,PartnerCo\n"
        "ERP-2026-01,1,LE02,USD,2026-03-15,74900,500.00,0.00,Cloud Hosting,90,LE_04\n"
        "ERP-2026-01,2,LE02,USD,2026-03-15,10000,0.00,500.00,NULL,0,\n",
        encoding="utf-8",
    )

    full_ai_response = {
        "reasoning_summary": "Mapped complete custom ERP schema to Workday v45.1 headers, lines, and worktags.",
        "core_mappings": {
            "journal_key": "BatchRef",
            "line_key": "SeqNum",
            "line_order": "SeqNum",
            "company": "EntityOrg",
            "currency": "CurrISO",
            "accounting_date": "TxnDt",
            "ledger_account": "GL_Code",
            "debit": "Dr_Val",
            "credit": "Cr_Val",
            "memo": "Narr",
            "cost_center": "DeptNum",
            "intercompany_affiliate": "PartnerCo",
        },
        "auto_discovered_mappings": [],
        "special_rules": {
            "strip_intercompany_underscores": True,
            "pad_cost_center_3_digits": True,
            "zero_amounts_as_float": True,
        },
    }
    monkeypatch.setattr(agent, "_call_anthropic_api", lambda *a, **k: (json.dumps(full_ai_response), {}))

    out_xlsx = tmp_path / "claude_primary_out.xlsx"
    res = run_agent.process_journal(str(novel_csv), "v45", output_file=str(out_xlsx), use_claude=True)

    assert res["success"] is True
    assert res["mapping_engine"] == "claude_ai"
    assert res["claude_core_fields_mapped"] >= 12
    assert isinstance(res.get("timings"), dict)
    assert set(("claude_mapping_sec", "validation_sec", "transform_exec_sec", "total_sec")).issubset(res["timings"].keys())
    assert res["timings"]["total_sec"] >= 0.0
    assert res["is_balanced"] is True
    assert res["total_debit"] == 500.0
    assert res["total_credit"] == 500.0
    assert res["spend_categories_mapped"] == 1

    wb = openpyxl.load_workbook(str(out_xlsx), data_only=True)
    ws_hdr = wb[run_agent.SHEET_HEADER]
    ws_lines = wb[run_agent.SHEET_LINES]
    assert ws_hdr.cell(row=6, column=6).value == "ERP-2026-01"
    assert ws_hdr.cell(row=6, column=12).value == "LE02"
    assert ws_lines.cell(row=6, column=6).value == 74900
    assert ws_lines.cell(row=6, column=10).value == 500.0
    assert ws_lines.cell(row=6, column=20).value == "Cloud Hosting"
    assert ws_lines.cell(row=7, column=20).value is None  # NULL memo strictly blank
    assert ws_lines.cell(row=6, column=27).value == "090"  # 3-digit padded cost center
    assert ws_lines.cell(row=6, column=29).value == "LE04"  # underscore stripped affiliate
    wb.close()


def test_claude_only_mapping_no_local_aliases_and_fails_closed_on_error_or_swap(isolated_appdata, tmp_path, monkeypatch):
    """Proves run_agent has zero hardcoded mapping aliases/rules and fails closed when Claude fails or swaps debit/credit."""
    # Architecture invariant: run_agent must NOT hold hardcoded mapping alias tables or local heuristic mappers
    assert not hasattr(run_agent, "_CORE_SOURCE_ALIASES")
    assert not hasattr(run_agent, "_WORKDAY_FIELD_ALIASES")
    assert not hasattr(run_agent, "discover_sheet_mappings")

    fake_kr = InMemoryKeyring()
    monkeypatch.setattr(claude_agent, "keyring", fake_kr)
    monkeypatch.setattr(claude_agent, "_get_legacy_config_candidates", lambda: [])

    agent = claude_agent.ClaudeAgent()
    agent.set_config(api_key="sk-ant-failclosed-test-1234", ai_consent_acknowledged=True, ai_enabled=True)
    monkeypatch.setattr(claude_agent, "_agent_instance", agent)

    # Anti-swap validation rejects inverted DebitAmount/CreditAmount in core_mappings
    with pytest.raises(security_utils.UserValidationError):
        claude_agent.validate_ai_mapping_response(
            {
                "reasoning_summary": "bad swap",
                "core_mappings": {"debit": "CreditAmount", "credit": "DebitAmount"},
                "auto_discovered_mappings": [],
            },
            ["DebitAmount", "CreditAmount"],
        )

    # When Claude API throws a network error, Python validation fails closed (no silent local alias fallback)
    def boom_api(*a, **k):
        raise RuntimeError("Network unreachable")

    monkeypatch.setattr(agent, "_call_anthropic_api", boom_api)

    std_csv = tmp_path / "std_failclosed.csv"
    std_csv.write_bytes(_make_valid_csv_bytes(balanced=True))
    out_xlsx = tmp_path / "should_not_write.xlsx"
    res = run_agent.process_journal(str(std_csv), "v45", output_file=str(out_xlsx), use_claude=True)

    assert res["success"] is False
    assert not out_xlsx.exists()


def test_claude_validator_skips_duplicate_core_columns_in_auto_discovered():
    """Ensures repeating a core column (like AccountingJournalID) in auto_discovered_mappings does not discard Claude's valid plan."""
    tpl_schema = {
        "is_two_sheet": True,
        "header_sheet": [
            {"col_idx": 6, "col": "F", "header": "Accounting Journal ID", "format": "Text"},
            {"col_idx": 15, "col": "O", "header": "Book Code", "format": "Text"},
        ],
        "lines_sheet": [
            {"col_idx": 10, "col": "J", "header": "Debit Amount", "format": "Number"},
            {"col_idx": 11, "col": "K", "header": "Credit Amount", "format": "Number"},
        ],
    }
    validated = claude_agent.validate_ai_mapping_response(
        {
            "reasoning_summary": "Mapped standard accounting schema.",
            "core_mappings": {
                "journal_key": "AccountingJournalID",
                "debit": "DebitAmount",
                "credit": "CreditAmount",
            },
            "auto_discovered_mappings": [
                {
                    "source_col": "AccountingJournalID",
                    "target_sheet": "Import Accounting Journal",
                    "target_header": "Accounting Journal ID",
                    "target_col_idx": 6,
                    "confidence": 0.99,
                    "reasoning": "duplicate core column",
                },
                {
                    "source_col": "BookCode",
                    "target_sheet": "Import Accounting Journal",
                    "target_header": "Book Code",
                    "target_col_idx": 15,
                    "confidence": 0.96,
                    "reasoning": "extra header column",
                },
            ],
            "special_rules": {"strip_intercompany_underscores": True},
        },
        ["AccountingJournalID", "DebitAmount", "CreditAmount", "BookCode"],
        tpl_schema,
    )
    assert validated["core_mappings"]["journal_key"] == "AccountingJournalID"
    assert len(validated["auto_discovered_mappings"]) == 1
    assert validated["auto_discovered_mappings"][0]["source_col"] == "BookCode"

    # Companion core column (JournalKey in core_mappings, AccountingJournalID in auto_discovered) also skips cleanly
    validated2 = claude_agent.validate_ai_mapping_response(
        {
            "reasoning_summary": "Mapped standard Workday schema with JournalKey and AccountingJournalID.",
            "core_mappings": {
                "journal_key": "JournalKey",
                "debit": "DebitAmount",
                "credit": "CreditAmount",
            },
            "auto_discovered_mappings": [
                {
                    "source_col": "AccountingJournalID",
                    "target_sheet": "Import Accounting Journal",
                    "target_header": "Accounting Journal ID",
                    "target_col_idx": 6,
                    "confidence": 0.99,
                    "reasoning": "companion journal ID column",
                },
            ],
            "special_rules": {},
        },
        ["JournalKey", "AccountingJournalID", "DebitAmount", "CreditAmount"],
        tpl_schema,
    )
    assert validated2["core_mappings"]["journal_key"] == "JournalKey"
    assert validated2["auto_discovered_mappings"] == []
