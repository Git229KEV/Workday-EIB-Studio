# Security & Hardening Guide — Workday Accounting Journal EIB Ingest Studio

This document summarizes the security controls, credential migration steps, and operational guidelines implemented in **v2.0.0**.

## 1. Credential & Token Protection (F-01, F-02, F-03)

- **Anthropic API Key**: Stored exclusively in **Windows Credential Manager** via Python `keyring` (`service="WorkdayEIBStudio"`, `username="anthropic_api_key"`). Never persisted in `claude_config.json`, logs, or UI status responses.
- **Microsoft Fabric Secrets**: SQL passwords and Service Principal client secrets are stored exclusively in **Windows Credential Manager** under auth-mode-specific accounts (`fabric_secret_<auth_mode>`). Non-secret settings (workspace, database, server, auth mode, username) are stored in `%LOCALAPPDATA%\WorkdayEIBStudio\config\fabric_config.json` with user-only ACLs.
- **MSAL Token Cache**: Uses `msal-extensions` (`FilePersistenceWithDataProtection` + `PersistedTokenCache`) backed by **Windows DPAPI** in `%LOCALAPPDATA%\WorkdayEIBStudio\cache\fabric_msal_cache.dpapi` with user-only ACLs.
- **Fail-Closed Policy**: If Windows Credential Manager or DPAPI persistence is unavailable, the application fails closed with a clear setup error and never falls back to plaintext files.

## 2. Migration for Existing Users

If you previously ran an earlier version (`v1.x`) with plaintext local files (`claude_config.json`, `fabric_config.json`, `fabric_token_cache.bin`):

1. Launch the updated `WorkdayEIBStudio.exe` (`v2.0.0+`).
2. On first launch:
   - Any legacy `api_key` in `claude_config.json` is migrated once into Windows Credential Manager and stripped from the JSON file.
   - Any legacy `secret` in `fabric_config.json` is migrated once into Windows Credential Manager and stripped from the JSON file.
   - Any legacy plaintext `fabric_token_cache.bin` is automatically deleted; your next Microsoft Fabric login creates a DPAPI-protected token cache.
3. **Recommended manual cleanup**: Delete any old copies of `claude_config.json`, `fabric_config.json`, and `fabric_token_cache.bin` from previous folders, backups, or `dist/` directories, and rotate credentials if they were previously exposed.

## 3. Operational Instructions

- **Configure Anthropic API Key**: Click the engine badge in the top-right header -> open **Ingestion engine settings** -> enter your API key -> click **Save & Apply** (stored in Windows Credential Manager).
- **Remove Anthropic API Key**: Open **Ingestion engine settings** -> click **Remove key**.
- **Sign In to Microsoft Fabric**: Switch Step 1 to **Query Microsoft Fabric**, prefer **Entra ID Interactive SSO** (least-privilege read-only access to required `[gold]` views/tables), save your SQL endpoint, and click **Test Connection**.
- **Clear Fabric Credentials & Token Cache**: Expand **Connection** in the Fabric tab and click **Sign Out / Clear**.
- **External AI Privacy & Opt-In (F-07)**:
  - The **Local Rule Engine** (100% offline deterministic mapping) is always the default, even when an Anthropic API key is present.
  - Enabling **Claude AI Agent** requires explicit opt-in and acknowledgement of the data transmission notice (`https://api.anthropic.com/v1/messages`).
  - Only **schema-only metadata** (column names, inferred types, null counts, synthetic placeholders) is transmitted. Raw accounting rows, amounts, memos, and identifiers are never sent.
  - **Organization Kill-Switch**: Set environment variable `WORKDAY_EIB_DISABLE_EXTERNAL_AI=1` or place `{"disable_external_ai": true}` in `%LOCALAPPDATA%\WorkdayEIBStudio\config\policy.json` to disable external AI completely.

## 4. Upload, Bridge & Integrity Controls (F-04, F-05, F-06, F-08, F-10, F-11)

- **Uploads & Parsing**: Strictly `.xlsx` and `.csv` only (max 20 MiB, strict Base64 validation, ZIP bomb / macro / external-link / embedded-object rejection, openpyxl read-only validation, row/column/cell/time limits).
- **Private Staging & Cleanup**: Staged files use random UUID names with exclusive file creation inside `%LOCALAPPDATA%\WorkdayEIBStudio\staging` (user-only ACLs) and are cleaned up on clear, failure, exit, and stale startup recovery. User-selected original files are never deleted.
- **Server-Side Selection Registry**: Frontend JavaScript receives opaque IDs (`src_*`, `dir_*`, `out_*`) and cannot pass arbitrary paths to `inspect_source_file`, `analyze_schema`, `process_journal`, `process_bulk`, `open_in_explorer`, or `open_in_excel`.
- **Webview Isolation**: Local-only `pywebview` window with self-hosted assets (zero external CDN scripts), strict CSP (`script-src 'self'; connect-src 'none'`), deny-by-default navigation allowlist, and bridge origin verification.
- **Accounting Integrity & Formula Safety**: Critical accounting fields remain strictly deterministic; AI suggestions are validated against the actual Workday template headers and allowlists; unbalanced Debit/Credit runs fail integrity checks instead of claiming success; spreadsheet formula prefixes (`=`, `+`, `-`, `@`) in text cells are neutralized.
- **Error Handling & Logging**: UI receives generic errors with correlation IDs (`error_id`); redacted structured logs are written to `%LOCALAPPDATA%\WorkdayEIBStudio\logs\workday_eib_studio.log`.
