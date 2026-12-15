# Workday Accounting Journal EIB Ingest Studio — How It Works

This document describes the end-to-end architecture, **Claude AI primary / Local Rule Engine fallback** mapping pipeline, Microsoft Fabric integration, security controls, and Workday `v45.1` transformation rules for **Workday Accounting Journal EIB Ingest Studio (`v2.1.3`)**.

---

## 1. Executive Summary

**Workday Accounting Journal EIB Ingest Studio** (`WorkdayEIBStudio.exe`) is a zero-port, security-hardened Windows desktop application that transforms raw accounting journal files (`.xlsx` / `.csv`) or live **Microsoft Fabric** General Ledger query results into official **Workday v45.1 Two-Sheet Import Accounting Journal** EIB spreadsheets.

### Core Design Principles
1. **Self-Contained Executable**: All runtime assets—the official Workday `v45.1` template (`Import_Accounting_Journal_v45.1.template.xlsx`), master Spend Category lookup (`Spend Categories.xlsx`, 159 accounts), Claude domain skill (`SKILL.md`), and self-hosted UI—are bundled inside `WorkdayEIBStudio.exe`.
2. **Claude AI Primary + Local Rule Engine Fallback**:
   - When configured and explicitly opted-in, **Claude AI Agent** analyzes the complete source schema (headers, inferred types, null counts, and synthetic placeholders—never raw values) and maps all 30 core Workday `v45.1` Header, Line, and Worktag fields plus extra Workday columns.
   - Whenever Claude is unconfigured, offline, disabled by policy, not opted-in, errors, or leaves any field unmapped, the deterministic **Local Rule Engine** takes over automatically with zero interruption.
3. **Deterministic Financial Invariants**: Regardless of whether Claude AI or the Local Rule Engine produced the column plan, local Python code independently enforces Debit/Credit anti-swap checks, exact `$0.00` balance validation, `NULL` memo blanking, 3-digit Cost Center formatting, Spend Category lookup, underscore stripping for Intercompany Affiliates, and spreadsheet formula neutralization.

---

## 2. End-to-End Execution Pipeline

```text
+-----------------------------------------------------------------------------+
|  1. LAUNCH & INTRO SPLASH (desktop_app.py + frontend/index.html)            |
|     - Launches pywebview (Edge WebView2) with strict CSP & zero open ports  |
|     - Displays animated circular-ring intro splash while hydrating:         |
|       • Default output folder & opaque SelectionRegistry tokens             |
|       • Claude AI status (Windows Credential Manager)                       |
|       • Microsoft Fabric status (ODBC driver + DPAPI token cache)           |
+--------------------------------------+--------------------------------------+
                                       |
                                       v
+-----------------------------------------------------------------------------+
|  2. SOURCE INGESTION (Step 1: Local Upload OR Microsoft Fabric)             |
|     A) Local Upload: 1–12 .xlsx / .csv files (<= 20 MiB each)               |
|        • Validated for extension, magic bytes, zip-bomb ratios & XML safety |
|        • Registered in SelectionRegistry -> opaque file_id sent to UI       |
|     B) Microsoft Fabric Direct Query (fabric_connector.py)                  |
|        • Queries OneView-Prod > wh_oneview via parameterized T-SQL          |
|        • Auth: Entra ID Interactive SSO (DPAPI cache), Windows Integrated,  |
|          Service Principal, or SQL Auth (Windows Credential Manager)        |
|        • Exports result to secure temp staging CSV & assigns opaque file_id |
+--------------------------------------+--------------------------------------+
                                       |
                                       v
+-----------------------------------------------------------------------------+
|  3. SCHEMA MAPPING ENGINE (run_agent.py + claude_agent.py)                  |
|     - Reads source via lightweight _PandasLite (openpyxl + csv.DictReader)  |
|     - Primary: Claude AI Agent (if opted-in, key present, policy allowed)   |
|       • Sends ONLY schema metadata (column names, types, null counts)       |
|       • Maps all core Header/Line/Worktag fields + extra Row 5 columns      |
|       • Validated by validate_ai_mapping_response():                        |
|         - Rejects unknown columns & malformed JSON                          |
|         - Blocks Debit/Credit swap or duplicate assignment                  |
|         - Withholds mappings with confidence < 0.85 for human review        |
|     - Fallback: Local Rule Engine                                           |
|       • Automatically fills any field left unmapped by Claude, OR handles   |
|         the entire mapping when Claude is unavailable/disabled              |
+--------------------------------------+--------------------------------------+
                                       |
                                       v
+-----------------------------------------------------------------------------+
|  4. WORKDAY v45.1 TWO-SHEET WRITER & ACCOUNTING VALIDATION                  |
|     - Clones bundled Import_Accounting_Journal_v45.1.template.xlsx          |
|     - Preserves Rows 1–5 (Workday XML metadata & headers) 100% intact       |
|     - Writes Sheet 1 (Headers) & Sheet 2 (Lines) starting at Row 6          |
|     - Cross-references Spend Categories.xlsx (159 ledger account rules)     |
|     - Neutralizes spreadsheet formula prefixes (=, +, -, @) in text cells   |
|     - Verifies Total Debits == Total Credits ($0.00 variance):              |
|       • Unbalanced workbooks fail integrity check and are never committed   |
|     - Saves atomically to authorized destination folder                     |
+--------------------------------------+--------------------------------------+
                                       |
                                       v
+-----------------------------------------------------------------------------+
|  5. LIVE VALIDATION & STRUCTURED ACTIVITY CONSOLE                           |
|     - Updates Queue & Validation cards (Balance, LineMemo, Worktags)        |
|     - Streams timestamped, color-coded events + 2x2 run summary card to     |
|       the Activity Console (with one-click Copy log & Clear log)            |
|     - Enables Open in Excel & Reveal in Explorer via opaque output_id       |
+-----------------------------------------------------------------------------+
```

---

## 3. Claude AI Primary Mapping & Automatic Fallback

### How Claude AI Maps Your Schema
1. **Domain Skill Loading**: `ClaudeAgent` loads accounting rules from `skills/workday-eib-mapper/SKILL.md`.
2. **Privacy-Safe Payload Construction (`build_privacy_safe_ai_payload`)**:
   - Extracts only source column names, inferred data types (`integer`, `decimal`, `date`, `string`, `empty`), null counts, and synthetic placeholders (e.g., `<DECIMAL>`, `<DATE>`, `<TEXT>`).
   - **Never transmits** real monetary amounts, account numbers, journal memos, emails, or customer/vendor names to Anthropic.
3. **Full-Schema Mapping (`ALLOWED_AI_CORE_KEYS`)**:
   - Claude maps up to **30 core Workday `v45.1` fields** across Header, Line, and Worktag sections (mapped internally via `CLAUDE_TO_INTERNAL_CORE_KEY`) plus any extra matching Workday Row 5 columns in `auto_discovered_mappings`.
   - This allows completely custom ERP exports (e.g., `BatchRef`, `EntityOrg`, `GL_Code`, `Dr_Val`, `Cr_Val`, `DeptNum`, `PartnerCo`) to map cleanly into Workday `v45.1` without manual renaming.
4. **Independent Local Safety Validation (`validate_ai_mapping_response`)**:
   - Strict schema validation rejects unexpected keys or invalid column names.
   - Anti-swap guards reject any AI proposal that maps an explicit debit source column to `credit` or an explicit credit source column to `debit`, assigns the same source column to both debit and credit, or diverts debit/credit columns to non-amount fields.
   - Extra auto-discovered columns below `0.85` confidence are withheld as `review_required` rather than silently written.
5. **Seamless Local Fallback**:
   - Per-field fallback: If Claude maps 10 of 12 fields and leaves 2 as `null`, the Local Rule Engine resolves those remaining fields via `_CORE_SOURCE_ALIASES`.
   - Full fallback: If Claude is not enabled, has no API key, is disabled by enterprise policy (`WORKDAY_EIB_DISABLE_EXTERNAL_AI=1`), or encounters an API/network/validation error, the Local Rule Engine executes the full mapping offline and logs the fallback reason in the Activity Console.

### Supported Claude Models
| Model ID | Description |
| :--- | :--- |
| `claude-sonnet-5-5` | Recommended balanced reasoning & speed |
| `claude-haiku-5-5` | High-speed lightweight schema mapping |
| `claude-opus-5-5` | Deep accounting & complex multi-ERP reasoning |
| `claude-fable-5-2` | Extended agentic reasoning |

---

## 4. Workday `v45.1` Two-Sheet Relational Layout

Both sheets preserve **Rows 1–5** completely untouched; populated rows begin at **Row 6**.

### 4.1 Sheet 1: `Import Accounting Journal` (Header Sheet)

| Excel Col | Col Index | Workday EIB Field | Mapping & Normalization Rule |
| :---: | :---: | :--- | :--- |
| `B` | 2 | **Header Key\*** | Sequential integer (`1..N`) per deduplicated journal header |
| `C` | 3 | **Add Only** | `AddOnlyJournal` (`'Y'` or `'N'`; defaults to `'Y'`) |
| `E` | 5 | **Accounting Journal** | **Strictly Blank (`None`)** across all data rows |
| `F` | 6 | **Accounting Journal ID** | Mapped from `AccountingJournalID` / `JournalKey` |
| `L` | 12 | **Company\*** | Mapped from `CompanyReferenceID` (default `'LE01'`) |
| `M` | 13 | **Currency\*** | Mapped from `Currency` (default `'USD'`) |
| `N` | 14 | **Ledger Type\*** | Standardized to `'Actuals'` |
| `P` | 16 | **Accounting Date\*** | Formatted as `YYYY-MM-DD` |
| `Q` | 17 | **Journal Source\*** | Mapped from `JournalSource` (default `'Manual_Journal'`) |
| `U` | 21 | **Record Quantity** | **Strictly Blank (`None`)** across all data rows |
| `V` | 22 | **Journal Entry Memo** | Header memo (formula-injection neutralized) |
| `W` | 23 | **External Reference ID** | Mapped from `JournalExternalReferenceID` |
| `AG` | 33 | **Auto Complete** | Always populated as `'Y'` |

### 4.2 Sheet 2: `Journal Entry Line Replacement` (Lines Sheet)

| Excel Col | Col Index | Workday EIB Field | Mapping & Normalization Rule |
| :---: | :---: | :--- | :--- |
| `B` | 2 | **Header Key** | Foreign key linked to Sheet 1 `Header Key*` |
| `C` | 3 | **Line Key** | Mapped from `ROW_ID` (`1..N`) |
| `D` | 4 | **Line Order** | Mapped from `LineOrder` (`1..N`) |
| `E` | 5 | **Line Company** | Mapped from `LineCompanyReferenceID` (default `'LE01'`) |
| `F` | 6 | **Ledger Account** | Pure numeric accounts stored as `int` (`74900`); alphanumeric subaccounts stored as text (`'18000_01_02'`) |
| `G` | 7 | **Account Set** | `LedgerAccountReferenceID_ParentID` (default `'ACCOUNT_SET'`) |
| `J` | 10 | **Debit Amount** | Float rounded to 2 decimals; explicit `0.0` preserved as `0.0` |
| `K` | 11 | **Credit Amount** | Float rounded to 2 decimals; explicit `0.0` preserved as `0.0` |
| `L` | 12 | **Currency** | Mapped from `LineCurrency` (default `'USD'`) |
| `T` | 20 | **Memo** | `LineMemo`: `'NULL'`, `'NONE'`, `'NAN'`, or empty -> **strictly blank (`None`)** with zero fallback to header memo |
| `U` | 21 | **External Reference ID** | Mapped from `JournalLineExternalReferenceID` |
| `V` | 22 | **Budget Date** | Formatted as `YYYY-MM-DD` |
| `W` | 23 | **Revenue Category** | Mapped from `Worktag_Revenue_Category_ID` |
| `Y` | 25 | **Spend Category** | Looked up from `Spend Categories.xlsx` (159 rules) by `Ledger Account`, with fallback to source Spend Category |
| `AA` | 27 | **Cost Center** | Zero-padded **3-digit text** (`'000'`, `'070'`, `'090'`, `'200'`) formatted as Excel `@` |
| `AC` | 29 | **Intercompany Affiliate** | Auto-detected from affiliate columns; all underscores removed without adding spaces (`'LE_04'` -> `'LE04'`) |
| `AE` | 31 | **Balancing Worktag Affiliate** | Mapped from `Worktag_Business_Unit_ID` via dynamic Row 5 header detection |
| *Dynamic* | *Auto* | **Extra Columns** | Additional Workday Row 5 columns discovered & mapped by Claude AI or local schema matching |

---

## 5. Microsoft Fabric Direct Query Workflow

1. **Connection Configuration** (`fabric_connector.py`):
   - Connects via `pyodbc` using Microsoft ODBC Driver 18/17 for SQL Server with `Encrypt=yes; TrustServerCertificate=no`.
   - Validates server hostnames against strict Fabric endpoint rules.
   - **Entra ID Interactive SSO** acquires OAuth tokens via `msal` and persists the token cache encrypted with **Windows DPAPI** (`msal-extensions`). When saved, the UI confirms:
     > *"Fabric settings saved. Microsoft authentication tokens are protected using Windows DPAPI."*
   - **Service Principal** and **SQL Auth** secrets are stored strictly in **Windows Credential Manager** (`keyring`), never in plaintext JSON.
2. **Parameterized Query Execution**:
   - Syncs companies from `[gold].[DimCompany]`.
   - Runs parameterized T-SQL queries (`@CompanyKey`, `@CompanyCode`, `@FromFyp`, `@ToFyp`) against `wh_oneview` with zero string interpolation.
   - Writes results to a private per-user temporary staging file and registers it with an opaque `file_id` so it flows through the exact same validation and EIB mapping pipeline as local files.

---

## 6. Activity Console & Live Validation

The right-hand workbench panel provides two synchronized views:

1. **Queue & Validation Tab**:
   - Lists 1–12 queued local or Fabric files with row counts, detected extra columns, and status chips (`Ready`, `Processing…`, `Passed`, `Error`).
   - Displays three live accounting validation rows:
     - **Debit / Credit balance** (`$0.00` variance verification)
     - **LineMemo null handling** (0 literal `NULL` strings)
     - **Worktags & 5-digit accounts** (Spend Category match count, Intercompany Affiliate count, 3-digit Cost Centers)
2. **Activity Console Tab**:
   - Displays a structured, readable stream of timestamped (`HH:MM:SS`) events with aligned, color-coded category badges (`SYSTEM`, `ENGINE`, `CLAUDE`, `FALLBACK`, `FABRIC`, `SOURCE`, `SCHEMA`, `INGEST`, `BALANCE`, `SAVED`, `SECURITY`, `ERROR`).
   - Groups ingestion runs cleanly with horizontal section dividers and appends a **2×2 Run Summary Card** showing the mapping engine used, lines mapped, balance verification, and output filename.
   - Includes a live event counter, error badge indicator on the tab header, **Copy log**, and **Clear log** controls.

---

## 7. Security Controls Summary

All 11 findings from the enterprise security audit (`F-01` through `F-11`) are enforced by default and verified by automated tests in `tests/test_security_hardening.py`:

- **Credential Protection (`F-01`, `F-02`)**: Anthropic API keys and Fabric secrets live in Windows Credential Manager; Entra ID tokens are encrypted via Windows DPAPI; legacy plaintext config files are automatically migrated and scrubbed.
- **IPC & Navigation Hardening (`F-03`, `F-04`, `F-05`, `F-06`)**: Zero open localhost ports, strict Content Security Policy (`script-src 'self'; connect-src 'none'`), zero inline scripts/handlers, opaque server-issued `file_id` / `dir_id` / `output_id` handles via `SelectionRegistry`, and strict URL navigation allowlisting.
- **AI Privacy & Output Safety (`F-07`, `F-11`)**: Explicit user opt-in + consent required for external AI, enterprise kill-switch (`WORKDAY_EIB_DISABLE_EXTERNAL_AI=1`), schema-only payload transmission, anti-swap debit/credit checks, and mandatory `$0.00` balance integrity gating.
- **Input & Log Hygiene (`F-08`, `F-09`, `F-10`)**: Strict `.xlsx`/`.csv` validation (20 MiB cap, magic bytes, zip-bomb ratio limits), formula-injection neutralization (`=`, `+`, `-`, `@`), generic UI errors with correlation IDs, and automatic redaction of keys/tokens/emails in `%LOCALAPPDATA%\WorkdayEIBStudio\logs\app.log`.

For full security specifications, see [`SECURITY.md`](./SECURITY.md).
