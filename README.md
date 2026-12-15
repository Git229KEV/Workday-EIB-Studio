<div align="center">

# Workday Accounting Journal EIB Ingest Studio

### Enterprise Desktop Application & AI-First Workday EIB Transformation Engine (`v45.1`)

[![Release](https://img.shields.io/badge/Release-v2.1.3-10b981?style=for-the-badge&logo=github)](https://github.com/Git229KEV/Workday-EIB-Studio/releases/tag/v2.1.3)
[![Platform](https://img.shields.io/badge/Platform-Windows%20Desktop%20(.EXE)-0ea5e9?style=for-the-badge&logo=windows)](https://github.com/Git229KEV/Workday-EIB-Studio/releases/download/v2.1.3/WorkdayEIBStudio.exe)
[![Workday EIB](https://img.shields.io/badge/Workday%20EIB-v45.1%20Two--Sheet-f59e0b?style=for-the-badge)](https://github.com/Git229KEV/Workday-EIB-Studio)
[![Engine](https://img.shields.io/badge/Engine-Claude%20AI%20Primary%20%2B%20Local%20Fallback-8b5cf6?style=for-the-badge)](https://github.com/Git229KEV/Workday-EIB-Studio)
[![Balance Verification](https://img.shields.io/badge/Debit%2FCredit%20Variance-%240.00%20(100%25%20Balanced)-10b981?style=for-the-badge)](https://github.com/Git229KEV/Workday-EIB-Studio)

<p align="center">
  <strong>Hardened Native Windows Desktop Studio for Transforming Raw Accounting Journals (<code>.xlsx</code> / <code>.csv</code>) &amp; Microsoft Fabric GL Queries into Official Workday v45.1 Enterprise Interface Builder (EIB) Spreadsheets</strong>
</p>

<p align="center">
  <a href="https://github.com/Git229KEV/Workday-EIB-Studio/releases/download/v2.1.3/WorkdayEIBStudio.exe"><strong>⬇ Download Standalone Executable (WorkdayEIBStudio.exe — v2.1.3)</strong></a>
  &nbsp;•&nbsp;
  <a href="./HOW_IT_WORKS.md"><strong>How It Works</strong></a>
  &nbsp;•&nbsp;
  <a href="./SECURITY.md"><strong>Security &amp; Hardening</strong></a>
  &nbsp;•&nbsp;
  <a href="#quick-start"><strong>Quick Start</strong></a>
  &nbsp;•&nbsp;
  <a href="#workday-eib-v451-mapping-specifications"><strong>Field Mapping Specs</strong></a>
</p>

</div>

---

## Overview

**Workday Accounting Journal EIB Ingest Studio** is a standalone, security-hardened Windows desktop application (`WorkdayEIBStudio.exe`) that ingests raw ERP/accounting journal files (`.xlsx` / `.csv`) or live **Microsoft Fabric** Warehouse GL queries and writes official **Workday v45.1 Two-Sheet Import Accounting Journal** EIB workbooks—preserving all Workday XML metadata, schemas, and headers in Rows `1–5` with guaranteed `$0.00` debit/credit balance integrity.

> [!NOTE]
> **Self-Contained Executable**: The published [`WorkdayEIBStudio.exe`](https://github.com/Git229KEV/Workday-EIB-Studio/releases/latest) is pre-packed with the official Workday `v45.1` EIB template (`Import_Accounting_Journal_v45.1.template.xlsx`), the master Spend Category reference lookup (`Spend Categories.xlsx`, 159 accounts), the Claude Workday EIB skill (`SKILL.md`), and all self-hosted UI assets. No Python installation, local web server, or external template files are required to run the app.

---

## What's New in `v2.1.3`

- **Live Claude AI Validator Fix**: Fixed `validate_ai_mapping_response()` in `claude_agent.py` so duplicate/companion core columns (such as `AccountingJournalID` alongside `JournalKey`) repeated by Claude in `auto_discovered_mappings` are cleanly skipped instead of rejecting Claude's entire full-schema plan—and made re-validation idempotent with `"provenance"`. Explicit Debit/Credit anti-swap and template-header guards remain strictly enforced.

- **100% Dedicated `v45.1` Import Accounting Journal Codebase**: Removed all legacy single-sheet Submit Accounting Journal (`v46.0`–`v48.0`) processing logic, schemas, and skill references across the engine, Claude AI agent, and documentation—leaving a clean, focused two-sheet `v45.1` architecture.
- **Claude AI Agent Primary + Local Rule Engine Fallback**: Claude AI Agent (`claude-sonnet-5-5`, `claude-haiku-5-5`, `claude-opus-5-5`, `claude-fable-5-2`) handles full-schema mapping across all 30 core Workday Header, Line, and Worktag fields plus auto-discovered extra columns—including novel ERP schemas—using **schema-only metadata** (no raw rows, amounts, or memos ever leave the machine). If Claude is unconfigured, offline, disabled by policy, not opted-in, or leaves any field unmapped, the deterministic **Local Rule Engine** seamlessly takes over.
- **Redesigned Activity Console**: Structured timestamped log entries with color-coded category badges (`CLAUDE`, `FALLBACK`, `FABRIC`, `SOURCE`, `SCHEMA`, `INGEST`, `BALANCE`, `SAVED`, `SECURITY`, `ERROR`), clean run section dividers, 2×2 ingestion summary cards, live event counter, and a one-click **Copy log** button.
- **Streamlined `v45.1` Two-Sheet Workflow**: Focused single-template experience (`Import Accounting Journal` + `Journal Entry Line Replacement`) with collapsible 3-step left workflow, responsive desktop layout, custom emerald stacked-layers icon, and animated circular-ring launch splash screen.
- **Microsoft Fabric Direct Query & Windows DPAPI SSO**: Query `OneView-Prod` > `wh_oneview` directly by Company, Fiscal Year, and Period range using **Entra ID Interactive SSO** (tokens encrypted via Windows DPAPI), Integrated Windows SSO, Service Principal, or SQL Auth (secrets stored in Windows Credential Manager).
- **Enterprise Security Hardening (`F-01` – `F-11`)**: Strict CSP (`script-src 'self'; connect-src 'none'`), zero external CDNs, OS Credential Manager & DPAPI storage, opaque IPC file/directory tokens, anti-swap Debit/Credit validation, formula injection neutralization, and redacted audit logging. See [`SECURITY.md`](./SECURITY.md) for full details.

---

## Quick Start

### Option 1: Run the Standalone Desktop App (Recommended)

1. Download [`WorkdayEIBStudio.exe`](https://github.com/Git229KEV/Workday-EIB-Studio/releases/download/v2.1.3/WorkdayEIBStudio.exe) (and optionally verify its checksum with [`WorkdayEIBStudio.exe.sha256`](https://github.com/Git229KEV/Workday-EIB-Studio/releases/download/v2.1.3/WorkdayEIBStudio.exe.sha256)) from the [**Releases**](https://github.com/Git229KEV/Workday-EIB-Studio/releases) page.
2. Double-click `WorkdayEIBStudio.exe` to launch the studio.
3. **(Optional) Enable Claude AI Primary Mapping**:
   - Click the engine button in the top-right titlebar.
   - Select **Claude AI Agent (Primary)**, enter your Anthropic API key (stored securely in Windows Credential Manager), choose a model, acknowledge the schema-only privacy notice, click **Test Ping**, and click **Save & Apply**.
   - Without Claude configured, the app runs 100% offline using the **Local Rule Engine (Fallback)**.
4. **Step 1 — Source Accounting Data**:
   - **Upload Local File**: Click **Browse File…** to queue 1 to 12 `.xlsx` or `.csv` files (up to 20 MiB each).
   - **Query Microsoft Fabric**: Switch to **Query Microsoft Fabric**, configure your `wh_oneview` endpoint & auth mode, select Company / Fiscal Year / Period range, and click **Fetch from Fabric**.
5. **Step 2 — Save Destination & Output Filename**:
   - Choose your output folder via **Browse Save Location…** and enter your desired filename (`.xlsx` is appended automatically; in bulk mode, enter an optional prefix or leave blank for auto-naming).
6. **Step 3 — Target Workday EIB Template**:
   - Pre-selected to **v45.1 Import Accounting Journal (Two-Sheet)**.
7. Click **Ingest & Generate EIB Spreadsheet**:
   - Monitor live validation checks (**Debit / Credit balance**, **LineMemo null handling**, **Worktags & 5-digit accounts**) or switch to the **Console** tab to inspect timestamped telemetry and the run summary card.
   - Click **Open in Excel** or **Explorer** directly from the status banner once complete.

---

## System Architecture

```mermaid
flowchart TD
    subgraph UI["Desktop Workbench (pywebview · Strict CSP · Zero Local Ports)"]
        S0["Animated Splash Intro -> 3-Step Workflow + Queue/Validation + Activity Console"]
        S1["Step 1: Local Upload (.xlsx/.csv, max 12) OR Microsoft Fabric Direct Query"]
        S2["Step 2: Authorized Save Folder & Output Filename"]
        S3["Step 3: Workday v45.1 Two-Sheet Template"]
    end

    subgraph IPC["Hardened DesktopApi Bridge (desktop_app.py)"]
        REG["SelectionRegistry (Opaque file_id / dir_id / output_id)"]
        VAL["File Validation (Extension, Magic Bytes, Zip-Bomb & 20 MiB Cap)"]
        FAB["FabricConnector (pyodbc + MSAL DPAPI Token Cache + Credential Manager)"]
    end

    subgraph MAP["AI-First Mapping & Deterministic Accounting Engine"]
        AI["Claude AI Agent (Primary · Schema-Only Metadata · Anti-Swap Guards)"]
        LOC["Local Rule Engine (Automatic Offline Fallback · Alias & Header Matcher)"]
        SC["Spend Category Lookup (Spend Categories.xlsx — 159 Ledger Rules)"]
        WR["v45.1 Two-Sheet Writer (Rows 1–5 Preserved · Data Rows 6+)"]
        CHK["Accounting Invariants ($0.00 Variance · Formula Neutralization · Blank NULLs)"]
    end

    S1 --> REG --> VAL --> AI
    S1 --> FAB --> REG
    S2 --> REG
    S3 --> WR
    AI -->|"Validated Full-Schema Map"| WR
    AI -.->|"Unconfigured / Offline / Unmapped Field"| LOC
    LOC --> WR
    SC --> WR
    WR --> CHK
```

---

## Desktop Workbench Overview

| Area | Controls & Capabilities |
| :--- | :--- |
| **Titlebar & Engine Settings** | Displays active engine badge (`Claude Sonnet 5.5 (Primary)` or `Local Engine (Fallback)`). Opens the Engine Settings modal to manage Anthropic API keys in Windows Credential Manager, pick Claude models, acknowledge schema-only privacy, and test connectivity. |
| **Step 1 — Source Data** | Toggle between **Upload local file** (1–12 `.xlsx`/`.csv` files with instant row/journal & schema inspection) and **Query Microsoft Fabric** (`OneView-Prod` > `wh_oneview` with Company sync, Fiscal Year, and Period range selectors). |
| **Step 2 — Destination** | Pick an authorized local save folder and specify a custom `.xlsx` output filename (or optional bulk prefix). |
| **Step 3 — EIB Template** | Dedicated **v45.1 Import Accounting Journal** two-sheet template card (`Import Accounting Journal` + `Journal Entry Line Replacement`). |
| **Right Panel — Queue & Validation** | Live file queue with per-file row counts, discovered extra columns, status chips, and 3 real-time accounting validation rows (**Debit / Credit balance**, **LineMemo null handling**, **Worktags & 5-digit accounts**). |
| **Right Panel — Activity Console** | Clean, structured event stream with `HH:MM:SS` timestamps, color-coded category pills, labeled run dividers, 2×2 completion summary cards, event counter, and **Copy log** / **Clear log** controls. |

---

## Workday EIB `v45.1` Mapping Specifications

> [!IMPORTANT]
> In both sheets of `Import_Accounting_Journal_v45.1.template.xlsx`, **Rows 1 to 5** contain mandatory Workday EIB XML metadata and headers and are preserved **100% untouched**. Populated data strictly starts at **Row 6**.

### Sheet 1: `Import Accounting Journal` (Headers)

| Col | Index | Workday EIB Field | Rule / Transformation |
| :---: | :---: | :--- | :--- |
| **`B`** | `2` | **Header Key\*** | Sequential integer (`1..N`) per unique journal header. |
| **`C`** | `3` | **Add Only** | `AddOnlyJournal` (`'Y'` or `'N'`; default `'Y'`). |
| **`E`** | `5` | **Accounting Journal** | **Strictly blank (`None`)** across all data rows. |
| **`F`** | `6` | **Accounting Journal ID** | Mapped from `AccountingJournalID` / `JournalKey`. |
| **`L`** | `12` | **Company\*** | Mapped from `CompanyReferenceID` (default `'LE01'`). |
| **`M`** | `13` | **Currency\*** | Mapped from `Currency` (default `'USD'`). |
| **`N`** | `14` | **Ledger Type\*** | Standardized to `'Actuals'`. |
| **`P`** | `16` | **Accounting Date\*** | Formatted as `YYYY-MM-DD`. |
| **`Q`** | `17` | **Journal Source\*** | Mapped from `JournalSource` (default `'Manual_Journal'`). |
| **`U`** | `21` | **Record Quantity** | **Strictly blank (`None`)** across all data rows. |
| **`V`** | `22` | **Journal Entry Memo** | Header memo (formula-injection neutralized). |
| **`W`** | `23` | **External Reference ID** | Mapped from `JournalExternalReferenceID`. |
| **`AG`** | `33` | **Auto Complete** | Always populated as `'Y'`. |

### Sheet 2: `Journal Entry Line Replacement` (Lines)

| Col | Index | Workday EIB Field | Rule / Transformation |
| :---: | :---: | :--- | :--- |
| **`B`** | `2` | **Header Key** | Foreign key linked to Sheet 1 `Header Key*`. |
| **`C`** | `3` | **Line Key** | Mapped from `ROW_ID` (`1..N`). |
| **`D`** | `4` | **Line Order** | Mapped from `LineOrder` (`1..N`). |
| **`E`** | `5` | **Line Company** | Mapped from `LineCompanyReferenceID` (default `'LE01'`). |
| **`F`** | `6` | **Ledger Account** | Numeric accounts stored as integers (`74900`); alphanumeric subaccounts preserved as text (`'18000_01_02'`). |
| **`G`** | `7` | **Account Set** | Default `'ACCOUNT_SET'`. |
| **`J`** | `10` | **Debit Amount** | Float rounded to 2 decimals; explicit `0.0` preserved. |
| **`K`** | `11` | **Credit Amount** | Float rounded to 2 decimals; explicit `0.0` preserved. |
| **`L`** | `12` | **Currency** | Mapped from `LineCurrency` (default `'USD'`). |
| **`T`** | `20` | **Memo** | `LineMemo` sanitized: `'NULL'` / `'NONE'` / `'NAN'` / empty -> **strictly blank (`None`)**, zero fallback to header memo. |
| **`U`** | `21` | **External Reference ID** | Mapped from `JournalLineExternalReferenceID`. |
| **`V`** | `22` | **Budget Date** | Formatted as `YYYY-MM-DD`. |
| **`W`** | `23` | **Revenue Category** | Mapped from `Worktag_Revenue_Category_ID`. |
| **`Y`** | `25` | **Spend Category** | Auto-mapped from `Spend Categories.xlsx` (159 rules) by Ledger Account, with fallback to source Spend Category. |
| **`AA`** | `27` | **Cost Center** | Zero-padded **3-digit text** (`'000'`, `'070'`, `'090'`, `'200'`) with Excel `@` format. |
| **`AC`** | `29` | **Intercompany Affiliate** | Underscores stripped completely with no spaces (`'LE_04'` -> `'LE04'`). |
| **`AE`** | `31` | **Balancing Worktag Affiliate** | Mapped from `Worktag_Business_Unit_ID`. |
| **Dynamic** | *Auto* | **Extra Columns** | Additional Workday Row 5 columns mapped automatically by Claude AI (or local schema discovery). |

---

## Repository Structure

This repository contains **only the core application source, UI, AI skill, security tests, CI workflows, and documentation**. Reference spreadsheets (`Spend Categories.xlsx`) and the official Workday `v45.1` template (`Import_Accounting_Journal_v45.1.template.xlsx`) are pre-bundled directly inside `WorkdayEIBStudio.exe` on the [Releases](https://github.com/Git229KEV/Workday-EIB-Studio/releases) page.

```text
Workday-EIB-Studio/
├── desktop_app.py                      # Native Windows desktop host & hardened pywebview IPC bridge
├── run_agent.py                        # Core EIB ingestion engine, Claude-primary/local-fallback orchestrator & CLI
├── claude_agent.py                     # Schema-only Claude AI full-schema mapper, safety validator & Keyring store
├── fabric_connector.py                 # Microsoft Fabric Warehouse connector (pyodbc + MSAL DPAPI + Keyring)
├── security_utils.py                   # Validation, SelectionRegistry, formula neutralization, redaction & logging
├── WorkdayEIBStudio.spec               # PyInstaller build specification for standalone WorkdayEIBStudio.exe
├── requirements.txt                    # Pinned runtime dependencies
├── requirements-dev.txt                # Pinned dev, test & audit dependencies
├── README.md                           # Project documentation & quick-start guide
├── HOW_IT_WORKS.md                     # Deep-dive architecture, mapping pipeline & security workflow
├── SECURITY.md                         # Security architecture, controls (F-01–F-11) & credential migration guide
├── assets/
│   └── workday_eib_studio.ico          # Multi-resolution Windows executable & taskbar icon
├── frontend/
│   ├── index.html                      # Strict-CSP Workbench UI + animated splash intro + Activity Console
│   ├── app.js                          # Zero-inline-handler frontend controller & structured console renderer
│   └── vendor/
│       ├── app_logo.png                # Self-hosted emerald stacked-layers logo
│       ├── lucide.min.js               # Self-hosted Lucide icon library
│       └── tailwind-local.css          # Self-hosted responsive utility, splash & console stylesheet
├── skills/
│   └── workday-eib-mapper/
│       └── SKILL.md                    # Workday EIB accounting domain skill loaded by Claude AI Agent
├── tests/
│   └── test_security_hardening.py      # 20 automated security, mapping & fallback tests (CI-ready)
└── .github/
    ├── dependabot.yml                  # Automated dependency update checks
    └── workflows/
        ├── ci-security.yml             # Automated pytest + pip-audit security CI
        └── codeql.yml                  # GitHub CodeQL static analysis
```

---

## Development, Testing & Building from Source

```powershell
# 1. Install pinned dev/test/build dependencies
python -m pip install -r requirements-dev.txt

# 2. Run the full security, Claude-primary & fallback regression suite
python -m pytest -v tests/

# 3. Audit runtime dependencies
python -m pip_audit -r requirements.txt

# 4. Run the desktop studio from source (requires local source/Spend Categories.xlsx & target/Import_Accounting_Journal_v45.1.template.xlsx)
python desktop_app.py

# 5. Build the standalone Windows executable (bundles UI, skill, Spend Categories.xlsx & v45.1 template)
python -m PyInstaller --clean --noconfirm WorkdayEIBStudio.spec
```

The standalone executable is generated at `dist\WorkdayEIBStudio.exe`. Verify downloaded releases against the published `WorkdayEIBStudio.exe.sha256` checksum:

```powershell
Get-FileHash WorkdayEIBStudio.exe -Algorithm SHA256
```
