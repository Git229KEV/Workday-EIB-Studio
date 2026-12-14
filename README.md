<div align="center">

# Workday Accounting Journal EIB Ingest Studio

### Enterprise Desktop Application & Automated Data Transformation Engine (`v45.1` – `v48.0`)

[![Release](https://img.shields.io/badge/Release-v2.0.2-10b981?style=for-the-badge&logo=github)](https://github.com/Git229KEV/Workday-EIB-Studio/releases/tag/v2.0.2)
[![Platform](https://img.shields.io/badge/Platform-Windows%20Desktop%20(.EXE)-0ea5e9?style=for-the-badge&logo=windows)](https://github.com/Git229KEV/Workday-EIB-Studio/releases/download/v2.0.2/WorkdayEIBStudio.exe)
[![Workday EIB](https://img.shields.io/badge/Workday%20EIB-v45.1%20%7C%20v46.0%20%7C%20v47.0%20%7C%20v48.0-f59e0b?style=for-the-badge)](https://github.com/Git229KEV/Workday-EIB-Studio)
[![Architecture](https://img.shields.io/badge/Engine-Dual%20Engine%20(Local%20%2B%20Claude%20AI)-8b5cf6?style=for-the-badge)](https://github.com/Git229KEV/Workday-EIB-Studio)
[![Balance Verification](https://img.shields.io/badge/Debit%2FCredit%20Variance-%240.00%20(100%25%20Balanced)-10b981?style=for-the-badge)](https://github.com/Git229KEV/Workday-EIB-Studio)

<p align="center">
  <strong>Hardened Native Desktop Workbench for Transforming Raw Accounting Journals (<code>.xlsx</code> / <code>.csv</code>) &amp; Microsoft Fabric GL Queries into Official Workday Enterprise Interface Builder (EIB) Spreadsheets</strong>
</p>

<p align="center">
  <a href="https://github.com/Git229KEV/Workday-EIB-Studio/releases/download/v2.0.2/WorkdayEIBStudio.exe"><strong>⬇ Download Standalone Windows Executable (WorkdayEIBStudio.exe — v2.0.2)</strong></a>
  &nbsp;•&nbsp;
  <a href="./SECURITY.md"><strong>Security &amp; Hardening Guide</strong></a>
  &nbsp;•&nbsp;
  <a href="#-step-by-step-guide-how-to-upload--process-a-file"><strong>How to Upload & Process</strong></a>
  &nbsp;•&nbsp;
  <a href="#-desktop-ui-components--workbench-breakdown"><strong>App Components</strong></a>
  &nbsp;•&nbsp;
  <a href="#-system-architecture--how-it-works"><strong>How It Works</strong></a>
  &nbsp;•&nbsp;
  <a href="#-workday-eib-column-mapping-specifications"><strong>Field Mapping Specs</strong></a>
</p>

---

![Workday Accounting Journal EIB Ingest Studio — Enterprise Desktop UI](./playwright_desktop_app_verification.png)

</div>

---

## Overview

**Workday Accounting Journal EIB Ingest Studio** is a purpose-built enterprise desktop studio (`WorkdayEIBStudio.exe`) and Python CLI automation engine (`run_agent.py`) that ingests raw ERP/accounting journal exports (`.xlsx` and `.csv`) and populates official **Workday Enterprise Interface Builder (EIB)** templates in-place without corrupting Workday XML metadata, macros, or validation headers in Rows `1–5`.

### Key Capabilities at a Glance
- **Native Zero-Port Desktop Architecture**: Powered by `pywebview` (WinForms/WebView2) with direct JavaScript-to-Python IPC (`window.pywebview.api`). Requires **no local HTTP servers, no open ports, and no network configuration**.
- **Dual Transformation Engine (Local Rule Engine + Claude AI Agent)**:
  - **Local Rule Engine (Deterministic)**: Ultra-fast offline ingestion engine powered by `_PandasLite` and `Spend Categories.xlsx` (159 rules).
  - **Claude AI Agent Engine (Autonomous)**: Anthropic Messages API agent guided by `skills/workday-eib-mapper/SKILL.md` supporting `claude-sonnet-5-5`, `claude-haiku-5-5`, `claude-opus-5-5`, and `claude-fable-5-2`. Provides semantic field mapping, accounting reasoning, multi-sheet aggregation, and automatic recovery.
- **Top-Right Engine Selector & Ingestion Settings Modal**:
  - Quick-switch header button (`#topEngineBtn`) with dynamic state (`cpu` vs `bot`), status dot, and one-click modal.
  - Configure engine type, select Claude model, securely manage API key (with reveal toggle and `.gitignore` safety), and run live connectivity ping tests.
- **Multi-Template Workday EIB Support (`v45.1` to `v48.0`) & Multi-Sheet Ingestion**:
  - **Two-Sheet Relational (`v45.1`)**: Populates `Import Accounting Journal` (Sheet 1 — Journal Headers) and `Journal Entry Line Replacement` (Sheet 2 — Journal Lines) linked via `Header Key`.
  - **Single-Sheet Unified (`v46.0`, `v47.0`, `v48.0`)**: Populates `Submit Accounting Journal` across 96 Workday metadata columns with dedicated 1:1 worktag columns.
  - **EIB Workbook Extraction**: Detects Workday Row 5 `Fields` and joins multi-sheet EIB workbooks automatically.
- **Automated Spend Category Lookup Engine**: Cross-references every line's `Ledger Account` against `Spend Categories.xlsx` (159 ledger account rules) and injects the matching Workday `Spend Category` (`SC048`, `SC049`, `SC088`, `SC098`, `SC109`, `SC110`, `SC078`, `SC192`, etc.).
- **100% Financial Balance & Data Hygiene Verification**: Automatically validates `Total Debits == Total Credits` (`$0.00` net variance), enforces strict blank handling on `NULL` memo cells, preserves explicit `0.0` amounts, completely strips underscores from Intercompany Affiliate (e.g. `LE_04` -> `LE04`), and formats 3-digit Cost Centers (`000`, `070`, `090`, `200`) as Excel text `@`.

---

## System Architecture & How It Works

### 1. End-to-End Ingestion & Transformation Pipeline

```mermaid
flowchart TD
    subgraph UI["Enterprise Desktop Studio (frontend/index.html)"]
        A["Panel 1: Source Accounting File<br/>Placeholder + Browse File... + Auto-Detect Schema"]
        B["Panel 2: Save Destination & Naming<br/>Folder Browser + Custom Output Filename (.xlsx)"]
        C["Panel 3: EIB Template Selector<br/>v45.1 (Two-Sheet) | v46.0 | v47.0 | v48.0"]
        D["Panel 4: Execution Trigger<br/>Single File Ingest or Batch (2025 + 2026)"]
    end

    subgraph IPC["Native Python IPC Bridge (desktop_app.py)"]
        E["DesktopApi Bridge<br/>window.pywebview.api"]
        F["Auto-Inspector & Path Resolver<br/>inspect_source_file / find_source_file / stage_uploaded_file"]
    end

    subgraph ENGINE["Core Transformation Engine (run_agent.py)"]
        G["_PandasLite Reader<br/>OpenPyXL + UTF-8 CSV DictReader"]
        H["Spend Category Lookup<br/>Spend Categories.xlsx (159 Accounts)"]
        I{"Template Inspector<br/>Two-Sheet vs Single-Sheet?"}
        J["Two-Sheet Mapper (v45.1)<br/>Sheet 1: Import Accounting Journal (Rows 6..N)<br/>Sheet 2: Journal Entry Line Replacement (Rows 6..M)"]
        K["Single-Sheet Mapper (v46 / v47 / v48)<br/>Sheet 1: Submit Accounting Journal (96 Cols, Rows 6..M)"]
        L["Data Hygiene & Financial Validator<br/>• Col E & Col U Strict Blank (Sheet 1)<br/>• LineMemo NULL -> Blank (Col T / Col AZ)<br/>• Cost Center 3-Digit '@' Format<br/>• Debit == Credit ($0.00 Variance)"]
    end

    subgraph OUTPUT["Generated Workday EIB Workbook"]
        M["Saved .xlsx on Local Disk<br/>Ready for Workday EIB Upload"]
        N["Post-Process Launchers<br/>Open in Excel / Reveal in Windows Explorer"]
    end

    A --> D
    B --> D
    C --> D
    D -->|"Native IPC Call"| E
    E --> F
    F --> G
    G --> I
    H --> J
    H --> K
    I -->|"v45.1 Two-Sheet"| J
    I -->|"v46 / v47 / v48 Single-Sheet"| K
    J --> L
    K --> L
    L --> M
    M --> N
```

---

### 2. Interactive Sequence Flow (User Action to Excel Generation)

```mermaid
sequenceDiagram
    autonumber
    actor User as Financial Analyst / User
    participant UI as Desktop Studio UI (HTML/JS)
    participant Bridge as DesktopApi (desktop_app.py)
    participant Engine as Ingest Engine (run_agent.py)
    participant Disk as Local File System / Excel

    User->>UI: 1. Click "Browse File..." next to source placeholder
    UI->>Bridge: pywebview.api.select_file()
    Bridge->>Disk: Open Native Windows OpenFileDialog (.xlsx, .csv)
    Bridge->>Engine: inspect_source_file(selected_path)
    Engine-->>Bridge: Auto-detect total line records & unique journal headers
    Bridge-->>UI: Return filepath, file size, total_rows & total_journals
    UI->>UI: Populate path input & display "Auto-Detected (N lines, M journals)"

    User->>UI: 2. Click "Browse Save Location..." & enter Custom Output Filename
    UI->>Bridge: pywebview.api.select_folder()
    Bridge->>Disk: Open Native Windows FolderBrowserDialog
    Disk-->>UI: Return target output directory

    User->>UI: 3. Select Target EIB Template Card (v45.1, v46.0, v47.0, or v48.0)
    UI->>UI: Update active template badge & status bar

    User->>UI: 4. Click "Ingest & Generate EIB Spreadsheet"
    UI->>Bridge: pywebview.api.process_journal(source, template, outDir, customName)
    Bridge->>Engine: process_journal(source_file, excel_template, output_file, output_dir)
    Engine->>Disk: Read raw source rows (_PandasLite) + Spend Category Map (108 rules)
    Engine->>Disk: Clone pristine Workday EIB template (preserving Rows 1–5)
    Engine->>Engine: Map Headers & Lines + enforce strict blank rules + compute Debits/Credits
    Engine->>Disk: Save populated EIB .xlsx workbook to destination folder
    Engine-->>UI: Return JSON summary (rows, debits, credits, variance, output path)
    UI->>UI: Log real-time telemetry to Console & show "100% BALANCED" status
    User->>UI: 5. Click "Open in Excel" or "Open in Explorer"
    UI->>Bridge: open_in_excel(target_path) / open_in_explorer(target_path)
    Bridge->>Disk: Launch Microsoft Excel / Windows File Explorer
```

---

### 3. Two-Sheet Relational Data Model (`v45.1`)

```mermaid
erDiagram
    RAW_SOURCE_FILE ||--|{ SHEET1_IMPORT_ACCOUNTING_JOURNAL : "Deduplicates by HeaderKey / JournalKey"
    RAW_SOURCE_FILE ||--|{ SHEET2_JOURNAL_ENTRY_LINE_REPLACEMENT : "1:1 Line Mapping (Rows 6+)"
    SHEET1_IMPORT_ACCOUNTING_JOURNAL ||--|{ SHEET2_JOURNAL_ENTRY_LINE_REPLACEMENT : "Linked via Header Key (Col B)"
    SPEND_CATEGORY_LOOKUP ||--o{ SHEET2_JOURNAL_ENTRY_LINE_REPLACEMENT : "Maps Ledger Account (Col F) -> Spend Category (Col Y)"

    SHEET1_IMPORT_ACCOUNTING_JOURNAL {
        int Col_B_Header_Key PK "Sequential 1..N"
        string Col_C_Add_Only "'Y' or 'N'"
        null Col_E_Accounting_Journal "Strictly Blank (None)"
        string Col_F_Accounting_Journal_ID "AccountingJournalID / JournalKey"
        string Col_L_Company "CompanyReferenceID (LE01)"
        string Col_M_Currency "Currency (USD)"
        string Col_N_Ledger_Type "Actuals"
        date Col_P_Accounting_Date "YYYY-MM-DD"
        string Col_Q_Journal_Source "Manual_Journal"
        null Col_U_Record_Quantity "Strictly Blank (None)"
        string Col_V_Journal_Entry_Memo "Header Memo"
        string Col_W_External_Reference_ID "JournalExternalReferenceID"
        string Col_AG_Auto_Complete "'Y'"
    }

    SHEET2_JOURNAL_ENTRY_LINE_REPLACEMENT {
        int Col_B_Header_Key FK "Matches Sheet 1 Header Key"
        int Col_C_Line_Key "Mapped from ROW_ID"
        int Col_D_Line_Order "Mapped from LineOrder"
        string Col_E_Line_Company "LE01"
        mixed Col_F_Ledger_Account "Int or Alphanumeric (18000_01_02)"
        string Col_G_Account_Set "ACCOUNT_SET"
        float Col_J_Debit_Amount "Numeric float (0.0 preserved)"
        float Col_K_Credit_Amount "Numeric float (0.0 preserved)"
        string Col_L_Currency "USD"
        string Col_T_Memo "LineMemo (NULL -> Strictly Blank)"
        string Col_U_External_Reference_ID "JournalLineExternalReferenceID"
        date Col_V_Budget_Date "YYYY-MM-DD"
        string Col_W_Revenue_Category "Worktag_Revenue_Category_ID"
        string Col_Y_Spend_Category "Looked up from Spend Category Map"
        string Col_AA_Cost_Center "3-Digit Text '@' (000, 070, 090, 200)"
        string Col_AC_Intercompany_Affiliate "Company_Reference_ID (Optional)"
        string Col_AE_Balancing_Affiliate "Worktag_Business_Unit_ID"
    }
```

---

## Desktop UI Components & Workbench Breakdown

The application window is organized into a **12-column split-grid workbench** with a native draggable titlebar at the top, **4 operational setup panels** on the left (7 columns), and **real-time execution telemetry & post-processing controls** on the right (5 columns).

```
+---------------------------------------------------------------------------------------------------+
| [Logo] Workday Accounting Journal EIB Ingest Studio          [Explorer] [Open Excel] | ● Active   |
+-------------------------------------------------------+-------------------------------------------+
|  [1] SOURCE ACCOUNTING FILE              .XLSX & .CSV |  ● ● ● Desktop Process Execution Console  |
|  +-----------------------------------+ [Browse File]  |  [System] Engine Initialized.             |
|  | Select or browse source account.. |                |  [Engine] Auto-detected file structure:   |
|  +-----------------------------------+                |  >>> STARTING WORKDAY EIB INGESTION...    |
|  Active Source: Auto-detects upon file upload         |  [Config] Source: ...                     |
|                                                       |  [Config] Template: v45.1                 |
|  [2] SAVE DESTINATION & CUSTOM OUTPUT FILENAME        |  [Ingest] Mapped records                  |
|  +-----------------------------------+ [Browse Save]  |  [SpendCategory] Looked up accounts       |
|  | C:\CSV to EIB\output              |                |  [Balance] Debits == Credits ($0.00)      |
|  +-----------------------------------+                |  >>> INGESTION FINISHED: SUCCESS          |
|  Output File Name (Enter Your Custom Name):           +-------------------------------------------+
|  +--------------------------------------------------+ |  ● INGESTION COMPLETED (100% BALANCED)    |
|  | My_Custom_Workday_Journal                  .xlsx | |  Generated: ... (balanced)                |
|  +--------------------------------------------------+ |  [   Open in Excel   ] [ Open in Explorer]|
|                                                       +-------------------------------------------+
|  [3] TARGET WORKDAY EIB TEMPLATE      [v45.1 Selected]|  DEBIT/CREDIT BALANCE | LINEMEMO HANDLING |
|  +------------+ +------------+ +--------+ +--------+  |  $0.00 Variance (100%)| Strict Blank (0)  |
|  | v45.1      | | v46.0      | | v47.0  | | v48.0  |  |                                           |
|  | Two-Sheet  | | Single-Sht | | 96 Col | | 1:1 WT |  |                                           |
|  +------------+ +------------+ +--------+ +--------+  |                                           |
|                                                       |                                           |
|  [ ▶ Ingest & Generate EIB ] [ Process Both (25+26) ] |                                           |
+-------------------------------------------------------+-------------------------------------------+
| ● Completed (Ready) | Target Architecture: v45.1 Two-Sheet | Naming: Custom (.xlsx) | Native IPC  |
+---------------------------------------------------------------------------------------------------+
```

### Detailed Component Reference

| Component / Panel | UI Elements & Controls | Underlying Function & Behavior |
| :--- | :--- | :--- |
| **Top Native Titlebar** | • Application Identity Badge<br>• **`Explorer`** Quick Button<br>• **`Open Excel`** Quick Button<br>• **Engine Selector Button (`#topEngineBtn`)**: Dynamic icon (`cpu`/`bot`), engine label (`Local Engine Active` vs `Claude AI Active`), and live pulse dot<br>• **Ingestion Engine Settings Modal (`#engineConfigModal`)**: Switch between Local Rule Engine and Claude AI Agent, select Claude model (`claude-sonnet-5-5`, `claude-haiku-5-5`, `claude-opus-5-5`, `claude-fable-5-2`), manage API key with eye-toggle, run live connectivity Ping test, and view latest AI reasoning telemetry | Provides global one-click access to open the output folder in Windows File Explorer (`openOutputFolder()`), open the generated workbook in Microsoft Excel (`openInExcel()`), or configure the active transformation engine and Claude AI settings. |
| **Panel `1`: Source Accounting File** | • Source File Input Box (`#sourcePathInput`) with placeholder `"Select or browse source accounting file(s) — single or bulk (max 12)..."`<br>• **`Browse File...`** & **`+ Add`** Multi-Select Buttons (`0 / 12 Queued` Badge)<br>• **Bulk Queue List** (`Clear All` & per-file remove) + **Auto-Schema Mapper Badge** | Opens the native Windows multi-file picker (`DesktopApi.select_file()`) for `.xlsx`, `.xls`, and `.csv` files (up to **12 files max** in bulk queue). Immediately inspects every uploaded file AND the active template (`DesktopApi.analyze_schema()`), detecting row/journal counts plus any new source/target columns automatically. |
| **Panel `2`: Save Destination & Custom Output Filename** | • Destination Directory Path (`#saveLocationInput`)<br>• **`Browse Save Location...`** Button (`#btnBrowseFolder`)<br>• **Custom Output File Name / Optional Bulk Prefix Input** (`#outputFileNameInput`) | Lets the user pick any local or network folder via Windows Folder Browser (`DesktopApi.select_folder()`). In single-file mode, uses the exact custom filename (`.xlsx` auto-appended); in bulk mode, supports an optional prefix or auto-generates unique `<source>_<version>.xlsx` files. |
| **Panel `3`: Target Workday EIB Template** | • 4 Interactive Template Cards:<br>&nbsp;&nbsp;1. **`v45.1`** (`Import_Accounting_Journal_v45.1.template.xlsx`)<br>&nbsp;&nbsp;2. **`v46.0`** (`Submit_Accounting_Journal_v46.0.xlsx`)<br>&nbsp;&nbsp;3. **`v47.0`** (`Submit_Accounting_Journal_v47.0.xlsx`)<br>&nbsp;&nbsp;4. **`v48.0`** (`Submit_Accounting_Journal_v48.0.xlsx`) | Dynamically switches the target Workday EIB architecture (`selectTemplate()`) and re-analyzes queued files against the selected template's Row 5 headers & Row 4 formats. |
| **Panel `4`: Actions & Execution** | • **`Ingest & Generate EIB Spreadsheet`** / **`Bulk Process N / 12 Files`** Primary Button (`#btnProcess`)<br>• **`Process Both (2025 + 2026)`** Batch Button | Validates queue (max 12 files), executes single-file (`process_journal`) or bulk (`process_bulk`) transformation with auto-schema discovery, and streams execution results to the console. |
| **Right Top: Desktop Process Execution Console** | • macOS/Windows Terminal Window (`#terminalLog`)<br>• Color-coded telemetry lines (`[Engine]`, `[Config]`, `[Ingest]`, `[SpendCategory]`, `[Balance]`, `[LineMemo]`, `[Saved]`)<br>• **`Clear`** Console Button | Displays real-time step-by-step execution logs: auto-detected source structure, selected EIB template, number of records mapped, Spend Category matches, total Debits/Credits, net variance check, and final saved file path. |
| **Right Middle: Execution Status & Post-Process Action Center** | • Live Status Badge (`#execBadge`) & Timestamp (`#execTimestamp`)<br>• Summary Message (`#execMessage`)<br>• **`Open in Excel`** & **`Open in Explorer`** Action Buttons | Highlights completion status (`INGESTION COMPLETED (100% BALANCED)`) and provides immediate post-ingestion buttons to inspect the generated `.xlsx` workbook in Excel or select it in Windows File Explorer (`explorer /select,`). |
| **Right Bottom: Integrity Summary Cards & Footer Bar** | • **Debit / Credit Balance Card**: `$0.00 Variance (100%)`<br>• **LineMemo Handling Card**: `Strict Blank (0 NULL)`<br>• **Footer Status Bar**: Engine state, active template architecture, and Native IPC indicator | Confirms at a glance that financial balancing rules and strict blank/null sanitization rules are active. |

---

## Step-by-Step Guide: How to Upload & Process a File

### Method A: Using the Enterprise Desktop Application (`WorkdayEIBStudio.exe`)

> [!TIP]
> **No Python installation is required** to run the standalone executable. Download [`WorkdayEIBStudio.exe`](https://github.com/Git229KEV/Workday-EIB-Studio/releases/download/v2.0.2/WorkdayEIBStudio.exe) from the [**Releases**](https://github.com/Git229KEV/Workday-EIB-Studio/releases) page and double-click it to launch. See [`SECURITY.md`](./SECURITY.md) for credential storage, migration, and AI privacy controls.

#### Step 1 — Browse & Upload Your Source Accounting File(s) (Panel 1 — Single or Bulk Max 12)
1. Next to the `"Select or browse source accounting file(s) — single or bulk (max 12)..."` input box in **Panel 1 (`Source Accounting File`)**, click **`Browse File...`**.
2. Select **1 file** for single-file processing, or **up to 12 files** at once (you can also click **`+ Add`** to append additional files from other folders, capped at **12 files maximum**).
3. **Automatic Schema Analyzer**: Immediately after upload, the engine (`DesktopApi.inspect_source_file()` + `analyze_schema()`) inspects both the source columns and target Row 5/Row 4 columns, automatically discovering & mapping `Intercompany Affiliate` variants as well as any new source/target columns (`Book Code`, `Document Link`, `Supplier`, `Customer`, `Exclude from Spend Report`, etc.).

#### Step 2 — Choose Save Destination & Enter Output Filename (Panel 2)
1. **Select Destination Folder**:
   - By default, files are saved to the local `output\` directory.
   - Click **`Browse Save Location...`** to pick any folder on your disk where the generated Workday EIB workbook should be saved.
2. **Enter Your Custom Output File Name**:
   - Click inside the **`Output File Name (Enter Your Custom Name)`** text box (`#outputFileNameInput`).
   - Type your desired filename (for example, `Import_Accounting_Journal_v45.0_LE01_2026_P2` or `Q1_Actuals_EIB_Upload`).
   - You do not need to type `.xlsx`—the application automatically appends `.xlsx` if omitted.

#### Step 3 — Select Target Workday EIB Template Version (Panel 3)
Click one of the four template cards depending on your Workday tenant's EIB configuration:
- **`v45.1` (Import Journal — Two-Sheet)**: Generates a two-sheet workbook (`Import Accounting Journal` + `Journal Entry Line Replacement`).
- **`v46.0` (Submit Journal — Single-Sheet)**: Standard single-sheet template with balancing worktags.
- **`v47.0` (Submit Journal — Single-Sheet)**: Preserves 96 metadata columns, `Row ID = 1`, and extended worktag dimensions.
- **`v48.0` (Submit Journal — Dedicated Worktags)**: Latest Workday `v48.0` single-sheet layout with 1:1 dedicated worktag columns (`Cost Center`, `Spend Category`, `Business Unit`, `Revenue Category`, etc.).

#### Step 4 — Run Ingestion & Verify Output (Panel 4 & Console)
1. Click the green **`Ingest & Generate EIB Spreadsheet`** button (or click **`Process Both (2025 + 2026)`** to batch-generate both standard datasets at once).
2. Watch the **Desktop Process Execution Console** on the right as the engine:
   - Loads all source records and matches Ledger Accounts against `Spend Category Mapped Ledger Account.xlsx`.
   - Populates the target EIB template starting at **Row 6** (keeping Workday header metadata in Rows `1–5` untouched).
   - Verifies that **Total Debits equal Total Credits** (`Net Variance: $0.00 (100% BALANCED)`).
3. Once the status badge turns green (**`INGESTION COMPLETED (100% BALANCED)`**):
   - Click **`Open in Excel`** to launch the generated `.xlsx` workbook directly in Microsoft Excel.
   - Click **`Open in Explorer`** to highlight the generated file in Windows File Explorer.

---

### Method B: Using the Python CLI / Developer Mode

If you are running from source with Python 3.10+:

```powershell
# 1. Install dependencies (for desktop GUI and Excel processing)
pip install openpyxl pywebview pythonnet

# 2. Launch the Enterprise Desktop Studio GUI from source
python desktop_app.py

# 3. Run Interactive Terminal CLI (prompts for Source File & Target Template)
python run_agent.py

# 4. Run Automated Batch Mode (processes both 2025 and 2026 datasets)
python run_agent.py --all

# 5. Process a Specific Source File & Target Template via CLI Flags
python run_agent.py --source "source/Accounting_Journal_Raw_LE01_202601.xlsx" --target "v45"
python run_agent.py --source "source/Accounting_Journal_Raw_LE01_202501.xlsx" --target "v48"
```

---

## Workday EIB Column Mapping Specifications

### 1. Two-Sheet Template (`v45.1` — `Import_Accounting_Journal_v45.1.template.xlsx`)

> [!IMPORTANT]
> In both sheets of `v45.1`, **Rows 1 to 5** contain mandatory Workday EIB XML schema definitions and column headers and are **preserved 100% intact**. Data injection strictly begins at **Row 6**.

#### Sheet 1: `Import Accounting Journal` (Journal Header Level)

| Excel Col | Col Index | Workday EIB Field Name | Source Column / Transformation Rule |
| :---: | :---: | :--- | :--- |
| **`B`** | `2` | **Header Key\*** | Sequential integer (`1..N`) uniquely identifying each journal header (`HeaderKey` or deduplicated `JournalKey` / `AccountingJournalID`). |
| **`C`** | `3` | **Add Only** | Mapped from `AddOnlyJournal` (`'Y'` or `'N'`; defaults to `'Y'`). |
| **`E`** | `5` | **Accounting Journal** | **Strictly enforced as Blank (`None`)** across all data rows (`Rows 6+`). |
| **`F`** | `6` | **Accounting Journal ID** | Mapped directly from `AccountingJournalID` (or `JournalKey`). |
| **`L`** | `12` | **Company\*** | Mapped from `CompanyReferenceID` (defaults to `'LE01'`). |
| **`M`** | `13` | **Currency\*** | Mapped from `Currency` (defaults to `'USD'`). |
| **`N`** | `14` | **Ledger Type\*** | Mapped from `LedgerType` (standardized to `'Actuals'`). |
| **`P`** | `16` | **Accounting Date\*** | Mapped from `AccountingDate` and formatted as `YYYY-MM-DD`. |
| **`Q`** | `17` | **Journal Source\*** | Mapped from `JournalSource` (defaults to `'Manual_Journal'`). |
| **`U`** | `21` | **Record Quantity** | **Strictly enforced as Blank (`None`)** across all data rows (`Rows 6+`). |
| **`V`** | `22` | **Journal Entry Memo** | Mapped from `JournalEntryMemo`. |
| **`W`** | `23` | **External Reference ID** | Mapped from `JournalExternalReferenceID`. |
| **`AG`** | `33` | **Auto Complete** | Always populated with `'Y'` for automated EIB completion. |

#### Sheet 2: `Journal Entry Line Replacement` (Journal Line Level)

| Excel Col | Col Index | Workday EIB Field Name | Source Column / Transformation Rule |
| :---: | :---: | :--- | :--- |
| **`B`** | `2` | **Header Key** | Foreign key linking the line to Sheet 1 `Header Key*`. Count strictly matches source file occurrences. |
| **`C`** | `3` | **Line Key** | Mapped directly from `ROW_ID` in the source file (`1..N`). |
| **`D`** | `4` | **Line Order** | Mapped directly from `LineOrder` in the source file (`1..N`). |
| **`E`** | `5` | **Line Company** | Mapped from `LineCompanyReferenceID` (defaults to `'LE01'`). |
| **`F`** | `6` | **Ledger Account** | Mapped from `LedgerAccountReferenceID`. Pure numeric accounts stored as integers (`74900`); alphanumeric subaccounts stored as text (`'18000_01_02'`). |
| **`G`** | `7` | **Account Set** | Mapped from `LedgerAccountReferenceID_ParentID` (defaults to `'ACCOUNT_SET'`). |
| **`J`** | `10` | **Debit Amount** | Mapped from `DebitAmount` as numeric float rounded to 2 decimals. **Explicit `0.0` values in source are preserved as `0.0`**. |
| **`K`** | `11` | **Credit Amount** | Mapped from `CreditAmount` as numeric float rounded to 2 decimals. **Explicit `0.0` values in source are preserved as `0.0`**. |
| **`L`** | `12` | **Currency** | Mapped from `LineCurrency` (defaults to `'USD'`). |
| **`T`** | `20` | **Memo** | Mapped from `LineMemo` via `clean_memo()`. **If empty or `'NULL'`/`'NONE'`/`'NAN'`, strictly left blank (`None`) with zero fallback to `JournalEntryMemo`**. |
| **`U`** | `21` | **External Reference ID** | Mapped from `JournalLineExternalReferenceID`. |
| **`V`** | `22` | **Budget Date** | Mapped from `BudgetDate` (`YYYY-MM-DD`). |
| **`W`** | `23` | **Revenue Category** | Mapped from `Worktag_Revenue_Category_ID`. |
| **`Y`** | `25` | **Spend Category** | **Looked up dynamically from `Spend Categories.xlsx`** (159 accounts) using `Ledger Account` (`Col F`), with fallback to `Worktag_Spend_Category_ID`. |
| **`AA`** | `27` | **Cost Center** | Mapped from `Worktag_Cost_Center_Reference_ID`, zero-padded to a **3-digit string** (`'000'`, `'070'`, `'090'`, `'200'`) with Excel text format `@`. |
| **`AC`** | `29` | **Intercompany Affiliate** | Mapped from `Worktag_Intercompany_Affiliate_ID`, `IntercompanyAffiliate`, `Affliate Company`, `Affiliate Company`, or `Affiliate` if present in source (otherwise blank; all underscores in values completely removed with no spaces added, e.g. `'LE_04'` -> `'LE04'`). |
| **`AE`** | `31` | **Balancing Worktag Affiliate** | Mapped from `Worktag_Business_Unit_ID` (or `OptionalBalancingWorktags_Business_Unit_ID`) via dynamic Row 5 header detection. |

---

### 2. Single-Sheet Templates (`v46.0`, `v47.0`, `v48.0` — `Submit Accounting Journal`)

For single-sheet Workday EIB templates, header and line fields are combined onto each row (`Rows 6+`) of `Submit Accounting Journal`:

| Excel Col | Col Index | Workday EIB Field Name | Source Column / Transformation Rule |
| :---: | :---: | :--- | :--- |
| **`B`** | `2` | **Spreadsheet Key\*** | `HeaderKey` or `JournalKey` (defaults to `1`). |
| **`C`** | `3` | **Add Only** | `AddOnlyJournal` (`'Y'`). |
| **`D` & `H`** | `4` & `8` | **Accounting Journal / ID** | `AccountingJournalID` / `JournalKey`. |
| **`E` & `I`** | `5` & `9` | **Auto Complete / Submit** | Populated as `'Y'`. |
| **`O`, `P`, `Q`** | `15, 16, 17` | **Company\* / Currency\* / Ledger Type\*** | `'LE01'` / `'USD'` / `'Actuals'`. |
| **`S` & `T`** | `19` & `20` | **Accounting Date\* / Journal Source\*** | `AccountingDate` (`YYYY-MM-DD`, text `@`) / `JournalSource` (`'Manual_Journal'`). |
| **`X`, `Y`, `Z`** | `24, 25, 26` | **Record Quantity / Header Memo / Ext Ref** | `'N'` / `JournalEntryMemo` / `JournalExternalReferenceID`. |
| **`AI` & `AJ`** | `35` & `36` | **Row ID\* / Line Order** | `Row ID = 1` / `LineOrder` (`ROW_ID`). |
| **`AK`, `AL`, `AM`** | `37, 38, 39` | **Line Company / Ledger Account\* / Account Set** | `'LE01'` / `LedgerAccountReferenceID` / `'ACCOUNT_SET'`. |
| **`AP`, `AQ`, `AR`** | `42, 43, 44` | **Debit Amount / Credit Amount / Currency** | `DebitAmount` (`#,##0.00`) / `CreditAmount` (`#,##0.00`) / `'USD'`. |
| **`AZ`** | `52` | **Memo** | `LineMemo` (`NULL` or empty strictly mapped as `None` blank cell). |
| **`BC`** | `55` | **Cost Center** | 3-digit string (`'000'`, `'070'`, `'090'`, `'200'`) with `@` text formatting. |
| **`BE`** | `57` | **Spend Category** | Looked up from `Spend Categories.xlsx` (159 accounts). |
| **`BG`, `BI`, `BK`, `BM`** | `59, 61, 63, 65` | **Business Unit / Custom Org / Worktag 1 / Revenue Cat** | Mapped from corresponding `Worktag_*` columns in source. |

---

## Benchmark Datasets & Verification Summary

| Metric / Verification Check | 2025 Dataset (`Accounting_Journal_Raw_LE01_202501.xlsx`) | 2026 Dataset (`Accounting_Journal_Raw_LE01_202601.xlsx`) |
| :--- | :--- | :--- |
| **Default Workday Output Name** | `Import_Accounting_Journal_v45.0_LE01_2025_P1.xlsx` | `Import_Accounting_Journal_v45.0_LE01_2026_P2.xlsx` |
| **Sheet 1 (`Import Accounting Journal`)** | **1 Header Row** (Row 6, `Header Key* = 1`) | **20 Header Rows** (Rows 6 to 25, `Header Key* 1..20`) |
| **Sheet 2 (`Journal Entry Line Replacement`)** | **8 Line Rows** (Rows 6 to 13, all `Header Key = 1`) | **222 Line Rows** (Rows 6 to 227, linked to `Header Key 1..20`) |
| **Spend Categories Auto-Mapped** | **2 / 8 lines** (`74800 -> SC048`, `77100 -> SC049`) | **56 / 222 lines** (`74900 -> SC098`, `75400 -> SC043`, etc.) |
| **Sheet 1 Col E & Col U Blank Check** | **100% Blank (`None`)** | **100% Blank (`None`)** |
| **Sheet 2 `LineMemo` NULL Check** | **0 Literal `'NULL'` Strings** (Strictly Blank) | **0 Literal `'NULL'` Strings** (Strictly Blank) |
| **Total Debits** | **`$96,086,590.02`** | **`$9,367,000.88`** |
| **Total Credits** | **`$96,086,590.02`** | **`$9,367,000.88`** |
| **Net Variance** | **`$0.00` (`100% BALANCED`)** | **`$0.00` (`100% BALANCED`)** |

---

## Repository Structure

```text
CSV-to-EIB-Agent/
├── desktop_app.py                            # Native Windows Desktop Studio (pywebview + DesktopApi IPC bridge)
├── run_agent.py                              # Core Workday EIB Ingestion Engine (_PandasLite + Two-Sheet & Single-Sheet mappers)
├── claude_agent.py                           # Claude AI Agent Mapping Engine (Anthropic Messages API + Skills)
├── test_claude_integration.py                # Comprehensive test suite for Claude AI integration
├── WorkdayEIBStudio.spec                     # PyInstaller specification for building standalone WorkdayEIBStudio.exe
├── test_app_playwright.py                    # End-to-End Playwright verification suite (UI + openpyxl cell assertions)
├── mapping_import_accounting_journal.json    # JSON schema reference for v45.1 Two-Sheet mapping
├── mapping_submit_accounting_journal.json    # JSON schema reference for v46.0–v48.0 Single-Sheet mapping
├── HOW_IT_WORKS.md                           # Architecture & transformation workflow documentation
├── agent.md                                  # Agent specification & field mapping rules
├── skills/
│   └── workday-eib-mapper/
│       └── SKILL.md                          # Workday EIB domain knowledge & accounting prompt skill
├── Workday_EIB_Project_Overview.pdf          # Executive project overview document
├── Workday_EIB_Studio_User_Guide.pdf         # Comprehensive visual user guide (PDF)
├── playwright_desktop_app_verification.png   # Verified screenshot of the Enterprise Desktop Studio
├── frontend/
│   ├── index.html                            # Enterprise Desktop Studio UI (Tailwind CSS + Lucide Icons + Native IPC client)
│   └── journal_data.js                       # Preloaded journal preview dataset
├── source/
│   ├── Accounting_Journal_Raw_LE01_202601.xlsx       # 2026 Raw Accounting Journal source (20 headers, 222 lines)
│   ├── Accounting_Journal_Raw_LE01_202501.xlsx       # 2025 Raw Accounting Journal source (1 header, 8 lines)
│   ├── Accounting_Journal_Raw_02_202601.xlsx         # Alternate 2026 raw source dataset
│   ├── Accounting_Journal_RawAgg_01_202501.xlsx      # Alternate 2025 aggregated source dataset
│   ├── FPEAST_HSTBAL_155_2023P05_20230711071408.csv  # Historical balance CSV source (189 lines)
│   ├── Spend Categories.xlsx                         # Master lookup table (159 Ledger Account -> Spend Category mappings)
│   ├── spend category 1.xlsx                         # Previous lookup table (155 Ledger Account -> Spend Category mappings)
│   ├── spend category.xlsx                           # Previous lookup table (154 Ledger Account mappings)
│   └── Spend Category Mapped Ledger Account.xlsx     # Legacy lookup table (108 Ledger Account mappings)
├── target/
│   ├── Import_Accounting_Journal_v45.1.template.xlsx # Official Workday v45.1 Two-Sheet base template
│   ├── Submit_Accounting_Journal_v46.0.xlsx          # Official Workday v46.0 Single-Sheet base template
│   ├── Submit_Accounting_Journal_v47.0.xlsx          # Official Workday v47.0 Single-Sheet base template
│   └── Submit_Accounting_Journal_v48.0.xlsx          # Official Workday v48.0 Single-Sheet Dedicated Worktags template
└── output/                                   # Date-stamped (output/YYYY-MM-DD/) & root generated EIB workbooks
```

---

## Building the Standalone Executable (`WorkdayEIBStudio.exe`)

To rebuild [`WorkdayEIBStudio.exe`](https://github.com/Git229KEV/Workday-EIB-Studio/releases/tag/v2.0.2) from source using PyInstaller:

```powershell
python -m pip install -r requirements-dev.txt
python -m PyInstaller --clean WorkdayEIBStudio.spec
```

The compiled standalone executable will be generated in `dist\WorkdayEIBStudio.exe` (bundling self-hosted `frontend/` assets, `source/`, `target/`, `skills/`, and mapping specifications). Verify the release binary against the published `WorkdayEIBStudio.exe.sha256` checksum.
