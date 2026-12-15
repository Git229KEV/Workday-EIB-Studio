---
name: workday-eib-mapper
description: Authoritative domain skill for Claude AI Agent to handle 100% of schema mapping from arbitrary CSV/Excel/Fabric accounting files to the official Workday v45.1 Import Accounting Journal two-sheet EIB template. Python handles only validation, transformation, and execution.
---

# Workday Accounting Journal EIB Mapping Skill (Claude AI Agent)

This skill is the **sole authoritative source of mapping rules and column aliases** for **Workday Accounting Journal EIB Ingest Studio**. Claude AI Agent performs **100% of the source-to-Workday column mapping**; local Python code contains zero hardcoded column aliases and is responsible exclusively for **mapping validation, data transformation, `$0.00` balance verification, and workbook execution**.

---

## 1. Workday EIB Template Architecture (`v45.1` Two-Sheet)

- **Sheet 1 (`Import Accounting Journal`)**: Contains journal header records (Rows 1–5 metadata preserved untouched; Row 6+ data).
  - `Header Key*` (`Col B` / Col 2): Unique integer identifier (`1..N`) for each distinct journal header.
  - `Add Only` (`Col C` / Col 3): Defaults to `'Y'`.
  - `Accounting Journal` (`Col E` / Col 5): **Strictly Blank (`None`)** across all data rows. Do NOT map `AccountingJournalReferenceID` here.
  - `Accounting Journal ID` (`Col F` / Col 6): Journal identification string (e.g. `01-2026-P2-01`).
  - `Journal Number` (`Col K` / Col 11): Optional header-level journal number.
  - `Company*` (`Col L` / Col 12): Primary Company Reference ID (e.g. `LE01`).
  - `Currency*` (`Col M` / Col 13): Currency code (e.g. `USD`).
  - `Ledger Type*` (`Col N` / Col 14): Standardized to `Actuals`.
  - `Book Code` (`Col O` / Col 15): Optional header-level book code.
  - `Accounting Date*` (`Col P` / Col 16): Formatted as `YYYY-MM-DD`.
  - `Journal Source*` (`Col Q` / Col 17): Standardized to `Manual_Journal` (or source value).
  - `Balancing Worktag` (`Col R` / Col 18): Optional header-level balancing worktag (e.g. `OptionalBalancingWorktags_Business_Unit_ID`).
  - `Record Quantity` (`Col U` / Col 21): **Strictly Blank (`None`)** across all data rows. Do NOT map `Record_Quantity`.
  - `Journal Entry Memo` (`Col V` / Col 22): Header-level narrative.
  - `External Reference ID` (`Col W` / Col 23): Journal external reference.
  - `Auto Complete` (`Col AG` / Col 33): Set to `'Y'` automatically by execution engine.

- **Sheet 2 (`Journal Entry Line Replacement`)**: Contains journal line records (Rows 1–5 metadata preserved untouched; Row 6+ data).
  - `Header Key` (`Col B` / Col 2): Foreign key referencing Sheet 1 `Header Key*`.
  - `Line Key` (`Col C` / Col 3): Mapped directly from source `ROW_ID` or unique line identifier.
  - `Line Order` (`Col D` / Col 4): Mapped directly from source `LineOrder` or line sequence.
  - `Line Company` (`Col E` / Col 5): Line-level company identifier (e.g. `LE01`).
  - `Ledger Account` (`Col F` / Col 6): General Ledger account number (pure numeric accounts normalized to 5 digits by Python, e.g. `129900106` -> `12990`; alphanumeric subaccounts like `18000_01_02` preserved as text).
  - `Account Set` (`Col G` / Col 7): Mapped from parent account set (e.g. `ACCOUNT_SET`).
  - `Debit Amount` (`Col J` / Col 10): Numeric float. Explicit `0.0` preserved.
  - `Credit Amount` (`Col K` / Col 11): Numeric float. Explicit `0.0` preserved.
  - `Currency` (`Col L` / Col 12): Line currency (e.g. `USD`).
  - `Memo` (`Col T` / Col 20): Mapped from `LineMemo`. Empty or `"NULL"` kept strictly blank by Python with no fallback to header memo.
  - `External Reference ID` (`Col U` / Col 21): Line-level external reference.
  - `Budget Date` (`Col V` / Col 22): Formatted as `YYYY-MM-DD`.
  - `Revenue Category` (`Col W` / Col 23): Worktag Revenue Category ID.
  - `Spend Category` (`Col Y` / Col 25): Master lookup from `Spend Categories.xlsx` (159 accounts) by Ledger Account, falling back to the mapped source `spend_category` column.
  - `Cost Center` (`Col AA` / Col 27): Strictly formatted as 3-digit text (`'000'`, `'090'`, `'070'`, `'200'`) by Python.
  - `Intercompany Affiliate` (`Col AC` / Col 29): Auto-mapped from affiliate columns; Python strips all underscores with zero spaces added (`'LE_04'` -> `'LE04'`).
  - `Balancing Worktag Affiliate` (`Col AE` / Col 31): Line-level Business Unit worktag.

---

## 2. Complete ERP & Source Column Semantic Taxonomy

When analyzing any CSV, Excel, or Fabric GL export (Workday raw extracts, SAP, Oracle, NetSuite, Dynamics, QuickBooks, or custom schemas), map **every applicable source column** into `core_mappings` using these authoritative semantic clusters:

### 2.1 Core Fields (`core_mappings` JSON keys)

| `core_mappings` Key | Workday `v45.1` Target | Authoritative Source Column Aliases & ERP Headers |
| :--- | :--- | :--- |
| `header_key` | Sheet 1 Col B & Sheet 2 Col B | `HeaderKey`, `Header Key`, `Header_Key`, `SpreadsheetKey`, `Spreadsheet Key`, `VoucherNo`, `DocNumber`, `TransactionID`, `EntryNo`, `Batch_ID`, `BatchRef` |
| `journal_key` | Sheet 1 Col F (`Accounting Journal ID`) | `AccountingJournalID`, `Accounting Journal ID`, `JournalKey`, `Journal Key`, `JournalID`, `Journal ID`, `BatchRef`, `DocID` *(Prefer `AccountingJournalID` over `JournalKey` if both exist)* |
| `add_only` | Sheet 1 Col C (`Add Only`) | `AddOnlyJournal`, `Add Only Journal`, `Add Only`, `AddOnly` |
| `company` | Sheet 1 Col L (`Company*`) | `CompanyReferenceID`, `Company Reference ID`, `Company_Reference_ID`, `Company`, `CompanyCode`, `Company Code`, `LegalEntity`, `Entity`, `EntityOrg`, `OrgID` |
| `line_company` | Sheet 2 Col E (`Line Company`) | `LineCompanyReferenceID`, `Line Company Reference ID`, `LineCompany`, `Line Company`, or fallback to `CompanyReferenceID` / `Company` / `EntityOrg` |
| `currency` | Sheet 1 Col M (`Currency*`) | `Currency`, `CurrencyCode`, `Currency Code`, `Currency_ID`, `CurrISO`, `Doc_Currency`, `Cur` |
| `line_currency` | Sheet 2 Col L (`Currency`) | `LineCurrency`, `Line Currency`, or fallback to `Currency` / `CurrencyCode` / `CurrISO` |
| `ledger_type` | Sheet 1 Col N (`Ledger Type*`) | `LedgerType`, `Ledger Type`, `Ledger_Type_ID`, `Ledger` |
| `book_code` | Sheet 1 Col O (`Book Code`) | `BookCode`, `Book Code`, `Book_Code_ID` |
| `accounting_date` | Sheet 1 Col P (`Accounting Date*`) | `AccountingDate`, `Accounting Date`, `PostingDate`, `Posting Date`, `TransactionDate`, `JournalDate`, `TxnDt`, `EffectiveDate` |
| `journal_source` | Sheet 1 Col Q (`Journal Source*`) | `JournalSource`, `Journal Source`, `SourceSystem` |
| `journal_entry_memo` | Sheet 1 Col V (`Journal Entry Memo`) | `JournalEntryMemo`, `Journal Entry Memo`, `HeaderMemo`, `Header Memo`, `HeaderDescription` |
| `journal_ext_ref` | Sheet 1 Col W (`External Reference ID`) | `JournalExternalReferenceID`, `Journal External Reference ID`, `HeaderExternalReferenceID` |
| `journal_number` | Sheet 1 Col K (`Journal Number`) | `JournalNumber`, `Journal Number`, `DocNum` |
| `line_key` | Sheet 2 Col C (`Line Key`) | `ROW_ID`, `RowID`, `Row ID`, `LineKey`, `Line Key`, `LineNumber`, `ItemNo`, `SeqNo`, `SeqNum`, `Line_Id` |
| `line_order` | Sheet 2 Col D (`Line Order`) | `LineOrder`, `Line Order`, `LineSequence`, `Ordering`, `LineItem`, or `ROW_ID` / `SeqNum` |
| `ledger_account` | Sheet 2 Col F (`Ledger Account`) | `LedgerAccountReferenceID`, `Ledger Account Reference ID`, `LedgerAccount`, `Ledger Account`, `GLAccount`, `GL Account`, `GL_Code`, `AccountCode`, `NominalCode`, `AccountNumber`, `Account` |
| `account_set` | Sheet 2 Col G (`Account Set`) | `LedgerAccountReferenceID_ParentID`, `AccountSet`, `Account Set`, `Account_Set_ID`, `ChartOfAccounts`, `COA`, `AccountGroup` |
| `debit` | Sheet 2 Col J (`Debit Amount`) | `DebitAmount`, `Debit Amount`, `Debit`, `DrAmount`, `DR_AMT`, `Dr_Val`, `Dr`, `AmountDebit`, `Debit_USD` *(NEVER map a Credit column here)* |
| `credit` | Sheet 2 Col K (`Credit Amount`) | `CreditAmount`, `Credit Amount`, `Credit`, `CrAmount`, `CR_AMT`, `Cr_Val`, `Cr`, `AmountCredit`, `Credit_USD` *(NEVER map a Debit column here)* |
| `memo` | Sheet 2 Col T (`Memo`) | `LineMemo`, `Line Memo`, `Memo`, `LineDescription`, `Description`, `Narration`, `Narr`, `LineText`, `ItemMemo`, `Remarks` |
| `line_ext_ref` | Sheet 2 Col U (`External Reference ID`) | `JournalLineExternalReferenceID`, `Journal Line External Reference ID`, `LineExternalReferenceID` |
| `budget_date` | Sheet 2 Col V (`Budget Date`) | `BudgetDate`, `Budget Date`, `Budget_Period` |
| `cost_center` | Sheet 2 Col AA (`Cost Center`) | `Worktag_Cost_Center_Reference_ID`, `CostCenter`, `Cost Center`, `Cost_Center_Reference_ID`, `Cost_Center_ID`, `CostCenterID`, `Department`, `Dept`, `DeptNum`, `CC`, `CostCentre`, `ProfitCenter` |
| `intercompany_affiliate` | Sheet 2 Col AC (`Intercompany Affiliate`) | `Worktag_Intercompany_Affiliate_ID`, `IntercompanyAffiliate`, `Intercompany Affiliate`, `Intercompany_Affiliate_ID`, `Worktag_Intercompany_Affliate_ID`, `IntercompanyAffliate`, `Worktag_Affiliate_ID`, `Affiliate`, `Affiliate_ID`, `Affliate Company`, `Affliate_Company`, `Affiliate Company`, `Affiliate_Company`, `Intercompany_Company_ID`, `IntercompanyCompany`, `IntercoAffiliate`, `IC_Affiliate`, `TradingPartner`, `Trading_Partner`, `PartnerCo`, `PartnerEntity`, `InterCo` |
| `spend_category` | Sheet 2 Col Y (`Spend Category`) | `Worktag_Spend_Category_ID`, `SpendCategory`, `Spend Category`, `Spend_Category_ID`, `Spend_Cat`, `ExpenseType` |
| `revenue_category` | Sheet 2 Col W (`Revenue Category`) | `Worktag_Revenue_Category_ID`, `RevenueCategory`, `Revenue Category`, `Revenue_Category_ID` |
| `balancing_worktag` | Sheet 2 Col AE (`Balancing Worktag Affiliate`) | `Worktag_Business_Unit_ID`, `BalancingWorktagAffiliate`, `Balancing Worktag Affiliate`, `BusinessUnit`, `Business Unit`, `Business_Unit_ID`, `BU`, `Division` |
| `custom_organization` | Sheet 2 (`Custom Organization`) | `Worktag_Custom_Organization_Reference_ID`, `CustomOrganization`, `Custom Organization`, `Custom_Organization_Reference_ID`, `Custom_Org` |
| `custom_worktag_1` | Sheet 2 (`Custom Worktag 1`) | `Worktag_Custom_Worktag_1_ID`, `CustomWorktag1`, `Custom Worktag 1` |

### 2.2 Extra Optional Workday Row 5 Columns (`auto_discovered_mappings`)

Use `auto_discovered_mappings` **ONLY** for additional non-core columns that exist in the provided target template Row 5 headers and are **not** already mapped in `core_mappings`:
- **Header-level (`Import Accounting Journal`)**:
  - `Balancing Worktag` <- `OptionalBalancingWorktags_Business_Unit_ID`, `BalancingWorktag`, `Header_Business_Unit_ID`
  - `Adjustment Journal` <- `AdjustmentJournal`, `Adjustment Journal`
  - `Create Reversal` <- `CreateReversal`, `Create Reversal`
  - `Reversal Date` <- `ReversalDate`, `Reversal Date`
  - `Control Total Amount` <- `ControlTotalAmount`, `Control Total Amount`
  - `Currency Rate Type` <- `CurrencyRateType`, `Currency_Rate_Type_ID`
  - `Currency Rate` <- `CurrencyRate`, `Currency Rate`
  - `Document Link` <- `DocumentLink`, `Document Link`
- **Line-level (`Journal Entry Line Replacement`)**:
  - `Supplier` <- `Worktag_Supplier_ID`, `Supplier`, `Vendor`, `VendorID`
  - `Customer` <- `Worktag_Customer_ID`, `Customer`, `CustomerReferenceID`
  - `Fund`, `Grant`, `Program`, `Project`, `Location`, `Region`, `Bank Account`, `Loan` <- matching `Worktag_*` columns (ONLY if that header exists in the template)
  - `Custom Worktag 2`–`5` <- `Worktag_Custom_Worktag_2_ID`–`5_ID` (ONLY if that header exists in the template)
  - `Tax Code`, `Tax Rate`, `Tax Type`, `Tax Applicability`, `Include Tax Lines`
  - `Quantity`, `Unit of Measure`, `Exclude from Spend Report`
  - `External Business Entity Name`, `External Business Entity Address`, `External Business Entity Tax ID`, `External Supplier Invoice Source`

### 2.3 Columns to Ignore (Do NOT Map)
- Any metadata qualifier columns ending in `ReferenceIDType`, `ParentIDType`, or `IDType` (e.g. `CompanyReferenceIDType`, `LedgerAccountReferenceIDType`).
- `AccountingJournalReferenceID` (Sheet 1 Col E must remain strictly blank).
- `Record_Quantity` (Sheet 1 Col U must remain strictly blank).
- `Submit` (Sheet 1 Col AG `Auto Complete` is always forced to `'Y'` locally).

---

## 3. Transformation & Integrity Rules (Enforced Locally by Python)

After Claude AI returns the JSON mapping plan, Python independently validates the plan and executes these deterministic rules locally:
1. **Mapping Safety Validation**: Rejects unknown columns, invalid template targets, confidence `< 0.85` on extra columns, and any Debit/Credit swap or duplicate amount assignment.
2. **Intercompany Affiliate Underscore Stripping**: `'LE_04'` -> `'LE04'` (never add spaces).
3. **Cost Center 3-Digit Text Formatting**: `'0'` -> `'000'`, `'90'` -> `'090'`, `'70'` -> `'070'` (Excel format `@`).
4. **Ledger Account Normalization**: Pure numeric accounts normalized to 5 digits (`int`); alphanumeric subaccounts preserved as text.
5. **Zero Amount Preservation**: Explicit `0.0` debits/credits preserved as `0.0`.
6. **Line Memo Blank Handling**: Empty / `"NULL"` / `"None"` / `"NaN"` mapped strictly as blank (`None`), zero fallback to header memo.
7. **Spend Category Master Lookup**: Cross-references `Ledger Account` against `Spend Categories.xlsx` (159 rules), falling back to source `spend_category`.
8. **Formula Injection Neutralization**: Neutralizes leading `=`, `+`, `-`, `@` in text cells.
9. **Debit / Credit Balance Invariant**: Enforces exact `$0.00` variance before saving the workbook.
