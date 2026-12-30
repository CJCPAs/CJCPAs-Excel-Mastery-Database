# Financial Statement Auditing Through VBA

*Educational only, provided "as is." Not professional advice. Back up your file before you run a macro. See the [full disclaimer](../../README.md#important-disclaimer).*

> **Audit Smarter, Not Harder** - VBA starting points to support financial statement audit work under **GAAS** and **GAAP**

---

## Overview

This section provides VBA macros that automate the mechanical parts of audit procedures for the major financial statement line items: tie-outs, recalculations, flags, and selections. They are examples to adapt and test, not a complete audit program. Each module is designed to:

- Accept **standardized inputs** (GL Detail + Sub-Ledger)
- Support **substantive testing**
- Address **management assertions** (Existence, Completeness, Valuation, Rights, Presentation)
- Generate **exception reports** for follow-up
- Lay out a **draft workpaper** for you to complete

---

## Quick Navigation

### Balance Sheet Accounts

| Account | Key Audit Procedures | Assertions Tested |
|---------|---------------------|-------------------|
| [**Cash & Cash Equivalents**](./balance-sheet/cash.md) | Bank reconciliation, cutoff, confirmation | Existence, Completeness, Valuation |
| [**Accounts Receivable**](./balance-sheet/accounts-receivable.md) | Aging analysis, confirmations, subsequent receipts, allowance | Existence, Valuation, Completeness |
| [**Inventory**](./balance-sheet/inventory.md) | Test counts, NRV, obsolescence | Existence, Valuation, Completeness |
| [**Prepaid Expenses**](./balance-sheet/prepaids.md) | Recalculation, amortization, support | Existence, Valuation, Accuracy |
| [**Property, Plant & Equipment**](./balance-sheet/ppe.md) | Additions, disposals, depreciation, impairment | Existence, Valuation, Completeness |
| [**Intangible Assets**](./balance-sheet/intangibles.md) | Amortization recalculation, rollforward, items for impairment review, five-year amortization | Valuation, Presentation |
| [**Accounts Payable**](./balance-sheet/accounts-payable.md) | Search for unrecorded liabilities, cutoff, vendor concentration | Completeness, Existence, Accuracy |
| [**Accrued Expenses**](./balance-sheet/accrued-expenses.md) | Subsequent payments, year-over-year review | Completeness, Valuation, Accuracy |
| [**Debt**](./balance-sheet/debt.md) | Confirmation, recalculation, covenant testing | Existence, Completeness, Valuation |
| [**Equity**](./balance-sheet/equity.md) | Roll-forward, authorization, dividends | Existence, Completeness, Presentation |

### Income Statement Accounts

| Account | Key Audit Procedures | Assertions Tested |
|---------|---------------------|-------------------|
| [**Revenue**](./income-statement/revenue.md) | Cutoff testing, analytical procedures, detail testing | Occurrence, Completeness, Accuracy |
| [**Cost of Goods Sold**](./income-statement/cogs.md) | Gross margin analysis, inventory tie-out, cost testing | Accuracy, Completeness, Cutoff |
| [**Operating Expenses**](./income-statement/operating-expenses.md) | Analytical procedures, vouching, search for unusual | Occurrence, Accuracy, Classification |
| [**Payroll Expense**](./income-statement/payroll.md) | Register tie-out, withholding recalculation, ghost employee check | Occurrence, Accuracy, Completeness |
| [**Depreciation & Amortization**](./income-statement/depreciation.md) | Recalculation by asset, useful-life consistency, expense by month | Accuracy, Completeness |
| [**Interest Expense**](./income-statement/interest.md) | Recalculation from dated balances, accrued interest, effective rate | Accuracy, Completeness, Cutoff |
| [**Income Tax Expense**](./income-statement/income-tax.md) | Provision recalculation, rate analysis, deferred taxes | Accuracy, Valuation |

---

## Standardized Input Formats

### GL Detail Format (Required for all modules)

Your General Ledger detail export should have these columns:

| Column | Header Name | Description | Format |
|--------|-------------|-------------|--------|
| A | `Date` | Transaction date | Date |
| B | `JE_Number` | Journal entry reference | Text |
| C | `Account` | GL account number | Text |
| D | `Account_Name` | GL account description | Text |
| E | `Description` | Transaction description | Text |
| F | `Debit` | Debit amount | Number |
| G | `Credit` | Credit amount | Number |
| H | `Source` | Source module (AP, AR, etc.) | Text |

**Two rules that decide whether the balances tie:**
- **Balance sheet accounts:** include an opening-balance line per account, dated on or before the first day of the year (or export all activity since inception). The macros compute balances as debits less credits through period end; they do not know the opening balance.
- **Income statement accounts:** export before year-end closing entries.

Post-period entries can stay in the sheet for cutoff tests. The macros leave them out of period-end balances.

### Sub-Ledger Formats

Each account section specifies its required sub-ledger format. Common formats:

**Accounts Receivable Sub-Ledger:**
| Column | Header | Description |
|--------|--------|-------------|
| A | `Customer_ID` | Unique customer identifier |
| B | `Customer_Name` | Customer name |
| C | `Invoice_Number` | Invoice reference |
| D | `Invoice_Date` | Date of invoice |
| E | `Due_Date` | Payment due date |
| F | `Amount` | Open (unpaid) invoice balance |
| G | `Current` | Not yet due |
| H | `1_30_Days` | 1-30 days past due |
| I | `31_60_Days` | 31-60 days past due |
| J | `61_90_Days` | 61-90 days past due |
| K | `Over_90_Days` | More than 90 days past due |

**Accounts Payable Sub-Ledger:**
| Column | Header | Description |
|--------|--------|-------------|
| A | `Vendor_ID` | Unique vendor identifier |
| B | `Vendor_Name` | Vendor name |
| C | `Invoice_Number` | Vendor invoice reference |
| D | `Invoice_Date` | Date of invoice |
| E | `Due_Date` | Payment due date |
| F | `Amount` | Open (unpaid) invoice balance |
| G | `Current` | Not yet due |
| H | `1_30_Days` | 1-30 days past due |
| I | `31_60_Days` | 31-60 days past due |
| J | `Over_60_Days` | More than 60 days past due |

---

## Management Assertions (GAAS)

Every audit procedure tests one or more assertions:

### Balance Sheet Assertions
| Assertion | What It Means | How We Test |
|-----------|---------------|-------------|
| **Existence** | Assets/liabilities actually exist | Confirmations, physical inspection, subsequent receipts |
| **Completeness** | All items are recorded | Search for unrecorded items, cutoff testing |
| **Valuation** | Recorded at correct amounts | Recalculation, market comparison, impairment testing |
| **Rights & Obligations** | Company owns assets / owes liabilities | Title review, debt agreements, legal confirmations |
| **Presentation** | Properly classified and disclosed | Review classifications, note disclosures |

### Income Statement Assertions
| Assertion | What It Means | How We Test |
|-----------|---------------|-------------|
| **Occurrence** | Transactions actually happened | Vouching to support, confirmations |
| **Completeness** | All transactions recorded | Analytical procedures, cutoff testing |
| **Accuracy** | Amounts are mathematically correct | Recalculation, footing, extensions |
| **Cutoff** | In correct period | Test transactions around period end |
| **Classification** | In correct accounts | Review coding, unusual items |

---

## How to Use These Audit Modules

### Step 1: Prepare Your Data
1. Export GL detail to Excel in the standard format above
2. Export relevant sub-ledger (AR aging, AP aging, inventory listing, etc.)
3. Place each on its own worksheet with headers in Row 1

### Step 2: Name Your Worksheets
The VBA expects these worksheet names. Every module also needs `GL_Detail`. Each page lists the columns.

| Module | Other input sheets |
|--------|--------------------|
| Cash | `Bank_Recs`, `Bank_Statements`, `Outstanding_Checks` |
| Accounts Receivable | `AR_Aging`, `Subsequent_Receipts` |
| Inventory | `Inventory_Listing`, `Test_Counts` |
| Prepaids | `Prepaids_Schedule` |
| PP&E | `FA_Register`, `Additions`, `Disposals` |
| Intangible Assets | `Intangibles_Schedule` |
| Accounts Payable | `AP_Aging`, `Subsequent_Disbursements` |
| Accrued Expenses | `Accruals_Detail` |
| Debt | `Debt_Schedule`, `Interest_Payments` |
| Equity | `Equity_Schedule`, `Stock_Transactions` |
| Revenue | `Sales_Detail`, `Prior_Year_Revenue` |
| COGS | `Purchases` |
| Payroll | `Payroll_Register`, `Employee_Master` |
| Operating Expenses | `OpEx_Budget` (optional) |
| Depreciation & Amortization | `Depreciation_Schedule`, `Intangibles_Schedule` (optional) |
| Interest Expense | `Debt_Schedule`, `Interest_Payments` |
| Income Tax | `Tax_Provision`, `Book_Tax_Differences` |

### Step 3: Run the Audit Module
1. Work in a **copy** of your data, saved as `.xlsm`. Macros cannot be undone with Ctrl+Z
2. Press **Alt+F11** to open VBA Editor
3. Insert a new Module (one module per account page, so the helper functions do not clash)
4. Copy/paste the relevant audit code
5. **Set the period end** on the `yearEnd = ...` line near the top of each macro (Payroll and Revenue ask for it when you run them). The default is December 31 of last calendar year; it is wrong for fiscal-year clients and for interim work
6. Try it on made-up data first. The [Intangible Assets](./balance-sheet/intangibles.md#test-it-first-sample-data-and-expected-result), [Depreciation](./income-statement/depreciation.md#test-it-first-sample-data-and-expected-result), and [Interest](./income-statement/interest.md#test-it-first-sample-data-and-expected-result) pages include sample inputs with planted errors and the results you should get
7. Check the account-number prefixes (for example `"11"` for receivables) against the client's chart of accounts, and set the thresholds
8. Click inside the macro and press **F5** to run
9. Review the generated worksheet

Re-running a macro deletes and rebuilds its output sheet. Excel asks first. Choose Cancel if you have typed notes or conclusions there, rename that sheet, then run again.

### Step 4: Review Exceptions
Each module creates an exception report highlighting:
- Items exceeding materiality thresholds
- Reconciling differences
- Potential misstatements
- Items requiring additional procedures

---

## Audit Workflow

```
┌─────────────────────────────────────────────────────────────┐
│                    AUDIT WORKFLOW                           │
├─────────────────────────────────────────────────────────────┤
│                                                             │
│  1. PLANNING                                                │
│     ├── Set materiality thresholds                          │
│     ├── Identify significant accounts                       │
│     └── Determine sample sizes                              │
│                                                             │
│  2. DATA PREPARATION                                        │
│     ├── Export GL detail (standard format)                  │
│     ├── Export sub-ledgers                                  │
│     └── Obtain supporting documents                         │
│                                                             │
│  3. RUN AUDIT MODULES                                       │
│     ├── Balance Sheet accounts                              │
│     │   ├── Cash                                            │
│     │   ├── Receivables                                     │
│     │   ├── Inventory                                       │
│     │   ├── Fixed Assets                                    │
│     │   ├── Intangible Assets                               │
│     │   ├── Payables                                        │
│     │   ├── Accruals                                        │
│     │   └── Debt & Equity                                   │
│     │                                                       │
│     └── Income Statement accounts                           │
│         ├── Revenue                                         │
│         ├── COGS                                            │
│         ├── Operating Expenses, Payroll                     │
│         ├── Depreciation, Interest, Income Tax              │
│         └── Other Income/Expense                            │
│                                                             │
│  4. REVIEW EXCEPTIONS                                       │
│     ├── Investigate flagged items                           │
│     ├── Request client explanations                         │
│     └── Propose adjustments if needed                       │
│                                                             │
│  5. CONCLUDE                                                │
│     ├── Summarize findings                                  │
│     ├── Document conclusions                                │
│     └── Complete the workpapers                             │
│                                                             │
└─────────────────────────────────────────────────────────────┘
```

---

## Setting Materiality

The thresholds are constants near the top of each macro. **The values are placeholders and differ between modules** (for example, PP&E uses $100,000 and prepaids $25,000). Set them to your engagement's figures in every module you run:

```vba
' Near the top of the macro (not every module uses both)
Const MATERIALITY As Double = 50000   ' Overall materiality
Const TRIVIAL As Double = 2500        ' Below this = clearly trivial
```

Performance materiality is lower than overall materiality (75% of overall, or $37,500 here, is one common starting point). The macros do not apply it for you.

**Common Materiality Rules of Thumb** (firm practice, not set by the standards; AU-C 320 leaves the benchmark and percentage to professional judgment):

| Benchmark | Common Range | Example ($10M base) |
|-----------|---------------|------------------------|
| Revenue | 0.5% - 1% | $50,000 - $100,000 |
| Total Assets | 0.5% - 1% | $50,000 - $100,000 |
| Net Income | 5% - 10% | Variable |
| Equity | 1% - 2% | Variable |

---

## Sample Size Determination

These modules do **not** calculate sample sizes. Selections use a fixed count or a dollar threshold (for example `SAMPLE_SIZE = 25`), which you should replace with a size you can support under AU-C 530. A simplified monetary-unit formula, assuming no expected misstatement:

```
n = (Confidence Factor x Population Value) / Tolerable Misstatement

Example: 95% confidence factor 3.0, population $2,000,000, tolerable misstatement $75,000
n = 3.0 x 2,000,000 / 75,000 = 80 items
```

Expected misstatement raises the sample size; use your firm's tables or software for that case.

---

## Quick Start: Run Full Balance Sheet Audit

```vba
Sub RunFullBalanceSheetAudit()
    '================================================
    ' Master Audit Controller - Balance Sheet
    ' Runs the main macro from each balance sheet page.
    ' Paste every module first and set yearEnd in each one:
    ' this procedure will not compile if any are missing.
    '================================================

    Dim startTime As Double
    startTime = Timer

    MsgBox "Starting Full Balance Sheet Audit..." & vbCrLf & _
           "Ensure all required worksheets are prepared.", vbInformation

    ' Run each module
    Call AuditCash_BankReconciliation
    Call AuditAccountsReceivable
    Call AuditInventory
    Call AuditPrepaids
    Call AuditPPE
    Call AuditIntangibles
    Call AuditAccountsPayable
    Call AuditAccruedExpenses
    Call AuditDebt
    Call AuditEquity

    MsgBox "Balance sheet macros finished." & vbCrLf & _
           "Time: " & Round(Timer - startTime, 1) & " seconds" & vbCrLf & _
           "Review exception reports on each audit worksheet.", vbInformation

End Sub
```

---

## File Organization

```
financial-statement-auditing/
├── README.md (this file)
├── balance-sheet/
│   ├── cash.md
│   ├── accounts-receivable.md
│   ├── inventory.md
│   ├── prepaids.md
│   ├── ppe.md
│   ├── intangibles.md
│   ├── accounts-payable.md
│   ├── accrued-expenses.md
│   ├── debt.md
│   └── equity.md
└── income-statement/
    ├── revenue.md
    ├── cogs.md
    ├── operating-expenses.md
    ├── payroll.md
    ├── depreciation.md
    ├── interest.md
    └── income-tax.md
```

---

## Important Notes

### GAAS Compliance
Running these macros does not by itself satisfy **Generally Accepted Auditing Standards** (GAAS). They support work under sections such as:
- AU-C Section 330: Responding to assessed risks
- AU-C Section 500: Audit Evidence
- AU-C Section 501: Specific considerations for selected items (inventory, litigation, and others)
- AU-C Section 505: External Confirmations
- AU-C Section 520: Analytical Procedures
- AU-C Section 530: Audit Sampling
- AU-C Section 540: Auditing accounting estimates

Audits of public companies (issuers) follow PCAOB standards instead.

### GAAP Compliance
The tests relate to **Generally Accepted Accounting Principles** (GAAP) topics such as:
- ASC 606: Revenue Recognition
- ASC 842: Leases
- ASC 330: Inventory
- ASC 360: Property, Plant & Equipment
- ASC 326: Credit Losses (allowance on trade receivables), with ASC 310: Receivables
- ASC 450: Contingencies

### Professional Judgment Required
These VBA modules are **tools to assist** the auditor, not replace professional judgment. Always:
- Apply professional skepticism
- Consider entity-specific risks
- Modify procedures as needed
- Document your conclusions

---

## Next Steps

1. **[Start with Cash](./balance-sheet/cash.md)** - The most straightforward account to audit
2. **[Accounts Receivable](./balance-sheet/accounts-receivable.md)** - High risk, detailed procedures
3. **[Revenue Testing](./income-statement/revenue.md)** - Critical income statement account

---

[⬅️ Back to VBA Macros](../README.md) | [🏠 Back to Home](../../README.md)
