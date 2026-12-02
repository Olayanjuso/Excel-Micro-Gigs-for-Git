# Corporate Cash Flow Reconciliation Pipeline
### Excel, Power Query & XLOOKUP | Automated Bank-to-Ledger Reconciliation


> ▶️ **Watch Demo:** [Watch 2-Minute Video Walkthrough on YouTube](https://youtu.be/i-I9DmAVcW4)

![Excel](https://img.shields.io/badge/Excel-2021%2B-217346?style=flat-square&logo=microsoft-excel&logoColor=white)
![Power Query](https://img.shields.io/badge/Power_Query-ETL-F2C811?style=flat-square)
![Finance](https://img.shields.io/badge/Finance-Reconciliation-0F2A44?style=flat-square)
![Status](https://img.shields.io/badge/Status-Complete-2ECC71?style=flat-square)

> An automated Excel pipeline that uses Power Query to clean raw bank statements and XLOOKUP formulas to reconcile them against the internal ledger. It extracts embedded transaction IDs, calculates variance, flags cleared vs. pending items, and isolates unrecorded bank fees and system errors.

![Client Brief](Images/01_client_brief.png)

---

## Table of Contents

- [Project Overview & Client Brief](#-project-overview--client-brief)
- [Raw Data Inputs](#-raw-data-inputs)
- [How It Works - Power Query + XLOOKUP](#-how-it-works---power-query--xlookup)
- [Reconciled Outputs](#-reconciled-outputs)
- [KPI Summary](#-kpi-summary)
- [How to Use](#-how-to-use)
- [Project Structure](#-project-structure)
- [Tech Stack](#-tech-stack)

---

## 📋 Project Overview & Client Brief

Finance and accounting teams often spend hours manually matching bank exports against internal ledger records using fragile `VLOOKUP` formulas.

This pipeline replaces manual reconciliation with a repeatable, audit-ready workflow built natively in **Excel with Power Query + XLOOKUP**.

Paste your raw data. Refresh once. The reconciliation and KPIs update instantly.

**What it solves:**
- Manual, error-prone matching
- Broken VLOOKUPs when IDs are hidden in text
- Missed bank fees and system errors
- No audit trail for month-end close

**What it delivers:**
- One-click refresh
- Clean, standardized data
- Full reconciliation with variance flags
- Separate log for fees and exceptions
- Instant KPI Summary for month-end sign-off

---

## 📂 Raw Data Inputs

The workbook ingests two separate raw exports without requiring pre-formatting:

### 1. Raw Bank Statement (`Bank_Statement_Raw`)
Contains padded transaction strings, posting dates, amounts, uncategorized monthly service fees, and system drop errors.

| Field | Example | Notes |
| :--- | :--- | :--- |
| Bank Description | `POS-PURCHASE-1000-EXP` | Padded string with embedded ID |
| Posting Date | 2026-10-02 | Bank posting date |
| Bank Amount | 3478.83 | Amount as posted by bank |
| Other Charges | `-$12.50` | Uncategorized monthly service fee |
| System Error | `#REF! ERROR-SYSTEM-DROP` | System drop anomaly |

### 2. Internal Ledger Export (`Internal_Ledger_Raw`)
Contains clean 4-digit `Transaction_ID` keys, ledger dates, account classifications, and recorded amounts.

| Field | Example | Notes |
| :--- | :--- | :--- |
| Transaction_ID | `1000` | Clean 4-digit join key |
| Ledger Date | 2026-10-01 | Internal posting date |
| Account Type | `Asset`, `Liability`, `Revenue`, `Expense` | Account classification |
| Ledger Amount | 3493.83 | Amount as recorded internally |

### Raw Data Preview

| Raw Bank Statement Export | Raw Internal Ledger Export |
| :---: | :---: |
| ![Raw Bank Statement](Images/01_raw_data_bank_statement.png) | ![Raw Internal Ledger](Images/02_raw_data_internal_ledger.png) |

### 3. Clean Bank Statement (`Clean_Bank_Statement`)
A Power Query output that cleans the raw bank export and adds the extracted ID key for lookup.

| Field | Example | Notes |
| :--- | :--- | :--- |
| Bank Description | `POS-PURCHASE-1000-EXP` | Original description |
| Bank Date | 2026-10-02 | Bank posting date |
| Bank Amount | 3478.83 | Bank amount |
| Bank Desc | `1000` | Extracted 4-digit Transaction_ID |

---

## ⚙️ How It Works - Power Query + XLOOKUP

![Power Query Transformation](Images/03_pq_transformation.png)

This is a hybrid pipeline. Power Query does the cleaning, XLOOKUP does the reconciliation.

### 1. Power Query - String Parsing & ID Extraction
Power Query strips text padding and prefixes / suffixes from `Bank_Description` to isolate the embedded 4-digit numeric `Transaction_ID` join key, stored in `Clean_Bank_Statement[Bank_Desc]`.

| Before | After |
| :--- | :--- |
| `POS-PURCHASE-1000-EXP` | `1000` |
| `WIRE-TRANSFER-1008-BAL` | `1008` |

### 2. Power Query - Null & Error Handling
Evaluates non-transactional bank rows (such as service fees and `#REF!` system drops) via conditional logic, assigning a standardized `"No ID"` placeholder so lookups never break.

| Bank Row Type | Handling |
| :--- | :--- |
| Service Fee | Assigned `"No ID"` |
| `#REF!` System Drop | Assigned `"No ID"` |
| Valid Transaction | Extracted 4-digit ID |

### 3. XLOOKUP - Ledger to Bank Reconciliation (`Ledger_vs_bank`)
Uses `XLOOKUP` to pull the matching bank record for every ledger row, using `Transaction_ID` as the key.

```excel
Bank Match:
=XLOOKUP([Transaction_ID], Clean_Bank_Statement[Bank_Desc], Clean_Bank_Statement[Bank_Description], "Unmatched", 0)

Bank Amount matched:
=XLOOKUP([Transaction_ID], Clean_Bank_Statement[Bank_Desc], Clean_Bank_Statement[Bank_Amount], "Unmatched / Uncleared", 0)

Variance:
=IF(ISNUMBER([Bank Amount matched]), [Amount] - [Bank Amount matched], 0)

Status_Flag:
=IFS([Bank Amount matched] = "Unmatched / Uncleared", "Pending Clearing", [Bank Amount matched] = [Amount], "Reconciled Correctly", TRUE, "Variance error")
```

| Status Flag | Condition | Example |
| :--- | :--- | :--- |
| `Reconciled Correctly` | Variance = $0.00 | Ledger and bank match |
| `Variance error` | Variance != $0.00 | $15.00 discrepancy, e.g. Ledger 3493.83 vs Bank 3478.83 for ID 1000 |
| `Pending Clearing` | No match in bank | Recorded in ledger, not yet settled at bank |

### 4. Reverse XLOOKUP - Exception & Fee Isolation (`Bank Fee Adjustments Log`)
Performs a reverse `XLOOKUP` from bank to ledger to surface every item marked `"Not in ledger"` for rapid month-end journal adjustments.

```excel
Bank_Tx_ID:
=IF(ISBLANK([Bank_Desc]), "No ID", [Bank_Desc])

Ledger Amount matched:
=XLOOKUP([Bank_Tx_ID], Ledger_vs_bank[Transaction_ID], Ledger_vs_bank[Amount], "Not in ledger", 0)
```

| Exception Type | Example |
| :--- | :--- |
| Unrecorded Bank Fee | `MONTHLY-SERVICE-FEE-UNCATEGORIZED` |
| Unmatched Wire / ACH | Wire not in ledger |
| System Drop Anomaly | `#REF! ERROR-SYSTEM-DROP` |

---

## 📊 Reconciled Outputs

### 1. Ledger vs. Bank Reconciliation
Provides a complete audit trail comparing internal ledger amounts against matched bank settlements, highlighting $15.00 variances and uncleared items at a glance.

| Output Column | Description |
| :--- | :--- |
| Transaction_ID | Join key |
| Date | Ledger date |
| Account_Type | Asset / Liability / Revenue / Expense |
| Amount | Internal recorded amount |
| Bank Match | Matched bank description or `Unmatched` |
| Bank Date | Matched bank date |
| Bank Amount matched | Matched bank amount or `Unmatched / Uncleared` |
| Variance | Ledger Amount - Bank Amount matched |
| Status_Flag | Reconciled / Variance / Pending |

![Ledger Reconciled Against Bank](Images/04_ledger_reconciled_against_bank.png)

### 2. Unmatched Bank & Fee Adjustments Log
Isolates unrecorded bank charges (`MONTHLY-SERVICE-FEE-UNCATEGORIZED`), unmatched wire / ACH items, and system drop anomalies so accountants can book adjusting entries immediately.

Filter this sheet to `"Not in ledger"` to see only exceptions.

| Output Column | Description |
| :--- | :--- |
| Bank Description | Original bank description |
| Bank Date | Bank posting date |
| Bank Amount | Unmatched amount |
| Bank Desc | Extracted ID |
| Bank_Tx_ID | ID or `No ID` |
| Ledger Amount matched | Ledger amount or `Not in ledger` |

![Unmatched Bank Adjustments Log](Images/05_unmatched_bank_adjustments_log.png)

---

## 📈 KPI Summary

The final tab `KPI Summary` gives an instant month-end snapshot. No pivot needed.

Results from the demo video:

| KPI | Count | Amount |
| :--- | :--- | :--- |
| Total Ledger records | 1000 | $2,503,776.32 |
| Reconciled Correctly | 931 | $2,329,398.05 |
| Variance error | 19 | $285.00 |
| Pending Clearing | 50 | $133,505.38 |
| Total Bank Records | 1001 | $2,369,660.94 |
| Bank Records Not in Ledger | 51 | -$325.00 |

This is what a manager sees first: 931 reconciled, only 19 variances to investigate, 50 pending to follow up, and 51 bank items not in ledger (mostly -$12.50 fees and $0.00 system drops).

![KPI Summary](Images/06_kpi_summary.png)

---

## 🚀 How to Use

### Step 1: Load Bank Data
1. Open the `Bank_Statement_Raw` tab
2. Select existing data rows (row 2 down, keeping the header row) and right-click → Delete → Table Rows
3. Ensure your new export has the exact 3 column headers: `Bank_Description`, `Bank_Date`, `Bank_Amount`
4. Click cell `A2` and Paste Values (`Ctrl + Shift + V`). The table will auto-resize.

### Step 2: Load Ledger Data
1. Open the `Internal_Ledger_Raw` tab
2. Select existing data rows (row 2 down) and right-click → Delete → Table Rows
3. Ensure your export has the exact 4 column headers: `Transaction_ID`, `Date`, `Account_Type`, `Amount`
4. Click cell `A2` and Paste Values (`Ctrl + Shift + V`).

### Step 3: Refresh Pipeline
Navigate to **Data → Refresh All** (or press `Ctrl + Alt + F5`).

Power Query will update `Clean_Bank_Statement`, XLOOKUP will update `Ledger_vs_bank` and `Bank Fee Adjustments Log`, and `KPI Summary` will update automatically.

### Step 4: Audit Results
1. Filter `Status_Flag` in `Ledger_vs_bank` to review variances / pending items
2. Inspect `Bank Fee Adjustments Log` (filtered to `"Not in ledger"`) for unrecorded bank fees
3. Check `KPI Summary` for month-end sign-off
4. Book adjusting entries for all items marked `"Not in ledger"`

| Quick Check | Where To Look |
| :--- | :--- |
| Variances to fix | `Ledger_vs_bank` → Filter `Variance error` |
| Pending items | `Ledger_vs_bank` → Filter `Pending Clearing` |
| Fees to book | `Bank Fee Adjustments Log` → Filter `Not in ledger` |
| Month-end totals | `KPI Summary` |

---

## 📁 Project Structure

```text
Project 5 The Corporate Cash Flow Reconciliation & Bank Statement Matcher/
├── README.md
├── Corporate_Cash_Flow_Reconciliation_Pipeline.xlsx
└── Images/
    ├── 01_client_brief.png
    ├── 01_raw_data_bank_statement.png
    ├── 02_raw_data_internal_ledger.png
    ├── 03_pq_transformation.png
    ├── 04_ledger_reconciled_against_bank.png
    ├── 05_unmatched_bank_adjustments_log.png
    └── 06_kpi_summary.png
```

| Sheet | Purpose |
| :--- | :--- |
| `Start Here` | Instructions + Video Walkthrough |
| `Bank_Statement_Raw` | Paste raw bank export |
| `Internal_Ledger_Raw` | Paste raw ledger export |
| `Clean_Bank_Statement` | Power Query cleaned bank + extracted ID |
| `Ledger_vs_bank` | XLOOKUP reconciliation + Variance + Status |
| `Bank Fee Adjustments Log` | Reverse XLOOKUP + `Not in ledger` exceptions |
| `KPI Summary` | Totals, Reconciled / Variance / Pending / Not in Ledger |

---

## 🛠️ Tech Stack

| Tool | Use |
| :--- | :--- |
| Microsoft Excel 2021+ | Workbook + Excel Tables |
| Power Query (M Language) | ETL, Cleaning, ID Extraction |
| XLOOKUP | Two-way lookup Ledger ↔ Bank |
| IFS / IF / ISNUMBER / ISBLANK | Variance, Status, Error Handling |
| Structured References | Table formulas that auto-fill |

---

## ✅ Key Features Summary

| Feature | Included |
| :--- | :--- |
| One-click Refresh | Yes |
| Automatic ID Extraction | Yes |
| XLOOKUP Reconciliation | Yes |
| Variance Detection | Yes |
| Pending Clearing Flag | Yes |
| Bank Fee Isolation | Yes |
| System Error Handling | Yes |
| KPI Summary Dashboard | Yes |
| Audit-ready Output | Yes |
| No VBA / No Macros Needed | Yes |

---

## 🎥 Demo

Watch the full walkthrough here: [https://youtu.be/i-I9DmAVcW4](https://youtu.be/i-I9DmAVcW4)

---

## Author

Built for finance and accounting teams that need fast, accurate, and audit-ready reconciliations without leaving Excel.