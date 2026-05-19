# Propel Medicare — Commission Reconciliation Tool

![Python](https://img.shields.io/badge/python-3.9%2B-blue)
![Dependencies](https://img.shields.io/badge/deps-pandas%20%7C%20pdfplumber%20%7C%20openpyxl-lightgrey)

A command-line tool that automates the reconciliation of Medicare carrier commission statements against an internal enrollment ledger and bank deposits. Built as a take-home assignment for Propel.

---

## The Problem

Medicare insurance brokers receive commission payments from multiple carriers (Humana, Aetna, UnitedHealthcare) every month. Each carrier delivers statements in a different format — CSVs, multi-section PDFs, two-line-block PDFs. Manually matching every line item against the internal enrollment ledger, catching amount mismatches, identifying missing payments, handling chargebacks, and verifying that statement totals match actual bank deposits is slow and error-prone at scale.

---

## Solution

This tool ingests all three carrier statement formats plus the enrollment ledger, runs a full reconciliation, and produces a finance-ready, color-coded Excel workbook — all in a single command.

```
python reconcile.py
```

### What it does end-to-end

1. Detects and parses Humana (CSV), Aetna (PDF), and UHC (PDF) statement files from `./input/`
2. Loads the enrollment ledger and bank deposit records from the same folder
3. Matches every carrier payment line to the corresponding ledger entry by member ID
4. Flags discrepancies: amount mismatches, missing payments, unknown members, chargebacks
5. Reconciles each carrier's statement total against its bank deposit
6. Writes a timestamped, styled Excel report to `./output/`

---

## Features

- **Multi-carrier parsing** — handles three distinct statement formats without any manual pre-processing
- **Chargeback classification** — automatically categorizes adjustments as `PRORATED`, `UNRESOLVABLE`, or `REVIEW` and adjusts statement totals before deposit matching
- **Cent-level precision** — flags any variance above $0.01; escalates issues above $5.00
- **Deposit reconciliation** — verifies that each carrier's net statement total matches the bank deposit on file
- **Finance-ready Excel output** — four-sheet workbook with color coding, frozen headers, auto-width columns, and a timestamp in the filename
- **Actionable flags** — every flagged record carries a specific recommended action, not just a status code

---

## Architecture

### Data flow

```
./input/
  ├── enrollment_ledger_*.xlsx    ← two sheets: "Enrollment Ledger" + "bank deposits"
  ├── humana_commission_*.csv
  ├── aetna_commission_*.pdf
  └── uhc_commission_*.pdf
          │
          ▼
  Carrier-specific parsers
  (normalize to a common record schema)
          │
          ▼
  Reconciliation engine
  (match to ledger, resolve chargebacks, flag discrepancies)
          │
          ▼
  Deposit reconciler
  (net statement total vs. bank deposit per carrier)
          │
          ▼
./output/reconciliation_report_YYYYMMDD_HHMMSS.xlsx
```

### Carrier parsers

| Carrier | Format | Notes |
|---------|--------|-------|
| **Humana** | CSV | Clean column-based layout; parsed directly with pandas |
| **Aetna** | PDF (3 sections) | New enrollments section has reversed column order in renewals block |
| **UHC** | PDF (2 formats) | New enrollments use 2-line blocks; renewals use single-line rows |

---

## Setup

**Requirements:** Python 3.9+

```bash
pip install -r requirements.txt
```

Dependencies: `pdfplumber>=0.11`, `pandas>=2.0`, `openpyxl>=3.1`

---

## Usage

1. Drop your carrier statement files and enrollment ledger into `./input/`
2. Run the script:

```bash
python reconcile.py
```

3. Open the timestamped report in `./output/`

The script prints a console summary on completion:

```
Reconciliation complete.
  Total records : 142
  Matched       : 128
  Discrepancies : 14
  Report written: ./output/reconciliation_report_20260506_115109.xlsx
```

### Sample data

The `./input/` folder contains synthetic sample files (January 2024) so you can run the tool immediately without needing real carrier statements.

---

## Input file naming conventions

The script uses glob patterns to auto-detect files — no configuration required.

| File | Pattern |
|------|---------|
| Enrollment ledger | `*ledger*.xlsx` |
| Humana statement | `humana_commission_*.csv` |
| Aetna statement | `aetna_commission_*.pdf` |
| UHC statement | `uhc_commission_*.pdf` |

---

## Output: Excel report sheets

| Sheet | Contents |
|-------|---------|
| **Summary** | Key metrics: total records, match rate, discrepancy count, chargeback count |
| **Full Reconciliation** | Every record with expected vs. received amounts and status flag |
| **Discrepancy Log** | Filtered view of flagged records only, with recommended actions |
| **Carrier Deposit Summary** | Per-carrier: statement total, bank deposit, variance, and match status |

---

## Status flags reference

| Flag | Meaning | Recommended action |
|------|---------|-------------------|
| `MATCH` | Amount matches ledger exactly | No action |
| `AMOUNT_MISMATCH` | Payment received but amount differs | Review variance; escalate to carrier if > $5 |
| `MISSING_PAYMENT` | Ledger shows expected payment; nothing received | Confirm enrollment processing; follow up within 30 days |
| `NOT_IN_LEDGER` | Payment received for a member not in the ledger | Verify enrollment exists internally (likely a data-entry gap) |
| `CHARGEBACK_PRORATED` | Adjustment recorded; net commission calculated | Update ledger to reflect net commission amount |
| `CHARGEBACK_UNRESOLVABLE` | Chargeback present but original amount is missing | Do NOT post; contact carrier for clarification |
| `CHARGEBACK_REVIEW` | Adjustment amount could not be parsed | Manual review required |
| `DEPOSIT_MISMATCH` | Carrier statement total ≠ bank deposit | Investigate before closing the period |

---

## Project files

```
propel_commission_reconciler/
├── reconcile.py          # Main script (~770 lines)
├── requirements.txt      # Python dependencies
├── DESIGN.pdf            # Take-home problem specification
├── WALKTHROUGH.pdf       # Solution walkthrough and design decisions
├── input/                # Drop carrier files here (sample data included)
└── output/               # Generated reports land here (git-ignored)
```
