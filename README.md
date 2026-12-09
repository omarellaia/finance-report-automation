# Finance report automation

**Messy monthly exports in, a finished Excel report out, in one command.**

![Before and after](docs/preview.png)

A small business exports three files every month: a bank statement, its sales invoices and its supplier bills. Turning them into a report usually means a day of copying, matching and formatting by hand. This script does it in under a second.

## What it does

1. **Cleans the bank export.** It reads the bank's own format: French dates and amounts (`1 234,50`), separate debit and credit columns, free-text descriptions.
2. **Reconciles every bank line** against the books:
   - receipts are matched to invoices by the reference in the transfer description;
   - payments are matched to bills by amount and date (bill date + 5 days at most).
3. **Flags what doesn't match**, the part an accountant actually cares about:
   - a short payment: *INV-1008 paid 150 less than invoiced*;
   - a duplicate direct debit;
   - bank fees that were never recorded;
   - receipts with no invoice reference;
   - unpaid invoices, with days outstanding, in red after 30 days.
4. **Builds a monthly P&L and cash position.**
5. **Writes a formatted workbook** with four tabs: Summary, P&L, Bank reconciliation and Unpaid invoices.
   - Totals, gross profit and margins are **live Excel formulas**, not pasted values, so the client can keep editing.
   - The charts are native Excel charts that update with the sheet.

## Run it

```bash
pip install -r requirements.txt
python3 generate_sample_data.py   # creates input/ (fictional company, 3 months)
python3 build_report.py           # writes output/monthly_report.xlsx
python3 -m pytest -q              # 5 tests
```

To run it on other files: `python3 build_report.py path/to/input path/to/report.xlsx`.

## The sample data

Atlas Coffee Roasters is fictional. `generate_sample_data.py` creates three months of activity: 56 invoices, 30 bills and 81 bank lines. It plants the problems real books have: a short payment, a duplicate charge, unrecorded bank fees and a forgotten invoice. The report finds all of them.

## Adapting it to a client

Each client's files differ, but the work is always the same. Map their columns in `load_bank` and `load_books`, adjust the matching rules in `reconcile`, and change the P&L categories at the top of `build_report.py`. The same pipeline can read from the QuickBooks, Xero or Stripe APIs instead of CSV files, run on a schedule, and email the report.

Built with Python, pandas and openpyxl.
