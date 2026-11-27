# Power BI phone-report dashboard update

Python pre-processing for a Power BI dashboard that tracks collection calls and payments.
It merges the newest phone-report export into the dashboard workbook, builds one row per account per
contact day, and marks each account-month as **paid** or **not paid** from the payment transactions.

## Setup

```bash
pip install pandas openpyxl
cp .env.example .env    # set REPORT_DIR and, if your exports prefix column names, LEGACY_COLUMN_PREFIX
```

## Run

```bash
python bi_phonereport_update.py [main.xlsx] [payment.xlsx]
```

Without arguments, file pickers open. `update.bat` runs it on Windows.
`Phone_report_dataset_update-sample.xlsx` is **synthetic** sample data with the same sheets and columns
as the real workbook (`Sheet1`, `Sheet2`, `transaction_record`).
