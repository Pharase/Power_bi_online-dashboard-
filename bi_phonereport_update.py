"""Update the Power BI phone-report workbook with the latest phone report and payment transactions.

Usage:
    python bi_phonereport_update.py [main.xlsx] [payment.xlsx]
Without arguments, file pickers open. The newest "report_*bi.xlsx" in REPORT_DIR is added to the main file.
Settings in .env next to this script (see .env.example): REPORT_DIR, LEGACY_COLUMN_PREFIX.

The main workbook gets three sheets for the dashboard:
    Sheet1              phone-report rows (deduplicated)
    Sheet2              one row per account per contact day, with paid / not paid
    transaction_record  payment transactions split into year / month / day
"""
import glob
import os
import sys

import pandas as pd

HERE = os.path.dirname(os.path.abspath(__file__))
FINAL_COLS = [
    'map_debtor', 'oareport_resultcode_id', 'map_result',
    'oareport_reportdate', 'project_portname', 'oareport_ppdate',
    'oareport_pddate', 'oareport_followupdate', 'created_at',
    'AQ_date', 'start_date', 'end_date', 'map_oa', 'fix_date',
]


def load_env(path=os.path.join(HERE, '.env')):
    """Read KEY=VALUE lines from .env into the environment (no extra package needed)."""
    if os.path.exists(path):
        with open(path, encoding='utf-8') as f:
            for line in f:
                if '=' in line and not line.lstrip().startswith('#'):
                    key, value = line.strip().split('=', 1)
                    os.environ.setdefault(key.strip(), value.strip())


def normalize_columns(df, prefix=None):
    """Rename source headers that carry the old system prefix, e.g. <prefix>oareport_x -> oareport_x, <prefix>_code -> account_code."""
    prefix = (prefix if prefix is not None else os.getenv('LEGACY_COLUMN_PREFIX', '')).lower()
    if not prefix:
        return df

    def rename(col):
        name = str(col)
        if not name.lower().startswith(prefix):
            return name
        rest = name[len(prefix):].lstrip('_')
        if rest.lower().startswith('code'):
            return 'account_' + rest.lower()
        return 'account_id' if rest.lower() == 'id' else rest

    return df.rename(columns=rename)


def pick_file(arg_index, title):
    if len(sys.argv) > arg_index:
        return sys.argv[arg_index]
    from tkinter import Tk, filedialog
    Tk().withdraw()
    path = filedialog.askopenfilename(title=title, filetypes=[('Excel files', '*.xlsx *.xls')])
    if not path:
        sys.exit('No file selected.')
    return path


def latest_report(directory, pattern='report_*bi.xlsx'):
    files = glob.glob(os.path.join(directory, pattern))
    return max(files, key=os.path.getmtime) if files else None


def build_phone_rows(report_df):
    """Map the raw phone report to FINAL_COLS and add the per-day key."""
    df = report_df.copy()
    # The raw export has the debtor and the collection agency in fixed positions.
    df = df.rename(columns={df.columns[20]: 'map_debtor', df.columns[26]: 'map_oa'})
    for col in FINAL_COLS:
        if col not in df.columns:
            df[col] = ''
    df = df[FINAL_COLS].copy()
    fix = pd.to_datetime(df['fix_date'], errors='coerce')
    # Int64 keeps "2025" instead of "2025.0" when some dates are missing, so the keys match the payment file
    df['year'], df['month'], df['day'] = (fix.dt.year.astype('Int64'), fix.dt.month.astype('Int64'), fix.dt.day.astype('Int64'))
    df['unique'] = df['map_debtor'].astype(str) + '-' + df['year'].astype(str) + '-' + df['month'].astype(str) + '-' + df['day'].astype(str)
    return df


def build_contact_days(combined_df):
    """One row per account per contact day, with how many contact days that account had in the month."""
    info = pd.DataFrame({'A': sorted(combined_df['unique'].dropna().unique())})
    # split from the right so an account code containing '-' stays whole
    info[['B', 'D', 'E', 'F']] = info['A'].str.rsplit('-', n=3, expand=True)
    oa = combined_df.drop_duplicates(subset='unique')[['unique', 'map_oa']]
    info = info.merge(oa, how='left', left_on='A', right_on='unique').rename(columns={'map_oa': 'C'}).drop(columns=['unique'])
    info['G'] = info['B'] + '-' + info['D'] + '-' + info['E']
    info['H'] = info['G'].map(info['G'].value_counts())
    info = info[['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H']]
    info.columns = ['map_debtor', 'account_code', 'OA', 'year', 'month', 'day', 'uniqe_text', 'working_day_per_month']
    return info


def build_transactions(pay_df):
    """Payment transactions keyed by account and month."""
    key = 'account_code' if 'account_code' in pay_df.columns else 'idcode'
    pay_date = pd.to_datetime(pay_df['Pay_Date'], errors='coerce')
    tx = pd.DataFrame({
        'account_code': pay_df[key],
        'code': pay_df['code'],
        'TR_date': pay_df['TR_Date'] if 'TR_Date' in pay_df.columns else pay_df['TR_date'],
        'Pay_Date': pay_date,
        'year': pay_date.dt.year.astype('Int64').astype(str),
        'month': pay_date.dt.month.astype('Int64').astype(str),
        'day': pay_date.dt.day.astype('Int64').astype(str),
    })
    tx['uniqe_text'] = tx['account_code'].astype(str) + '-' + tx['year'] + '-' + tx['month']
    return tx


def main():
    load_env()
    main_report = pick_file(1, 'Select the main Power BI workbook')
    main_df = normalize_columns(pd.read_excel(main_report, sheet_name='Sheet1'))

    report_path = latest_report(os.path.join(HERE, os.getenv('REPORT_DIR', os.path.join('data', 'report'))))
    if report_path:
        print(f'Adding latest phone report: {os.path.basename(report_path)}')
        new_df = build_phone_rows(normalize_columns(pd.read_excel(report_path, sheet_name='Sheet1')))
        combined_df = pd.concat([main_df, new_df], ignore_index=True)
        combined_df = combined_df.drop_duplicates(subset=FINAL_COLS, keep='last').reset_index(drop=True)
    else:
        print('No new phone report found in REPORT_DIR; refreshing summaries only.')
        combined_df = main_df

    summary_info = build_contact_days(combined_df)

    pay_path = pick_file(2, 'Select the payment transaction file')
    transaction_df = build_transactions(normalize_columns(pd.read_excel(pay_path, sheet_name='transaction_record', dtype=str)))

    # Paid / not paid per account-month, and the payment code when paid
    # (both uniqe_text keys are account-year-month)
    paid_keys = set(transaction_df['uniqe_text'])
    summary_info['payment'] = summary_info['uniqe_text'].map(lambda k: 'paid' if k in paid_keys else 'not paid')
    code_lookup = transaction_df.drop_duplicates('uniqe_text').set_index('uniqe_text')['code']
    summary_info['Code'] = [code_lookup.get(k) if p == 'paid' else '-' for k, p in zip(summary_info['uniqe_text'], summary_info['payment'])]

    with pd.ExcelWriter(main_report, engine='openpyxl') as writer:
        combined_df.to_excel(writer, sheet_name='Sheet1', index=False)
        summary_info.to_excel(writer, sheet_name='Sheet2', index=False)
        transaction_df.to_excel(writer, sheet_name='transaction_record', index=False)
    print(f'Updated and saved back to: {main_report}')


if __name__ == '__main__':
    main()
