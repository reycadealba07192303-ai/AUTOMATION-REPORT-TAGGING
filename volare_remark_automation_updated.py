"""Volare Daily Remark Report + Result Tagging Automation

Usage:
  python volare_remark_automation.py --downloaded downloaded.xlsx --report daily_report.xlsx --template template.xlsx --outdir output

This script follows your steps to:
  1. Parse exported remark file from Volare.
  2. Apply filters and cleanups (System Auto Update, Updates When, Broadcast, Status exclusions).
  3. Produce two outputs: PTP (remark-based) and SMS report.
  4. Populate final tagging template from PTP and SMS.

Requirements:
  pip install pandas openpyxl

Note: This script is a best-effort automation of your text step list. Manual review is still required for your business logic (duplicate resolution, settlement rules, final checks).
"""

import argparse
import os
import pandas as pd


def load_excel(file_path, sheet_name=0):
    return pd.read_excel(file_path, sheet_name=sheet_name, dtype=str)


def save_excel(df, file_path, sheet_name='Sheet1', index=False):
    os.makedirs(os.path.dirname(file_path), exist_ok=True)
    df.to_excel(file_path, sheet_name=sheet_name, index=index)


def clean_downloaded(df):
    if 'Remarks' in df.columns:
        df = df[~df['Remarks'].fillna('').str.contains('System Auto Update', case=False, na=False)]
        df = df[~df['Remarks'].fillna('').str.contains('Updates When', case=False, na=False)]
        df = df[~df['Remarks'].fillna('').str.startswith('Broadcast', na=False)]

    if 'Status' in df.columns:
        df = df[~df['Status'].fillna('').str.startswith('Broadcast', na=False)]
        df = df[~df['Status'].isin(['BP', 'Email Sent'])]

    return df.copy()


def classify_datasets(df):
    sms_status = ['SMS', 'Bulk SMS', 'SMS Sent']
    if 'Status' in df.columns:
        sms_df = df[df['Status'].isin(sms_status)].copy()
        ptp_df = df[~df['Status'].isin(sms_status)].copy()
    else:
        sms_df = df.iloc[0:0].copy()
        ptp_df = df.copy()
    return ptp_df, sms_df


def transform_data(df):
    if 'Account Number' in df.columns:
        df['Account Number'] = pd.to_numeric(df['Account Number'], errors='coerce')
    if 'Date' in df.columns:
        df['Date'] = pd.to_datetime(df['Date'], errors='coerce').dt.strftime('%m/%d/%Y')
    return df


def generate_agent_id(row):
    if 'Agent ID' in row and pd.notna(row.get('Agent ID')) and str(row.get('Agent ID')).strip() != '':
        return row['Agent ID']
    if 'Agent Name' in row and pd.notna(row.get('Agent Name')) and str(row.get('Agent Name')).strip() != '':
        return str(row['Agent Name']).strip().upper().replace(' ', '_')
    if 'Account Number' in row and pd.notna(row.get('Account Number')):
        return f"AUTOID-{int(row['Account Number'])}" if str(row['Account Number']).replace('.','',1).isdigit() else f"AUTOID-{row['Account Number']}"
    return 'AUTOID-UNKNOWN'


def apply_tagging_engine(ptp_df, template_df):
    result = template_df.copy()

    for col in ['Account Number', 'Remarks', 'Status', 'Agent ID', 'Date']:
        if col in ptp_df.columns and col in result.columns:
            result[col] = ptp_df[col].values[:len(result)]

    if 'S.No' in result.columns:
        result['S.No'] = range(1, len(result) + 1)

    if 'Agent ID' in result.columns:
        if 'Agent ID' in ptp_df.columns:
            fallback = ptp_df['Agent ID'].fillna('').replace('', None).apply(lambda v: None)
        else:
            fallback = ptp_df.apply(generate_agent_id, axis=1)
        result['Agent ID'] = ptp_df.apply(generate_agent_id, axis=1).values[:len(result)]

    if 'Date' in result.columns and 'Date' in ptp_df.columns:
        result['Date'] = pd.to_datetime(ptp_df['Date'], errors='coerce').dt.strftime('%m/%d/%Y').values[:len(result)]

    return result


def detect_duplicates(df):
    if 'Account Number' not in df.columns:
        return df.copy(), pd.DataFrame([])

    df_working = df.copy()
    keep_higher = ['Settlement Accepted', 'PTP']
    keep_secondary = ['Message Left', 'RTP']

    keep_rows = []
    drop_rows = []

    for _, group in df_working.groupby('Account Number', dropna=False):
        if len(group) == 1:
            keep_rows.append(group)
            continue

        if 'Status' in group.columns and (group['Status'] == 'Delete').all():
            drop_rows.append(group)
            continue

        high = group[group['Status'].isin(keep_higher)] if 'Status' in group.columns else group.iloc[0:0]
        if not high.empty:
            keep_rows.append(high)
            drop_rows.append(group.drop(high.index))
            continue

        sec = group[group['Status'].isin(keep_secondary)] if 'Status' in group.columns else group.iloc[0:0]
        if not sec.empty:
            if 'Date' in sec.columns:
                sec = sec.copy()
                sec['Date_ts'] = pd.to_datetime(sec['Date'], errors='coerce')
                chosen = sec.sort_values('Date_ts', ascending=False).head(1)
            else:
                chosen = sec.head(1)
            keep_rows.append(chosen)
            drop_rows.append(group.drop(chosen.index))
            continue

        chosen = group.head(1)
        keep_rows.append(chosen)
        drop_rows.append(group.drop(chosen.index))

    kept = pd.concat(keep_rows, ignore_index=True) if keep_rows else df_working.iloc[0:0].copy()
    dropped = pd.concat(drop_rows, ignore_index=True) if drop_rows else df_working.iloc[0:0].copy()
    return kept, dropped


def validate_data(df):
    issues = []
    if 'Account Number' not in df.columns or df['Account Number'].isna().any():
        issues.append('Missing Account Number: some rows are blank or invalid')
    if 'Agent ID' not in df.columns or df['Agent ID'].isna().any():
        issues.append('Missing Agent ID: some rows have blank agent IDs')

    for col in ['Status', 'Remarks']:
        if col in df.columns and df[col].isna().any():
            issues.append(f'Blank critical field: {col}')

    return issues


def sms_matching(ptp_df, sms_df):
    if 'Account Number' not in ptp_df.columns or 'Account Number' not in sms_df.columns:
        return ptp_df.copy(), sms_df.copy()

    matched = sms_df[sms_df['Account Number'].isin(ptp_df['Account Number'])].copy()
    unmatched = sms_df[~sms_df['Account Number'].isin(ptp_df['Account Number'])].copy()
    return matched, unmatched


def main(args):
    print('Loading downloaded remark file:', args.downloaded)
    df_raw = load_excel(args.downloaded)

    df_clean = clean_downloaded(df_raw)
    df_clean = transform_data(df_clean)

    ptp_df, sms_df = classify_datasets(df_clean)

    ptp_df, dropped_dupes = detect_duplicates(ptp_df)

    sms_matched, sms_unmatched = sms_matching(ptp_df, sms_df)

    validate_issues = validate_data(ptp_df)
    if validate_issues:
        print('Validation issues found:')
        for issue in validate_issues:
            print(' -', issue)

    template_df = load_excel(args.template) if args.template else pd.DataFrame([])
    final_df = apply_tagging_engine(ptp_df, template_df) if not template_df.empty else ptp_df.copy()

    ptp_output = os.path.join(args.outdir, 'DailyRemark_PTP.xlsx')
    sms_output = os.path.join(args.outdir, 'DailyRemark_SMS.xlsx')
    final_output = os.path.join(args.outdir, 'Result_Tagging_Final.xlsx')

    print('Saving PTP file:', ptp_output)
    save_excel(ptp_df, ptp_output)
    print('Saving SMS file:', sms_output)
    save_excel(sms_unmatched, sms_output)
    print('Saving final tagging file:', final_output)
    save_excel(final_df, final_output)

    print('Done. Summary:')
    print(' - Raw rows:', len(df_raw))
    print(' - Cleaned rows:', len(df_clean))
    print(' - PTP rows:', len(ptp_df))
    print(' - SMS to process rows:', len(sms_df))
    print(' - SMS unmatched rows:', len(sms_unmatched))
    print(' - Duplicates removed rows:', len(dropped_dupes))


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description='Volare Remark Tagging Automation')
    parser.add_argument('--downloaded', required=True, help='Downloaded file from Remarks extraction')
    parser.add_argument('--report', required=False, default=None, help='Daily Remark Report file, optional')
    parser.add_argument('--template', required=False, default=None, help='Result Tagging template file')
    parser.add_argument('--outdir', required=False, default='output', help='Output directory')
    args = parser.parse_args()

    main(args)
