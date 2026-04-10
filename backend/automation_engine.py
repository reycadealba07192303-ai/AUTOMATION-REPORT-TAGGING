import pandas as pd  # type: ignore
import io
import datetime
import zipfile
import re
from pathlib import Path

def load_collector_agent_map():
    candidate_paths = [
        Path("CHECKING IF AGENT CODE IS NA template.xlsx"),
        Path("files") / "CHECKING IF AGENT CODE IS NA template.xlsx"
    ]
    for path in candidate_paths:
        if path.exists():
            try:
                df = pd.read_excel(path, sheet_name="FINAL", dtype=str)
            except Exception:
                continue
            if 'FINAL TAGGING' in df.columns and 'NEW TAGGING REPORT' in df.columns:
                mapping = {}
                for _, row in df[['FINAL TAGGING', 'NEW TAGGING REPORT']].dropna(how='any').iterrows():
                    collector_name = str(row['FINAL TAGGING']).strip()
                    agent_id = str(row['NEW TAGGING REPORT']).strip()
                    if collector_name and agent_id:
                        mapping[collector_name.upper()] = agent_id
                if mapping:
                    return mapping
    return {}

COLLECTOR_AGENT_MAP = load_collector_agent_map()

def clean_and_split(df):
    """
    Cleans raw Volare data and splits into PTP and SMS datasets based on exact user workflow.
    """
    # 1. Filter Remarks
    if 'Remark' in df.columns:
        df = df[~df['Remark'].fillna('').str.contains('System Auto Update', case=False, na=False)]
        df = df[~df['Remark'].fillna('').str.contains('Updates When', case=False, na=False)]

    # 2. Filter Status
    if 'Status' in df.columns:
        # Delete Broadcast
        df = df[~df['Status'].fillna('').str.startswith('Broadcast', na=False)]

    ptp_exclusions = ['BP', 'SMS', 'Bulk SMS', 'Email Sent']
    sms_inclusions = ['SMS', 'Bulk SMS', 'SMS Sent']

    ptp_df = df.copy()
    sms_df = df.copy()

    if 'Status' in df.columns:
        # 3. Create PTP Dataset
        ptp_df = ptp_df[~ptp_df['Status'].isin(ptp_exclusions)]
        # 4. Create SMS Dataset
        sms_df = sms_df[sms_df['Status'].isin(sms_inclusions)]

    return ptp_df, sms_df

def resolve_duplicates(ptp_df):
    """
    Resolves duplicates for PTP purely based on priority rules:
    - Retain Settlement Accepted and PTP
    - Retain LATEST if Message Left or RTP
    - Delete others
    """
    if 'Account No.' not in ptp_df.columns:
        return ptp_df

    def priority(status):
        s = str(status).strip().lower()
        if s in ['settlement accepted', 'ptp']: return 1
        if s in ['message left', 'rtp']: return 2
        return 3

    ptp_df = ptp_df.copy()
    ptp_df['_prio'] = ptp_df['Status'].apply(priority)

    if 'Date' in ptp_df.columns:
        # Try finding a datetime for sorting
        ptp_df['_date'] = pd.to_datetime(ptp_df['Date'], errors='coerce')
    else:
        ptp_df['_date'] = pd.Timestamp(0)

    # Sort so top priorities (1) and latest dates come first
    ptp_df = ptp_df.sort_values(by=['_prio', '_date'], ascending=[True, False])

    # Drop duplicates keeping the first one (which is highest priority / latest)
    deduped = ptp_df.drop_duplicates(subset=['Account No.'], keep='first').copy()

    deduped = deduped.drop(columns=['_prio', '_date'])
    return deduped

def process_sms_matches(sms_df, final_account_numbers):
    """
    Finds unique SMS records that are NOT in the final PTP dataset.
    """
    if 'Account No.' not in sms_df.columns:
        return sms_df

    # Remove duplicates from SMS
    sms_df = sms_df.drop_duplicates(subset=['Account No.'], keep='first').copy()
    
    # Filter out SMS that already exist in PTP
    unique_sms = sms_df[~sms_df['Account No.'].isin(final_account_numbers)].copy()
    return unique_sms

def map_to_final_template(combined_df):
    """
    Maps our cleaned/deduped dataset into the exact Bank Submission Template columns:
    """
    columns = [
        "Contract Number (contract_id)", "Visit Result (result)", 
        "Visited Address (address_visited_type)", "Visited Address Detail (address_visited_detail)", 
        "Spoken To (rc3_relation)", "Spoken To-Name (rc1_name)", "Spoken To-Relationship (rc1_relation)", 
        "Spoken To-Contact Phone (rc1_phone)", "Spoken To-E-mail (spoken_contact)", 
        "PTP Date (ptp_date)", "Settlement / PTP Amount (ptp_amount)", "Collector", 
        "Visit_Date", "Notes", "New Found Number"
    ]
    
    out_df = pd.DataFrame(columns=columns)

    # Helper to extract spoken to name from remarks
    def extract_name_from_remarks(remark, relation):
        """Extract name from remarks or derive from relation, leave blank if truly unknown"""
        remark = str(remark).strip()
        relation = str(relation).strip()
        
        # Try to find name in remarks after common patterns
        if 'SPOKEN TO NAME:' in remark.upper():
            parts = remark.upper().split('SPOKEN TO NAME:')
            if len(parts) > 1:
                name_part = parts[1].split('/')[0].split('|')[0].strip()
                if name_part and name_part.upper() not in ['UNKNOWN', 'N/A', '']:
                    return name_part
        
        # Try to extract name from remarks - look for any capitalized words that might be names
        remark_lower = remark.lower()
        if 'spoken to:' in remark_lower or 'talked to:' in remark_lower or 'spoke to:' in remark_lower:
            # Extract what comes after these patterns
            for pattern in ['spoken to:', 'talked to:', 'spoke to:']:
                if pattern in remark_lower:
                    idx = remark_lower.index(pattern)
                    after = remark[idx + len(pattern):].strip()
                    # Get the first word or two (usually a name)
                    words = after.split()
                    if words and words[0].upper() not in ['UNKNOWN', 'N/A', 'YES', 'NO', 'MOTHER', 'FATHER']:
                        return words[0]
        
        # If no name in remarks, leave blank - don't force relation types
        return ""

    # Helper to normalize phone number to start with 09
    def normalize_phone(phone):
        """Normalize phone number to start with 09 instead of 63, clean concatenation errors"""
        phone = str(phone or '').strip()
        digits = ''.join(ch for ch in phone if ch.isdigit())
        if digits.startswith('63') and len(digits) >= 11:
            digits = '0' + digits[2:]
        if digits.startswith('9') and len(digits) == 10:
            digits = '0' + digits
        if digits.startswith('0') and len(digits) == 11:
            return digits
        if digits.startswith('09') and len(digits) == 11:
            return digits
        if len(digits) == 10 and digits.startswith('9'):
            return '0' + digits
        return digits

    # Helper to normalize visit result categories
    def normalize_visit_result(status, remark):
        status_text = str(status or '').strip().upper()
        remark_text = str(remark or '').strip().lower()
        if 'predictive' in remark_text:
            return 'CC - Unsuccessful'
        if 'EMAIL' in status_text:
            return 'EMAIL - Delivered'
        if 'BULK SMS' in status_text or status_text.startswith('SMS') or 'SMS' in status_text:
            return 'SMS - Delivered'
        if 'DO NOT CALL' in status_text and 'ALREADY PAID' in status_text:
            return 'CC - Already Paid'
        if 'MESSAGE LEFT' in status_text:
            return 'CC - Message Left'
        if 'FAKE CONTACT' in status_text:
            return 'CC - Fake Contact'
        if 'SETTLEMENT ACCEPTED' in status_text:
            return 'Settlement Accepted'
        if 'CC PARTIAL' in status_text or status_text.startswith('PTP'):
            return 'CC - PTP'
        if any(term in status_text for term in ['RNA', 'DROPPED', 'UNCONTACTABLE', 'KEEPS ON RINGING', 'OTHERS', 'NEGATIVE - CC UNSUCCESSFUL', 'UNSUCCESSFUL']):
            return 'CC - Unsuccessful'
        return status_text.title() if status_text else ''

    # Helper to build the structured Notes string requested by SPM
    def get_spm_data(row):
        remark = str(row.get('Remark', '')).strip()
        status_orig = str(row.get('Status', '')).strip()
        relation = str(row.get('Relation', '')).strip()
        spoken_to_name = extract_name_from_remarks(remark, relation)
        
        # If input Remark is already structured, use it and extract result from it
        if remark.upper().startswith("STATUS:"):
            # Extract status from STATUS:Code / CALL ...
            parts = remark.split('/')
            result = parts[0].replace("STATUS:", "").replace("status:", "").strip()
            return result, remark, spoken_to_name, relation
        
        # Otherwise, build it from the raw fields
        # Clean the "NEGATIVE - " and "POSITIVE - " prefix if present
        clean_status = status_orig.replace("NEGATIVE - ", "").replace("POSITIVE - ", "").strip()
        
        # Build notes with actual name if available
        name_part = f"SPOKEN TO NAME:{spoken_to_name}" if spoken_to_name else "SPOKEN TO NAME:"
        final_notes = f"STATUS:{clean_status} / CALL / SPOKEN TO:{relation} / {name_part} / SPOKEN TO RELATIONSHIP:{relation} / NOTES:{remark}"
        return clean_status, final_notes, spoken_to_name, relation

    # Pre-calculate SPM data
    spm_results = combined_df.apply(get_spm_data, axis=1)
    combined_df['__spm_result'] = [r[0] for r in spm_results]
    combined_df['__spm_notes'] = [r[1] for r in spm_results]
    combined_df['__spoken_to_name'] = [r[2] for r in spm_results]
    combined_df['__spoken_to_relation'] = [r[3] for r in spm_results]

    # Map the columns
    if 'Account No.' in combined_df.columns:
        out_df['Contract Number (contract_id)'] = combined_df['Account No.']
    
    # Apply visit result mapping and normalize category names
    out_df['Visit Result (result)'] = combined_df.apply(
        lambda row: normalize_visit_result(row.get('Status', ''), row.get('Remark', '')),
        axis=1
    )

    out_df['Spoken To (rc3_relation)'] = combined_df['__spoken_to_relation']
    out_df['Spoken To-Relationship (rc1_relation)'] = combined_df['__spoken_to_relation']
    
    # Use extracted spoken to name from remarks
    out_df['Spoken To-Name (rc1_name)'] = combined_df['__spoken_to_name']

    if 'PTP Date' in combined_df.columns:
        out_df['PTP Date (ptp_date)'] = pd.to_datetime(combined_df['PTP Date'], errors='coerce').dt.strftime('%m/%d/%Y')

    # Settlement amount: leave blank if 0
    if 'PTP Amount' in combined_df.columns:
        def format_settlement(x):
            try:
                if pd.isna(x) or x == '':
                    return ''
                val = float(str(x).replace(',', ''))
                return '' if val == 0 else x
            except:
                return '' if str(x).strip() in ['0', '0.00', ''] else x
        
        settlement_amounts = combined_df['PTP Amount'].copy().apply(format_settlement)
        out_df['Settlement / PTP Amount (ptp_amount)'] = settlement_amounts
    else:
        out_df['Settlement / PTP Amount (ptp_amount)'] = ''

    # Collector: extract only agent-id, not the full name
    if 'Collector' in combined_df.columns:
        collector_values = combined_df['Collector'].copy()
        def parse_collector_id(value):
            text = str(value or '').strip()
            if not text or text.lower() == 'nan':
                return ''
            mapped_value = COLLECTOR_AGENT_MAP.get(text.upper())
            if mapped_value:
                return mapped_value
            match = re.search(r"(\d{5,}-\d{2,})", text)
            if match:
                return match.group(1)
            return text
        collector_values = collector_values.apply(parse_collector_id)
        out_df['Collector'] = collector_values

    if 'Date' in combined_df.columns:
        out_df['Visit_Date'] = pd.to_datetime(combined_df['Date'], errors='coerce').dt.strftime('%m/%d/%Y')

    out_df['Notes'] = combined_df['__spm_notes']

    # Phone number: normalize to start with 09
    if 'Dialed Number' in combined_df.columns:
        phone_numbers = combined_df['Dialed Number'].copy()
        phone_numbers = phone_numbers.apply(normalize_phone)
        out_df['Spoken To-Contact Phone (rc1_phone)'] = phone_numbers
        out_df['New Found Number'] = phone_numbers
    
    # Clean up temporary columns
    temp_cols = [col for col in combined_df.columns if col.startswith('__')]
    combined_df.drop(columns=temp_cols, errors='ignore', inplace=True)

    return out_df

def run_automation(raw_bytes: bytes) -> bytes:
    """
    Main engine: Takes Excel bytes, runs all rules, and returns a ZIP file
    containing the requested output files.
    """
    df = pd.read_excel(io.BytesIO(raw_bytes), dtype=str)

    ptp_raw, sms_raw = clean_and_split(df)
    
    # 1. PTP Processing
    ptp_deduped = resolve_duplicates(ptp_raw)
    
    # 2. SMS Processing
    final_accounts = set(ptp_deduped['Account No.'].dropna().unique()) if 'Account No.' in ptp_deduped.columns else set()
    sms_unique = process_sms_matches(sms_raw, final_accounts)

    # Combine PTP and Unique SMS for the final submission template
    combined_for_banks = pd.concat([ptp_deduped, sms_unique], ignore_index=True)
    
    # Map to final format
    final_submit_df = map_to_final_template(combined_for_banks)

    # Write outputs to an in-memory ZIP file
    zip_buffer = io.BytesIO()
    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zip_file:
        
        # Helper to convert df to excel bytes
        def df_to_excel_bytes(data, resequence=False, rename_card=False):
            data = data.copy()
            if resequence and 'S.No' in data.columns:
                data['S.No'] = range(1, len(data) + 1)
            if rename_card and 'Card No.' in data.columns:
                data = data.rename(columns={'Card No.': 'CARD'})
            
            b = io.BytesIO()
            with pd.ExcelWriter(b, engine='openpyxl') as writer:
                data.to_excel(writer, index=False)
            return b.getvalue()

        date_str = datetime.datetime.now().strftime("%m.%d.%Y")
        
        # PTP output matches input columns exactly
        zip_file.writestr(f"Daily_Remark_Report_{date_str} PTP.xlsx", df_to_excel_bytes(ptp_deduped, resequence=True))
        
        # SMS output matches target: Card No. renamed to CARD
        zip_file.writestr(f"Daily_Remark_Report_{date_str} SMS.xlsx", df_to_excel_bytes(sms_unique, resequence=True, rename_card=True))
        
        zip_file.writestr("Result_Tagging_Submit.xlsx", df_to_excel_bytes(final_submit_df))
        
    return zip_buffer.getvalue()
