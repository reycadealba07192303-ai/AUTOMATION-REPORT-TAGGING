import pandas as pd
import json

ptp_file = r"c:\Users\reyca\New folder\files\PTP AND SMS FILE\Daily_Remark_Report_03.19.2026 PTP.xlsx"
sms_file = r"c:\Users\reyca\New folder\files\PTP AND SMS FILE\Daily_Remark_Report_03.19.2026 SMS.xlsx"

try:
    ptp_cols = list(pd.read_excel(ptp_file, nrows=0).columns)
    sms_cols = list(pd.read_excel(sms_file, nrows=0).columns)
    
    print("PTP COLUMNS:")
    print(json.dumps(ptp_cols, indent=2))
    print("\nSMS COLUMNS:")
    print(json.dumps(sms_cols, indent=2))
except Exception as e:
    print(f"Error: {str(e)}")
