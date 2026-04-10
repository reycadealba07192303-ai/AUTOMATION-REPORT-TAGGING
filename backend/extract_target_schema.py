import pandas as pd
import json

target_files = [
    r"c:\Users\reyca\New folder\files\PTP AND SMS FILE\Daily_Remark_Report_03.19.2026 PTP.xlsx",
    r"c:\Users\reyca\New folder\files\PTP AND SMS FILE\Daily_Remark_Report_03.19.2026 SMS.xlsx"
]

target_schemas = {}
for file in target_files:
    try:
        df = pd.read_excel(file, nrows=0)
        target_schemas[file.split("\\")[-1]] = list(df.columns)
    except Exception as e:
        target_schemas[file.split("\\")[-1]] = [f"Error: {str(e)}"]

print(json.dumps(target_schemas, indent=2))
