import pandas as pd  # type: ignore
import json
import sys

files = [
    r"c:\Users\reyca\New folder\files\Daily_Remark_Report (2).xlsx",
    r"c:\Users\reyca\New folder\files\HOME CREDIT RESULT TAGGING TEMPLATE FINAL_1.xlsx",
    r"c:\Users\reyca\New folder\files\CHECKING IF AGENT CODE IS NA template.xlsx",
    r"c:\Users\reyca\New folder\files\20260319_spm_and_associates_DAILYTAGGING.xlsx"
]

schemas = {}
for file in files:
    try:
        # Read the first few rows to get columns
        df = pd.read_excel(file, nrows=0)
        schemas[file.split("\\")[-1]] = list(df.columns)
    except Exception as e:
        schemas[file.split("\\")[-1]] = [f"Error: {str(e)}"]

print(json.dumps(schemas, indent=2))
