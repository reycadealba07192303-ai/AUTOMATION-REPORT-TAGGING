import pandas as pd
import json

input_file = r"c:\Users\reyca\New folder\files\Daily_Remark_Report (2).xlsx"

try:
    cols = list(pd.read_excel(input_file, nrows=0).columns)
    print("INPUT COLUMNS:")
    print(json.dumps(cols, indent=2))
except Exception as e:
    print(f"Error: {str(e)}")
