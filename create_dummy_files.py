import pandas as pd

df1 = pd.DataFrame({
    'Account Number': ['A1','A2','A3','A4'],
    'Remarks': ['Hello','System Auto Update x','Broadcast test','Updates When case'],
    'Status': ['Active','BP','SMS Sent','Email Sent'],
    'Date': ['2026-03-19','2026-03-18','2026-03-17','2026-03-16'],
    'Agent ID': ['AG1','AG2','AG3','AG4']
})

df2 = pd.DataFrame({
    'Account Number': ['A1','A2','A3'],
    'Status': ['SMS','Bulk SMS','Email Sent'],
    'Remarks': ['R1','R2','R3']
})

df3 = pd.DataFrame({
    'Account Number': ['',''],
    'Remarks': ['',''],
    'Status': ['',''],
    'Agent ID': ['',''],
    'Date': ['','']
})

for name, df in [('downloaded.xlsx', df1), ('daily_report.xlsx', df2), ('template.xlsx', df3)]:
    df.to_excel(name, index=False)
    print('created', name)
