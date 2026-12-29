import pandas as pd
import json

filepath = '台新Richart卡_與_國泰CUBE卡_合併查詢表.xlsx'
xls = pd.ExcelFile(filepath)
print("Sheet names:", xls.sheet_names)

for sheet in xls.sheet_names:
    print(f"\n--- Sheet: {sheet} ---")
    df = pd.read_excel(filepath, sheet_name=sheet)
    print(df.info())
    print(df.head(20).to_string())