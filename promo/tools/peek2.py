import openpyxl
wb=openpyxl.load_workbook("../../walmart/input/FL 3250-WN CORE DENIM SHORT - 10105330 - EPIC DESIGNERS LTD 10 27 2026 Final.xlsx",data_only=True,read_only=True)
ws=wb["Store Summary"]
for i,r in enumerate(ws.iter_rows(min_row=11,max_row=40,values_only=True),11):
    print(i,[ (str(c)[:14] if c is not None else '') for c in r[6:33]])
