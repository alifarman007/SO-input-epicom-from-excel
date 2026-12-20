import openpyxl,sys
for f in sys.argv[1:]:
    wb=openpyxl.load_workbook(f,data_only=True,read_only=True)
    for ws in wb:
        print("##",ws.title,ws.max_row,ws.max_column)
        for i,r in enumerate(ws.iter_rows(min_row=1,max_row=14,max_col=22,values_only=True)):
            print(i+1,[c for c in r])
