import openpyxl, sys
sys.stdout.reconfigure(encoding="utf-8")
wb = openpyxl.load_workbook("자료/원가_물류비.xlsx")
for ws in wb.worksheets:
    print("=== 시트:", ws.title, ws.dimensions)
    for row in ws.iter_rows():
        for c in row:
            if c.value is not None:
                print(c.coordinate, repr(c.value))
