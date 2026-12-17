import sys, openpyxl
wb = openpyxl.load_workbook(sys.argv[1], data_only=True, read_only=True)
print(wb.sheetnames)
ws = wb[wb.sheetnames[0]]
print(ws.max_row, ws.max_column)
for i, row in enumerate(ws.iter_rows(min_row=1, max_row=int(sys.argv[2]) if len(sys.argv) > 2 else 8, values_only=True), 1):
    print(i, [c for c in row[:60]])
if len(sys.argv) > 3:
    wc = wb['Property Control']
    for i, row in enumerate(wc.iter_rows(min_row=1, max_row=5, values_only=True), 1):
        print('PC', i, row[:4])
