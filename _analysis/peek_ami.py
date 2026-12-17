import sys, openpyxl
p = sys.argv[1]
wb = openpyxl.load_workbook(p, data_only=True, read_only=True)
print(wb.sheetnames)
for name in wb.sheetnames:
    if 'AMI' in name or 'Building' in name or 'Property Control' in name:
        ws = wb[name]
        print('=====', name, ws.max_row, ws.max_column)
        for i, row in enumerate(ws.iter_rows(min_row=1, max_row=6, values_only=True), 1):
            print(i, [c for c in row[:25]])
