import sys, openpyxl
wb = openpyxl.load_workbook(sys.argv[1], data_only=True, read_only=True)
for name in sys.argv[2:]:
    ws = wb[name]
    print('=====', name, ws.max_row, ws.max_column)
    for i, row in enumerate(ws.iter_rows(min_row=1, max_row=40, values_only=True), 1):
        vals = [str(c)[:50] for c in row[:8] if c is not None]
        if vals: print(i, vals)
