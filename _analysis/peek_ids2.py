import sys, openpyxl
wb = openpyxl.load_workbook(sys.argv[1], data_only=True, read_only=True)
ws = wb[wb.sheetnames[0]]
rows = [r[:8] for r in ws.iter_rows(min_row=4, max_row=400, values_only=True) if r[0] is not None]
print(len(rows), rows[0], rows[-1])
hits = [r for r in rows if '20000017' in str(r[0]) or 'ullerton' in str(r[1])]
print(hits)
print([r for r in rows if str(r[0]).startswith('2')][:5])
