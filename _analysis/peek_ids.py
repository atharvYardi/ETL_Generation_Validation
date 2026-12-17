import sys, openpyxl, collections
wb = openpyxl.load_workbook(sys.argv[1], data_only=True, read_only=True)
b = wb['Building Info']
print('Building Info IDs:', [(r[1], type(r[1]).__name__, r[3], r[4], r[5]) for r in b.iter_rows(min_row=3, max_row=20, values_only=True)])
a = wb['AMI & Unit Type Mapping']
c = collections.Counter()
for r in a.iter_rows(min_row=2, max_row=60, values_only=True):
    c[(r[1], type(r[1]).__name__)] += 1
print('AMI bldg ids:', dict(c))
