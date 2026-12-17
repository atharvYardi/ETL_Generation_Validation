"""Dump every non-empty cell (address: value) of the given sheets of a workbook. Usage: python dump_sheets.py rp|bp Sheet1 [Sheet2 ...]"""
import sys
from pathlib import Path

import openpyxl

H = Path(__file__).parent.parent
FILES = {"rp": H / "Aff Implementation Tool_RealPage.xlsm", "bp": H / "Aff Implementation Tool - MRI Boston Post.xlsm"}
wb = openpyxl.load_workbook(FILES[sys.argv[1]], data_only=True, keep_vba=True)
for name in sys.argv[2:]:
    ws = wb[name]
    print(f"===== {name} ({ws.max_row}x{ws.max_column}) merged={[str(m) for m in ws.merged_cells.ranges][:30]}")
    for row in ws.iter_rows():
        for c in row:
            if c.value not in (None, ""):
                print(f"{c.coordinate}: {str(c.value)[:200]!r}")
