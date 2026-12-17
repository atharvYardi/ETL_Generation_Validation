"""Compare row 1-2 (title + headers) and number formats of every ETL_* sheet between the two workbooks."""
from pathlib import Path

import openpyxl

H = Path(__file__).parent.parent
bp = openpyxl.load_workbook(H / "Aff Implementation Tool - MRI Boston Post.xlsm", data_only=True, keep_vba=True)
rp = openpyxl.load_workbook(H / "Aff Implementation Tool_RealPage.xlsm", data_only=True, keep_vba=True)


def head(ws):
    cols = ws.max_column
    out = []
    for r in (1, 2):
        out.append([(ws.cell(r, c).value if ws.cell(r, c).value is not None else "") for c in range(1, cols + 1)])
    return out


def fmts(ws):
    # number format of row 3 per column (what the macro writes into)
    return {c: ws.cell(3, c).number_format for c in range(1, ws.max_column + 1) if ws.cell(3, c).number_format != "General"}


for name in rp.sheetnames:
    if not name.startswith("ETL_"):
        continue
    if name not in bp.sheetnames:
        print(f"{name}: only in RealPage")
        continue
    hb, hr = head(bp[name]), head(rp[name])
    same = hb == hr
    print(f"{name}: headers {'SAME' if same else 'DIFFERENT'}  cols bp={bp[name].max_column} rp={rp[name].max_column}  fmt3 {'same' if fmts(bp[name]) == fmts(rp[name]) else 'DIFF'}")
    if not same:
        for r in (0, 1):
            for i, (a, b) in enumerate(zip(hb[r] + [""] * 99, hr[r] + [""] * 99)):
                if a != b:
                    print(f"   row{r + 1} col{i + 1}: bp={a!r} rp={b!r}")
for name in bp.sheetnames:
    if name.startswith("ETL_") and name not in rp.sheetnames:
        print(f"{name}: only in Boston Post")
