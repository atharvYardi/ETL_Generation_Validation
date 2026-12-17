from pathlib import Path

import openpyxl

H = Path(__file__).parent.parent
bp = openpyxl.load_workbook(H / "Aff Implementation Tool - MRI Boston Post.xlsm", data_only=True, keep_vba=True)
rp = openpyxl.load_workbook(H / "Aff Implementation Tool_RealPage.xlsm", data_only=True, keep_vba=True)
for name in ["ETL_ResTenants", "ETL_ResRoommates", "ETL_ResLeaseCharges", "ETL_FinDeposits", "ETL_ResUnitTypeDetails"]:
    a, b = bp[name], rp[name]
    cols = max(a.max_column, b.max_column)
    print("==", name)
    for c in range(1, cols + 1):
        h = a.cell(2, c).value or b.cell(2, c).value
        fa, fb = a.cell(3, c).number_format, b.cell(3, c).number_format
        if fa != fb:
            print(f"  col {c} {h!r}: bp={fa!r} rp={fb!r}")
