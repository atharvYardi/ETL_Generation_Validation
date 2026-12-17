"""Extract every VBA module and an inventory of every sheet from the ETL workbook (read-only)."""
import json
from pathlib import Path

import openpyxl
from oletools.olevba import VBA_Parser

HERE = Path(__file__).parent
SRC = HERE.parent / "Aff Implementation Tool - MRI Boston Post.xlsm"
VBA_OUT = HERE / "vba"
VBA_OUT.mkdir(exist_ok=True)

# ---- VBA ----
vb = VBA_Parser(str(SRC))
modules = []
for _fn, stream_path, module_name, code in vb.extract_macros():
    safe = (module_name or stream_path).replace("/", "_")
    (VBA_OUT / f"{safe}.vba.txt").write_text(code or "", encoding="utf-8", errors="replace")
    modules.append({"module": module_name, "stream": stream_path, "lines": len((code or "").splitlines())})
vb.close()
(HERE / "vba-modules.json").write_text(json.dumps(modules, indent=2), encoding="utf-8")
print("VBA modules:", len(modules))

# ---- Sheets ----
wb_v = openpyxl.load_workbook(SRC, data_only=True, keep_vba=True)
wb_f = openpyxl.load_workbook(SRC, data_only=False, keep_vba=True)
inventory = {"defined_names": {}, "sheets": {}}
for n, dn in wb_f.defined_names.items():
    inventory["defined_names"][n] = dn.attr_text

for name in wb_f.sheetnames:
    wf, wv = wb_f[name], wb_v[name]
    formulas = []
    for row in wf.iter_rows():
        for c in row:
            if c.data_type == "f" or (isinstance(c.value, str) and c.value.startswith("=")):
                formulas.append({"cell": c.coordinate, "formula": str(c.value)[:400]})
    head = []
    for r in range(1, min(wv.max_row, 14) + 1):
        for col in range(1, min(wv.max_column, 60) + 1):
            v = wv.cell(r, col).value
            if v not in (None, ""):
                head.append({"r": r, "c": col, "v": str(v)[:160]})
    inventory["sheets"][name] = {
        "state": wf.sheet_state,
        "max_row": wf.max_row,
        "max_col": wf.max_column,
        "formula_count": len(formulas),
        "formulas_first": formulas[:40],
        "head_cells": head[:400],
        "data_validations": len(wf.data_validations.dataValidation) if wf.data_validations else 0,
    }
(HERE / "sheet-inventory.json").write_text(json.dumps(inventory, indent=1), encoding="utf-8")
print("Sheets:", len(inventory["sheets"]))
for n, s in inventory["sheets"].items():
    print(f"{n:32s} {s['state']:8s} rows={s['max_row']:>7} cols={s['max_col']:>4} formulas={s['formula_count']}")
