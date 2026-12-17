"""Compact diff (blank lines removed, case-insensitive on code) of a VBA module: Boston vs RealPage. Usage: python diff_c.py Module.bas.vba.txt [context]"""
import difflib
import sys
from pathlib import Path

H = Path(__file__).parent
n = sys.argv[1]
ctx = int(sys.argv[2]) if len(sys.argv) > 2 else 2
a = (H / "vba-c" / n).read_text(encoding="utf-8").splitlines()
b = (H / "vba-realpage-c" / n).read_text(encoding="utf-8").splitlines()
norm = lambda ls: [l.replace(".Exists(", ".exists(").replace("Cleanup", "CleanUp") for l in ls]
print("\n".join(difflib.unified_diff(norm(a), norm(b), "boston", "realpage", n=ctx, lineterm="")))
