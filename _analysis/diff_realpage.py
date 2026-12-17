"""Line-level diff of each VBA module: MRI Boston Post vs RealPage. Usage: python diff_realpage.py [module-file-name]"""
import difflib
import sys
from pathlib import Path

HERE = Path(__file__).parent
A, B = HERE / "vba", HERE / "vba-realpage"


def lines(p: Path):
    return [l.rstrip() for l in p.read_text(encoding="utf-8", errors="replace").splitlines()]


names = sys.argv[1:] or sorted(p.name for p in B.iterdir())
for n in names:
    pa, pb = A / n, B / n
    if not pb.exists():
        continue
    if not pa.exists():
        print(f"{n}: NEW in RealPage ({len(lines(pb))} lines)")
        continue
    la, lb = lines(pa), lines(pb)
    if la == lb:
        if len(sys.argv) > 1:
            print(f"{n}: identical")
        continue
    diff = list(difflib.unified_diff(la, lb, "boston", "realpage", n=1, lineterm=""))
    changed = sum(1 for d in diff if (d.startswith("+") or d.startswith("-")) and not d.startswith(("+++", "---")))
    if len(sys.argv) > 1:
        print("\n".join(diff))
    else:
        print(f"{n}: {changed} changed lines")
