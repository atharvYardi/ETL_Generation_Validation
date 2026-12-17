"""Print the headers (numbered) and formats of ETL templates. Usage: python show_template.py ETL_ResRoommates [...]"""
import re
import sys
from pathlib import Path

src = (Path(__file__).parent.parent / "etl-generation-tool/src/app/core/etl/etl-templates.generated.ts").read_text(encoding="utf8")
for name in sys.argv[1:]:
    i = src.index('"sheet": "%s"' % name)
    j = src.find('"sheet"', i + 10)
    block = src[i : j if j > 0 else len(src)]
    headers = re.findall(r'^\s{6}"([^"]*)",?$', block, re.M)
    print("=====", name)
    for n, h in enumerate(headers, 1):
        print(n, repr(h))
    print(block[block.index('"formats"'):])
