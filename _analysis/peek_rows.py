import sys
import pandas as pd
path = sys.argv[1]
n = int(sys.argv[2]) if len(sys.argv) > 2 else 14
x = pd.read_excel(path, sheet_name=None, header=None)
for name, df in list(x.items())[:2]:
    print('=====', name, df.shape)
    for i in range(min(n, len(df))):
        vals = [str(v)[:22] for v in df.iloc[i].tolist()[:12] if str(v) != 'nan']
        print(i + 1, vals)
