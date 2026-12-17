import sys, difflib, re
a = open(r'vba-c/' + sys.argv[1] + '.bas.vba.txt', encoding='utf-8', errors='replace').read().splitlines()
b = open(r'vba-realpage-c/' + sys.argv[1] + '.bas.vba.txt', encoding='utf-8', errors='replace').read().splitlines()
norm = lambda L: [re.sub(r'^\s*\d+\|', '', re.sub(r'\s+', ' ', x)).strip() for x in L if x.strip() and not x.strip().startswith("'")]
for l in difflib.unified_diff(norm(a), norm(b), 'boston', 'realpage', lineterm='', n=0):
    print(l)
