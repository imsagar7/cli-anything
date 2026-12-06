"""Usage: pages.py FILE regex [before after]  -> print pages matching regex (plus neighbours)."""
import re, sys
f, pat = sys.argv[1], sys.argv[2]
b = int(sys.argv[3]) if len(sys.argv) > 3 else 0
a = int(sys.argv[4]) if len(sys.argv) > 4 else 0
t = open(f).read()
parts = re.split(r'=== PAGE (\d+) ===', t)
pg = {int(parts[i]): parts[i+1] for i in range(1, len(parts), 2)}
hits = [n for n in sorted(pg) if re.search(pat, pg[n], re.I)]
show = sorted({m for n in hits for m in range(n-b, n+a+1) if m in pg})
print("matching pages:", hits)
for n in show:
    txt = "\n".join(l.rstrip() for l in pg[n].split("\n") if l.strip())
    print(f"\n######## PAGE {n}\n{txt}")
