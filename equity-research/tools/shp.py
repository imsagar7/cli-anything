import re, glob, os, sys
from datetime import datetime
T = sys.argv[1]
rows = []
for f in glob.glob(os.path.join(T, '*Shar*Pattern*')):
    m = re.search(r'(\d{1,2})[-.](\d{1,2})[-.](\d{2,4})', os.path.basename(f))
    d, mo, y = m.groups(); y = int(y) + (2000 if len(y) == 2 else 0)
    dt = datetime(y, int(mo), int(d))
    t = re.sub(r'\s+', ' ', open(f).read())
    tt = t.replace('|', ' ')
    p = re.search(r'\(A\)[^()]{0,60}?(\d{1,3}) (\d{8}) \d{8}', tt)
    pub = re.search(r'\(B\) Public (\d{4,6}) (\d{7,8})', tt)
    tot = re.search(r'Total (\d{4,6}) (31357850|\d{8})', tt)
    pledge = re.search(r"pledge[^?]*\?\s*\|?\s*(Yes|No)", tt, re.I)
    lock = re.search(r'locked-in\?\s*\|?\s*(Yes|No)', tt, re.I)
    rows.append((dt, p and p.group(1), p and int(p.group(2)), pub and pub.group(1), pub and int(pub.group(2)),
                 tot and int(tot.group(2)), pledge and pledge.group(1), lock and lock.group(1), os.path.basename(f)))
for r in sorted(rows):
    dt, pn, ps, un, us, tot, pl, lk, fn = r
    pct = f'{100*ps/tot:.2f}' if ps and tot else '?'
    print(f'{dt:%Y-%m-%d} prom_n={pn} prom_sh={ps} prom%={pct} pub_n={un} pub_sh={us} total={tot} pledge={pl} lockin={lk}')
