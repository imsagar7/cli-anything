import json, re, time, sys
from bs4 import BeautifulSoup
import screener_sector as scrape
from screener_timeseries import clean
# Usage: screener_peers.py OUT.json CODE[:standalone] CODE ...   (consolidated by default)
PEERS = {a.split(":")[0]: ("" if a.endswith(":standalone") else "consolidated/") for a in sys.argv[2:]}
def tbl(soup, sid):
    sec = soup.find("section", id=sid); t = sec.find("table") if sec else None
    if not t: return [], {}
    hdr = [clean(th.get_text(" ", strip=True)) for th in t.find("thead").find_all("th")][1:]
    rows = {}
    for tr in t.find("tbody").find_all("tr"):
        tds = tr.find_all("td")
        if tds: rows[clean(tds[0].get_text(" ", strip=True)).rstrip("+ ").strip()] = [scrape.num(td.get_text(strip=True)) for td in tds[1:]]
    return hdr, rows
out = {}
for code, suf in PEERS.items():
    html = scrape.get(f"{scrape.BASE}/company/{code}/{suf}")
    soup = BeautifulSoup(html, "html.parser")
    wid = re.search(r'data-company-id="(\d+)"', html).group(1)
    name = soup.find("h1").get_text(strip=True)
    d = {"name": name}
    for sid in ["profit-loss", "quarters", "balance-sheet", "ratios"]:
        h, r = tbl(soup, sid); d[sid] = {"hdr": h, "rows": r}
    sched = {}
    for sec, par in [("profit-loss","Expenses"),("quarters","Expenses")]:
        s = scrape.get(f"{scrape.BASE}/api/company/{wid}/schedules/?parent={par}&section={sec}" + ("&consolidated=" if suf else ""))
        try: sched[sec] = json.loads(s)
        except Exception: sched[sec] = None
        time.sleep(1)
    d["sched"] = sched
    d["top"] = {li.select_one(".name").get_text(strip=True): li.select_one(".value").get_text(" ", strip=True) for li in soup.select("#top-ratios li")}
    out[code] = d; print(code, name, list(d["profit-loss"]["rows"])[:6], {k:(list(v)[:5] if v else None) for k,v in sched.items()}, flush=True)
    time.sleep(1.5)
json.dump(out, open(sys.argv[1],"w"))
