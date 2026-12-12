"""Pull PCBL from Screener.in: standalone + consolidated P&L, quarters, balance sheet, cash flow, ratios,
shareholding (quarterly + yearly), expense breakdown (annual + quarterly) and top ratios.
Usage: python3 fetch_screener.py OUT.json"""
import json, os, re, sys, time
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "..", "tools"))
from bs4 import BeautifulSoup
import screener_sector as scrape
from screener_timeseries import clean

def tbl(t):
    if t is None: return {"hdr": [], "rows": {}}
    hdr = [clean(th.get_text(" ", strip=True)) for th in t.find("thead").find_all("th")][1:]
    rows = {}
    for tr in t.find("tbody").find_all("tr"):
        tds = tr.find_all("td")
        if tds: rows[clean(tds[0].get_text(" ", strip=True)).rstrip("+ ").strip()] = [scrape.num(td.get_text(strip=True)) for td in tds[1:]]
    return {"hdr": hdr, "rows": rows}

out = {}
for basis, suf in [("standalone", ""), ("consolidated", "consolidated/")]:
    html = scrape.get(f"{scrape.BASE}/company/PCBL/{suf}")
    soup = BeautifulSoup(html, "html.parser")
    wid = re.search(r'data-company-id="(\d+)"', html).group(1)
    d = {"name": soup.find("h1").get_text(strip=True), "company_id": wid}
    for sid in ["profit-loss", "quarters", "balance-sheet", "cash-flow", "ratios"]:
        sec = soup.find("section", id=sid); d[sid] = tbl(sec.find("table") if sec else None)
    sh = soup.find("section", id="shareholding")
    d["shareholding"] = {}
    if sh:
        for div in sh.find_all("div", id=True):
            t = div.find("table")
            if t: d["shareholding"][div["id"]] = tbl(t)
    d["top"] = {li.select_one(".name").get_text(strip=True): li.select_one(".value").get_text(" ", strip=True) for li in soup.select("#top-ratios li")}
    sched = {}
    for sec, pars in [("profit-loss", ["Sales", "Expenses", "Other Income", "Net Profit"]), ("quarters", ["Sales", "Expenses", "Other Income", "Net Profit"]),
                      ("balance-sheet", ["Borrowings", "Other Liabilities", "Fixed Assets", "Other Assets"]),
                      ("cash-flow", ["Cash from Operating Activity", "Cash from Investing Activity", "Cash from Financing Activity"])]:
        for par in pars:
            s = scrape.get(f"{scrape.BASE}/api/company/{wid}/schedules/?parent={par.replace(' ', '+')}&section={sec}" + ("&consolidated=" if suf else ""))
            try: sched[f"{sec}|{par}"] = json.loads(s)
            except Exception: sched[f"{sec}|{par}"] = None
            time.sleep(1)
    d["sched"] = sched
    out[basis] = d
    print(basis, d["name"], d["top"], {k: list(v)[:4] if v else None for k, v in sched.items()}, flush=True)
    time.sleep(2)
json.dump(out, open(sys.argv[1], "w"), indent=0)
