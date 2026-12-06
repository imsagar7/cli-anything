"""Annual + quarterly time series of Sales, EBITDA (Operating Profit) and Net Profit for each company."""
import csv, json, re, sys, time
from bs4 import BeautifulSoup
import screener_sector as scrape

WANT = {"Sales": ["Sales", "Revenue"], "EBITDA": ["Operating Profit", "Financing Profit"],
        "Net Profit": ["Net Profit"]}

def clean(s):
    return re.sub(r"\s+", " ", s or "").replace("(S)", "").strip()

def table(soup, sec_id):
    sec = soup.find("section", id=sec_id)
    tbl = sec.find("table") if sec else None
    if not tbl: return {}
    hdr = [clean(th.get_text(" ", strip=True)) for th in tbl.find("thead").find_all("th")][1:]
    rows = {}
    for tr in tbl.find("tbody").find_all("tr"):
        tds = tr.find_all("td")
        if tds:
            rows[clean(tds[0].get_text(" ", strip=True)).rstrip("+ ").strip()] = [td.get_text(strip=True) for td in tds[1:]]
    out = {}
    for metric, labels in WANT.items():
        vals = next((rows[l] for l in labels if l in rows), None)
        if vals:
            out[metric] = {h: scrape.num(v) for h, v in zip(hdr, vals)}
    return out

def main(src, out_json):
    cos = list(csv.DictReader(open(src)))
    data = {}
    for i, c in enumerate(cos, 1):
        suffix = "consolidated/" if c["basis"] != "Standalone" else ""
        try:
            html = scrape.get(f"{scrape.BASE}/company/{c['code']}/{suffix}")
            soup = BeautifulSoup(html or "", "html.parser")
            data[c["code"]] = {"name": c["name"], "sub_industry": c["sub_industry"], "basis": c["basis"] or "Consolidated",
                               "annual": table(soup, "profit-loss"), "quarterly": table(soup, "quarters")}
        except Exception as e:
            print(f"ERR {c['code']}: {e}", flush=True)
        if i % 25 == 0: print(f"{i}/{len(cos)}", flush=True)
        time.sleep(1.0)
    json.dump(data, open(out_json, "w"))
    print("TS DONE", flush=True)

if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
