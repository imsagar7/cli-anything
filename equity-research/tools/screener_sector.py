"""Scrape EBITDA (Operating Profit) and EBITDA margin (OPM %) for chemical companies on screener.in."""
import csv, re, sys, time
import requests
from bs4 import BeautifulSoup

BASE = "https://www.screener.in"
H = {"User-Agent": "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 Chrome/120 Safari/537.36"}
S = requests.Session(); S.headers.update(H)

SUBS = {
    "IN010101001": "Commodity Chemicals", "IN010101002": "Specialty Chemicals",
    "IN010101003": "Carbon Black", "IN010101004": "Dyes And Pigments",
    "IN010101005": "Explosives", "IN010101006": "Petrochemicals",
    "IN010101007": "Printing Inks", "IN010101008": "Trading - Chemicals",
    "IN010101009": "Industrial Gases",
    "IN010102001": "Fertilizers", "IN010102002": "Pesticides & Agrochemicals",
}

def get(url, tries=4):
    for i in range(tries):
        r = S.get(url, timeout=30)
        if r.status_code == 200:
            return r.text
        if r.status_code == 404:
            return None
        time.sleep(5 * (i + 1))
    return None

def num(s):
    s = (s or "").strip().replace(",", "").replace("%", "")
    try: return float(s)
    except ValueError: return None

def list_companies():
    out = {}
    for code, name in SUBS.items():
        url = f"{BASE}/market/IN01/{code[:6]}/{code[:8]}/{code}/"
        page = 1
        while True:
            html = get(f"{url}?page={page}")
            if not html: break
            soup = BeautifulSoup(html, "html.parser")
            links = [a for a in soup.select("table a[href^='/company/']")]
            new = 0
            for a in links:
                m = re.match(r"/company/([^/]+)/", a["href"])
                if m and m.group(1) not in out:
                    out[m.group(1)] = (a.get_text(strip=True), name); new += 1
            if not new: break
            page += 1
            time.sleep(1)
        print(f"{name}: total so far {len(out)}", file=sys.stderr)
    return out

def parse_pl(html):
    soup = BeautifulSoup(html, "html.parser")
    sec = soup.find("section", id="profit-loss")
    if not sec: return None
    tbl = sec.find("table")
    if not tbl: return None
    hdr = [th.get_text(strip=True) for th in tbl.find("thead").find_all("th")][1:]
    rows = {}
    for tr in tbl.find("tbody").find_all("tr"):
        tds = tr.find_all("td")
        if not tds: continue
        label = re.sub(r"[\s+]+$", "", tds[0].get_text(" ", strip=True)).strip()
        rows[label] = [td.get_text(strip=True) for td in tds[1:]]
    mc = None
    for li in soup.select("#top-ratios li"):
        if "Market Cap" in li.get_text():
            mc = num(li.select_one(".number").get_text())
    return hdr, rows, mc

def _year(h):
    m = re.search(r"(\d{4})", h or ""); return int(m.group(1)) if m else 0

def metrics(code):
    cands = []
    for suffix, basis in (("consolidated/", "Consolidated"), ("", "Standalone")):
        r = _metrics_one(code, suffix, basis)
        if r: cands.append(r)
    if not cands: return None
    # prefer: has TTM, then most recent FY, then consolidated (listed first)
    return max(cands, key=lambda r: (r["ebitda_ttm_cr"] is not None, _year(r["latest_fy"])))

def _metrics_one(code, suffix, basis):
    for suffix, basis in ((suffix, basis),):
        html = get(f"{BASE}/company/{code}/{suffix}")
        if not html: continue
        p = parse_pl(html)
        if not p: continue
        hdr, rows, mc = p
        op = rows.get("Operating Profit") or rows.get("Financing Profit")
        sales = rows.get("Sales") or rows.get("Revenue")
        opm = rows.get("OPM %") or rows.get("Financing Margin %")
        if not op or all(num(x) is None for x in op): continue
        def at(lst, idx):
            return num(lst[idx]) if lst and -len(lst) <= idx < len(lst) else None
        ttm = hdr[-1].startswith("TTM")
        fy_idx = -2 if ttm else -1
        res = dict(basis=basis, market_cap_cr=mc,
                   latest_fy=hdr[fy_idx] if len(hdr) >= abs(fy_idx) else "",
                   sales_fy_cr=at(sales, fy_idx), ebitda_fy_cr=at(op, fy_idx), ebitda_margin_fy_pct=at(opm, fy_idx),
                   sales_ttm_cr=at(sales, -1) if ttm else None, ebitda_ttm_cr=at(op, -1) if ttm else None,
                   ebitda_margin_ttm_pct=at(opm, -1) if ttm else None)
        # 3-yr average margin over last 3 FYs
        vals = [at(opm, fy_idx - k) for k in range(3)]
        vals = [v for v in vals if v is not None]
        res["ebitda_margin_3y_avg_pct"] = round(sum(vals) / len(vals), 1) if vals else None
        for k in ("fy", "ttm"):
            sl, eb = res[f"sales_{k}_cr"], res[f"ebitda_{k}_cr"]
            if sl and sl > 0 and eb is not None:
                res[f"ebitda_margin_{k}_pct"] = round(100 * eb / sl, 1)
        if mc and res["ebitda_ttm_cr"]:
            res["mcap_to_ebitda_ttm"] = round(mc / res["ebitda_ttm_cr"], 1) if res["ebitda_ttm_cr"] > 0 else None
        return res
    return None

def main(out_csv):
    cos = list_companies()
    fields = ["code", "name", "sub_industry", "basis", "market_cap_cr", "latest_fy", "sales_fy_cr", "ebitda_fy_cr",
              "ebitda_margin_fy_pct", "sales_ttm_cr", "ebitda_ttm_cr", "ebitda_margin_ttm_pct",
              "ebitda_margin_3y_avg_pct", "mcap_to_ebitda_ttm", "url"]
    with open(out_csv, "w", newline="") as f:
        w = csv.DictWriter(f, fieldnames=fields); w.writeheader()
        for i, (code, (name, sub)) in enumerate(cos.items(), 1):
            try:
                m = metrics(code) or {}
            except Exception as e:
                print(f"ERR {code}: {e}", file=sys.stderr); m = {}
            w.writerow({"code": code, "name": name, "sub_industry": sub, "url": f"{BASE}/company/{code}/", **m})
            f.flush()
            if i % 20 == 0: print(f"{i}/{len(cos)}", file=sys.stderr)
            time.sleep(1.2)

if __name__ == "__main__":
    main(sys.argv[1])
