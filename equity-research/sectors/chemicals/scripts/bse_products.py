"""Pull each company's latest annual report from BSE and keep only the product-disclosure text.

Steps
1. Load BSE's active-scrip list and map each Screener code (BSE number or NSE symbol) to a BSE scrip code.
2. For each company: list its annual reports on BSE, download the latest PDF into ardl/,
   keep the pages that describe products (BRSR 'products/services sold' + NIC table,
   'principal business activities', MD&A business overview), then delete the PDF.
Output: ar_text.json  {code: {bse, name, year, pdf, pages:{n:text}, status}}
Resumable: companies already in ar_text.json are skipped.
"""
import json, os, re, sys, time
import requests
import fitz  # pymupdf

HERE = os.path.dirname(os.path.abspath(__file__))
DL = os.path.join(HERE, "ardl")
os.makedirs(DL, exist_ok=True)
OUT = os.path.join(HERE, "ar_text.json")
UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36"
API = {"Referer": "https://www.bseindia.com/", "Accept": "application/json"}
MAX_BYTES = 80 * 1024 * 1024

s = requests.Session()
s.headers.update({"User-Agent": UA, "Accept-Language": "en-US,en;q=0.9"})


def warm():
    s.get("https://www.bseindia.com/", timeout=30)


def get(url, **kw):
    for i in range(4):
        try:
            r = s.get(url, timeout=60, **kw)
            if r.status_code in (403, 429) or r.status_code >= 500:
                time.sleep(5 * (i + 1)); warm(); continue
            return r
        except requests.RequestException:
            time.sleep(5 * (i + 1))
    return None


def norm(n):
    n = (n or "").lower().replace("&", " and ")
    n = re.sub(r"\b(ltd|limited|the|india|industries|inds|chemicals?|chem|corp(oration)?|co|company)\b", " ", n)
    return re.sub(r"[^a-z0-9]", "", n)


# ---------------- 1. scrip map ----------------
warm()
ts = json.load(open(os.path.join(HERE, "ts.json")))
r = get("https://api.bseindia.com/BseIndiaAPI/api/ListofScripData/w?Group=&Scripcode=&industry=&segment=Equity&status=Active", headers=API)
scrips = r.json() if r is not None and r.ok else []
json.dump(scrips, open(os.path.join(HERE, "bse_scrips.json"), "w"))
print("scrips", len(scrips), flush=True)
by_id = {str(x.get("scrip_id", "")).upper(): x for x in scrips}
by_cd = {str(x.get("SCRIP_CD", "")): x for x in scrips}
by_name = {}
for x in scrips:
    by_name.setdefault(norm(x.get("Scrip_Name") or x.get("Issuer_Name")), x)

KEY = re.compile(r"products?\s*/\s*services\s+sold|details\s+of\s+business\s+activit|principal\s+business\s+activit|"
                 r"nic\s+code|description\s+of\s+main\s+activity|description\s+of\s+business\s+activit", re.I)
MDA = re.compile(r"management\s+discussion\s+and\s+analysis|management'?s\s+discussion", re.I)
OVR = re.compile(r"business\s+overview|company\s+overview|about\s+the\s+company|about\s+us|nature\s+of\s+business|"
                 r"product\s+portfolio|our\s+products|segment(al)?\s+(review|performance)|business\s+segments?", re.I)


def extract(path):
    doc = fitz.open(path)
    keep = {}
    mda_seen = 0
    for i, pg in enumerate(doc):
        t = pg.get_text()
        if not t.strip():
            continue
        if KEY.search(t):
            keep[i + 1] = t
        elif OVR.search(t) and sum(1 for k in keep if k not in ("_",)) < 25 and len([k for k in keep]) < 25:
            keep.setdefault(i + 1, t)
        if MDA.search(t) and mda_seen < 3:
            keep.setdefault(i + 1, t); mda_seen += 1
    n = doc.page_count
    doc.close()
    # cap: KEY pages always kept; others trimmed to the first 10
    key_pages = {k: v for k, v in keep.items() if KEY.search(v)}
    other = [k for k in sorted(keep) if k not in key_pages][:10]
    res = dict(key_pages); res.update({k: keep[k] for k in other})
    return {str(k): res[k][:6000] for k in sorted(res)}, n


out = json.load(open(OUT)) if os.path.exists(OUT) else {}
for code, v in ts.items():
    if code in out and out[code].get("status") in ("ok", "no_reports", "unmapped", "no_text"):
        continue
    name = v["name"]
    rec = {"name": name, "sub": v.get("sub_industry")}
    x = by_cd.get(code) or by_id.get(code.upper()) or by_name.get(norm(name))
    if not x:
        rec["status"] = "unmapped"; out[code] = rec; json.dump(out, open(OUT, "w")); print(code, "unmapped", flush=True); continue
    bse = str(x["SCRIP_CD"]); rec["bse"] = bse; rec["bse_name"] = x.get("Scrip_Name")
    r = get(f"https://api.bseindia.com/BseIndiaAPI/api/AnnualReport_New/w?scripcode={bse}", headers=API)
    try:
        tbl = r.json().get("Table", []) if r is not None else []
    except ValueError:
        tbl = []
    tbl = [t for t in tbl if t.get("PDFDownload")]
    if not tbl:
        rec["status"] = "no_reports"; out[code] = rec; json.dump(out, open(OUT, "w")); print(code, "no reports", flush=True); continue
    tbl.sort(key=lambda t: int(re.sub(r"\D", "", str(t.get("Year"))) or 0), reverse=True)
    pages, npg = {}, 0
    for t in tbl[:2]:  # latest; fall back to previous year if latest is a scan with no text
        url = t["PDFDownload"]
        f = os.path.join(DL, f"{bse}.pdf")
        try:
            with get(url, stream=True) as resp:
                if resp is None or not resp.ok:
                    continue
                size = 0
                with open(f, "wb") as fh:
                    for chunk in resp.iter_content(1 << 16):
                        size += len(chunk)
                        if size > MAX_BYTES:
                            break
                        fh.write(chunk)
            pages, npg = extract(f)
        except Exception as e:
            rec["error"] = str(e)[:200]
        finally:
            if os.path.exists(f):
                os.remove(f)
        rec["year"] = t.get("Year"); rec["pdf"] = url
        if pages:
            break
    rec["pages"] = pages; rec["page_count"] = npg
    rec["status"] = "ok" if pages else "no_text"
    out[code] = rec
    json.dump(out, open(OUT, "w"))
    print(code, rec["status"], rec.get("year"), len(pages), flush=True)
    time.sleep(1.0)

c = {}
for v in out.values():
    c[v["status"]] = c.get(v["status"], 0) + 1
print("DONE", c, flush=True)
