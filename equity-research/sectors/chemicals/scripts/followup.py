"""Second pass for companies still without a category.

A) 36 'Unverified' companies: download the latest AND the previous year's annual report
   (BSE, or NSE for NSE-only companies) and search EVERY page for product sentences and
   product/turnover tables, instead of only selected pages.
B) 2 scanned reports (Narmada Gelatine on BSE, Agro Phos India on NSE): OCR with tesseract
   (first 80 pages) and run the same search.
PDFs are deleted after reading. Output: followup.json {code: {reports: [{year, pdf, ocr, tables, sentences}]}}
Resumable.
"""
import json, os, re, subprocess, tempfile, time
import requests
import fitz

HERE = os.path.dirname(os.path.abspath(__file__))
DL = os.path.join(HERE, "ardl2"); os.makedirs(DL, exist_ok=True)
OUT = os.path.join(HERE, "followup.json")
UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36"
s = requests.Session(); s.headers.update({"User-Agent": UA, "Accept-Language": "en-US,en;q=0.9"})
BSE_API = {"Referer": "https://www.bseindia.com/", "Accept": "application/json"}
NSE_API = {"Referer": "https://www.nseindia.com/", "Accept": "application/json, text/plain, */*"}
MAX_BYTES = 80 * 1024 * 1024
OCR_PAGES = 80


def get(url, **kw):
    for i in range(4):
        try:
            r = s.get(url, timeout=90, **kw)
            if r.status_code in (401, 403, 429) or r.status_code >= 500:
                time.sleep(5 * (i + 1)); continue
            return r
        except requests.RequestException:
            time.sleep(5 * (i + 1))
    return None


TABLE = re.compile(r"(products?\s*/\s*services?\s+sold|principal\s+business\s+activit|details\s+of\s+business\s+activit|"
                   r"name\s+and\s+description\s+of\s+main\s+products)", re.I)
SENT = re.compile(r"[^.]{0,160}\b(manufactur\w*|produc(es|ing|tion of|ts? (like|such as|namely|include|are|is))|engaged in|"
                  r"deal(s|ing)? in|trading (of|in)|portfolio|capacity of|installed capacity|segment)\b[^.]{10,260}\.", re.I)
JUNK = re.compile(r"(policy|committee|director|auditor|remuneration|shareholder|dividend|CSR|employee|whistle|insider|"
                  r"independent|compliance|maternity|harassment|depreciation|Ind AS|inventor|earning per|EPS|"
                  r"accounting|tax|lease|borrowing|impairment|fair value|provision|contingent|related part|loan)", re.I)


def search(texts):
    tables, sents = [], []
    for t in texts:
        t = re.sub(r"\s+", " ", t)
        for m in TABLE.finditer(t):
            tables.append(t[m.start():m.start() + 600])
        for m in SENT.finditer(t):
            x = m.group(0).strip()
            if not JUNK.search(x) and x not in sents:
                sents.append(x)
    return tables[:4], sents[:40]


def page_texts(path, ocr):
    doc = fitz.open(path); out = []
    for i, pg in enumerate(doc):
        if ocr:
            if i >= OCR_PAGES:
                break
            with tempfile.TemporaryDirectory() as td:
                png = os.path.join(td, "p.png")
                pg.get_pixmap(dpi=200).save(png)
                r = subprocess.run(["tesseract", png, "stdout", "--psm", "3"], capture_output=True, text=True, timeout=120)
                out.append(r.stdout)
        else:
            out.append(pg.get_text())
    n = doc.page_count; doc.close()
    return out, n


def download(url, name):
    f = os.path.join(DL, name)
    resp = get(url, stream=True)
    if resp is None or not resp.ok:
        return None
    size = 0
    with open(f, "wb") as fh:
        for chunk in resp.iter_content(1 << 16):
            size += len(chunk)
            if size > MAX_BYTES:
                break
            fh.write(chunk)
    return f


def bse_reports(bse):
    r = get(f"https://api.bseindia.com/BseIndiaAPI/api/AnnualReport_New/w?scripcode={bse}", headers=BSE_API)
    try:
        t = [x for x in r.json().get("Table", []) if x.get("PDFDownload")]
    except Exception:
        t = []
    t.sort(key=lambda x: int(re.sub(r"\D", "", str(x.get("Year"))) or 0), reverse=True)
    return [(x.get("Year"), x["PDFDownload"]) for x in t]


def nse_reports(sym, index):
    r = get(f"https://www.nseindia.com/api/annual-reports?index={index}&symbol={sym}", headers=NSE_API)
    try:
        t = [x for x in r.json().get("data", []) if x.get("fileName")]
    except Exception:
        t = []
    t.sort(key=lambda x: int(x.get("toYr") or 0), reverse=True)
    return [(x.get("toYr"), x["fileName"]) for x in t]


s.get("https://www.bseindia.com/", timeout=30)
s.get("https://www.nseindia.com/", timeout=30)
ar = json.load(open(os.path.join(HERE, "ar_text.json")))
cats = json.load(open(os.path.join(HERE, "categories.json")))
out = json.load(open(OUT)) if os.path.exists(OUT) else {}

jobs = [(k, False) for k, v in cats.items() if v["primary"] == "Unverified"] + [("526739", True), ("AGROPHOS", True)]
print("jobs", len(jobs), flush=True)
for code, ocr in jobs:
    if code in out and out[code].get("done"):
        continue
    a = ar[code]
    if a.get("source") == "NSE":
        reps = nse_reports(a["nse_symbol"], a["nse_index"])
    else:
        reps = bse_reports(a["bse"])
    reps = reps[:1] if ocr else reps[:2]
    rec = {"name": a["name"], "ocr": ocr, "reports": []}
    for year, url in reps:
        f = None
        try:
            f = download(url, f"{re.sub(r'[^A-Za-z0-9]', '_', code)}_{year}.pdf")
            if not f or not url.lower().endswith(".pdf"):
                rec["reports"].append({"year": year, "pdf": url, "error": "download failed or not a PDF"}); continue
            texts, n = page_texts(f, ocr)
            tables, sents = search(texts)
            rec["reports"].append({"year": year, "pdf": url, "pages": n, "tables": tables, "sentences": sents})
        except Exception as e:
            rec["reports"].append({"year": year, "pdf": url, "error": str(e)[:200]})
        finally:
            if f and os.path.exists(f):
                os.remove(f)
        time.sleep(1.0)
    rec["done"] = True
    out[code] = rec
    json.dump(out, open(OUT, "w"))
    print(code, [(r.get("year"), len(r.get("sentences", [])), len(r.get("tables", []))) for r in rec["reports"]], flush=True)
print("DONE", len(out), flush=True)
