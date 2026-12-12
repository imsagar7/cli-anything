"""Fetch the latest NSE annual report for companies BSE could not supply, keep product pages.

For each company in ar_text.json whose status is unmapped / no_reports / no_text:
  - symbol: the Screener code if it is alphabetic; if numeric, look the name up via NSE's search
  - list annual reports (main board, then SME), download the latest PDF, keep product pages, delete PDF
Results are merged back into ar_text.json with source='NSE'. Resumable.
"""
import json, os, re, time
import requests
import fitz

HERE = os.path.dirname(os.path.abspath(__file__))
DL = os.path.join(HERE, "ardl"); os.makedirs(DL, exist_ok=True)
OUT = os.path.join(HERE, "ar_text.json")
UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36"
s = requests.Session()
s.headers.update({"User-Agent": UA, "Accept-Language": "en-US,en;q=0.9", "Accept": "application/json, text/plain, */*"})
REF = {"Referer": "https://www.nseindia.com/"}
MAX_BYTES = 80 * 1024 * 1024


def get(url, **kw):
    for i in range(4):
        try:
            r = s.get(url, timeout=60, **kw)
            if r.status_code in (401, 403, 429) or r.status_code >= 500:
                time.sleep(5 * (i + 1)); continue
            return r
        except requests.RequestException:
            time.sleep(5 * (i + 1))
    return None


KEY = re.compile(r"products?\s*/\s*services\s+sold|details\s+of\s+business\s+activit|principal\s+business\s+activit|"
                 r"nic\s+code|description\s+of\s+main\s+activity|description\s+of\s+business\s+activit", re.I)
MDA = re.compile(r"management\s+discussion\s+and\s+analysis|management'?s\s+discussion", re.I)
OVR = re.compile(r"business\s+overview|company\s+overview|about\s+the\s+company|about\s+us|nature\s+of\s+business|"
                 r"product\s+portfolio|our\s+products|segment(al)?\s+(review|performance)|business\s+segments?|"
                 r"industry\s+structure", re.I)


def extract(path):
    doc = fitz.open(path); keep = {}; mda = 0
    for i, pg in enumerate(doc):
        t = pg.get_text()
        if not t.strip():
            continue
        if KEY.search(t):
            keep[i + 1] = t
        elif OVR.search(t) and len(keep) < 25:
            keep.setdefault(i + 1, t)
        if MDA.search(t) and mda < 4:
            keep.setdefault(i + 1, t); mda += 1
            if i + 1 < doc.page_count:
                keep.setdefault(i + 2, doc[i + 1].get_text())
    n = doc.page_count; doc.close()
    key_pages = {k: v for k, v in keep.items() if KEY.search(v)}
    other = [k for k in sorted(keep) if k not in key_pages][:12]
    res = dict(key_pages); res.update({k: keep[k] for k in other})
    return {str(k): res[k][:6000] for k in sorted(res)}, n


def find_symbol(name):
    q = re.sub(r"[^A-Za-z ]", " ", name).split()
    q = " ".join(q[:2]) if q else name
    r = get(f"https://www.nseindia.com/api/search/autocomplete?q={requests.utils.quote(q)}", headers=REF)
    try:
        syms = r.json().get("symbols", []) if r is not None else []
    except ValueError:
        syms = []
    return [(x.get("symbol"), x.get("symbol_info")) for x in syms][:5]


s.get("https://www.nseindia.com/", timeout=30)
out = json.load(open(OUT))
todo = [k for k, v in out.items() if v["status"] in ("unmapped", "no_reports", "no_text") and v.get("source") != "NSE"]
print("todo", len(todo), flush=True)
for code in todo:
    v = out[code]
    if v.get("nse_tried"):
        continue
    cands = [code] if not code.isdigit() else [c for c, _ in find_symbol(v["name"])]
    v["nse_candidates"] = cands
    rows, sym, idx = [], None, None
    for c in cands:
        for index in ("equities", "sme"):
            r = get(f"https://www.nseindia.com/api/annual-reports?index={index}&symbol={c}", headers=REF)
            try:
                data = r.json().get("data", []) if r is not None else []
            except ValueError:
                data = []
            data = [d for d in data if d.get("fileName")]
            if data:
                rows, sym, idx = data, c, index; break
            time.sleep(0.8)
        if rows:
            break
    v["nse_tried"] = True
    if not rows:
        v["nse_status"] = "not_found"; out[code] = v; json.dump(out, open(OUT, "w"))
        print(code, "not found on NSE", cands, flush=True); continue
    rows.sort(key=lambda d: int(d.get("toYr") or 0), reverse=True)
    pages, npg = {}, 0
    for d in rows[:2]:
        f = os.path.join(DL, f"nse_{sym}.pdf")
        try:
            resp = get(d["fileName"], stream=True)
            if resp is None or not resp.ok:
                continue
            size = 0
            with open(f, "wb") as fh:
                for chunk in resp.iter_content(1 << 16):
                    size += len(chunk)
                    if size > MAX_BYTES:
                        break
                    fh.write(chunk)
            if not d["fileName"].lower().endswith(".pdf"):
                v["nse_note"] = "non-PDF file (zip?)"
                continue
            pages, npg = extract(f)
        except Exception as e:
            v["error"] = str(e)[:200]
        finally:
            if os.path.exists(f):
                os.remove(f)
        v["year"] = d.get("toYr"); v["pdf"] = d["fileName"]
        if pages:
            break
    v.update({"pages": pages, "page_count": npg, "source": "NSE", "nse_symbol": sym, "nse_index": idx,
              "prev_status": v["status"], "status": "ok" if pages else "no_text"})
    out[code] = v; json.dump(out, open(OUT, "w"))
    print(code, sym, idx, v["status"], v.get("year"), len(pages), flush=True)
    time.sleep(1.0)
from collections import Counter
print("DONE", Counter((x.get("source", "BSE"), x["status"]) for x in out.values()), flush=True)
