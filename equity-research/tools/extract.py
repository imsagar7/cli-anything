"""Extract text from every PDF in docs/ into text/<name>.txt; OCR pages with no text layer."""
import os, subprocess, sys, tempfile
from multiprocessing import Pool
import pymupdf
os.environ["OMP_THREAD_LIMIT"] = "1"
DOCS, TEXT = sys.argv[1], sys.argv[2]
os.makedirs(TEXT, exist_ok=True)

def ocr(page):
    pix = page.get_pixmap(dpi=200, colorspace=pymupdf.csGRAY)
    with tempfile.NamedTemporaryFile(suffix=".png") as f:
        pix.save(f.name)
        r = subprocess.run(["tesseract", f.name, "-", "--psm", "3"], capture_output=True, text=True, timeout=600, env={**os.environ, "OMP_THREAD_LIMIT": "1"})
        return r.stdout

def one(name):
    out = os.path.join(TEXT, name + ".txt")
    if os.path.exists(out): return name, "skip", 0
    src = os.path.join(DOCS, name)
    try:
        doc = pymupdf.open(src)
    except Exception as e:
        return name, f"open-fail {e}", 0
    parts, n_ocr, fails = [], 0, 0
    for i, page in enumerate(doc):
        t = page.get_text()
        if len(t.strip()) < 40 or os.environ.get("FORCE_OCR"):
            try: t = ocr(page); n_ocr += 1
            except Exception as e: t = f"[OCR failed: {e}]"; fails += 1
        parts.append(f"\n\n=== PAGE {i+1} ===\n{t}")
    open(out + ".tmp", "w").write("".join(parts)); os.replace(out + ".tmp", out)
    return name, f"pages={len(doc)} ocr={n_ocr}", n_ocr

if __name__ == "__main__":
    import time as _t
    names = sorted(f for f in os.listdir(DOCS) if f.lower().endswith(".pdf") and _t.time() - os.path.getmtime(os.path.realpath(os.path.join(DOCS, f))) > float(os.environ.get("MIN_AGE", "90")))
    with Pool(os.cpu_count()) as p:
        for i, (n, s, _) in enumerate(p.imap_unordered(one, names), 1):
            if s != "skip": print(f"{i}/{len(names)} {s} {n}", flush=True)
    print("EXTRACT DONE", flush=True)
