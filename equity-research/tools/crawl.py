import json, re, sys, time
from urllib.parse import urljoin, urlparse, urldefrag
import requests
from bs4 import BeautifulSoup
"""Usage: crawl.py START_URL OUT.json  -> crawl one website, collect page text and links to documents."""
OUT = sys.argv[2]
S = requests.Session(); S.headers["User-Agent"] = "Mozilla/5.0 (X11; Linux x86_64) Chrome/120"
START = sys.argv[1]
_h = urlparse(START).netloc
HOSTS = {_h, _h[4:] if _h.startswith("www.") else "www." + _h}
DOC = re.compile(r"\.(pdf|docx?|xlsx?|pptx?|zip)(\?|$)", re.I)
seen, queue, pages, docs = set(), [START], {}, {}
while queue and len(seen) < 400:
    url = queue.pop(0)
    if url in seen: continue
    seen.add(url)
    try: r = S.get(url, timeout=30)
    except Exception as e: print("ERR", url, e); continue
    if "text/html" not in r.headers.get("content-type", ""): continue
    soup = BeautifulSoup(r.text, "html.parser")
    for t in soup(["script", "style", "noscript", "svg"]): t.decompose()
    text = re.sub(r"\n\s*\n+", "\n\n", soup.get_text("\n", strip=True))
    pages[url] = {"title": soup.title.get_text(strip=True) if soup.title else "", "text": text}
    for a in BeautifulSoup(r.text, "html.parser").find_all("a", href=True):
        href = urldefrag(urljoin(url, a["href"].strip()))[0]
        p = urlparse(href)
        if p.scheme not in ("http", "https"): continue
        if DOC.search(p.path) or "drive.google" in href or "/file/" in p.path:
            docs.setdefault(href, {"label": a.get_text(" ", strip=True), "found_on": url})
        elif p.netloc in HOSTS and href not in seen:
            queue.append(href.rstrip("/") or href)
    time.sleep(0.4)
json.dump({"pages": pages, "docs": docs}, open(OUT, "w"), indent=1)
print(f"pages={len(pages)} docs={len(docs)}")
