import json, os, re, sys, time
from urllib.parse import unquote, urlparse
import requests
crawl, outdir = sys.argv[1], sys.argv[2]
os.makedirs(outdir, exist_ok=True)
docs = json.load(open(crawl))["docs"]
S = requests.Session(); S.headers["User-Agent"] = "Mozilla/5.0"
index, used = [], set()
for i, (u, meta) in enumerate(docs.items(), 1):
    name = unquote(os.path.basename(urlparse(u).path))
    name = re.sub(r"^[0-9a-f]{24}_", "", name)
    name = re.sub(r"[^\w.\-() ]", "_", name)[:150]
    base, n = name, 2
    while name.lower() in used:
        name = re.sub(r"(\.\w+)$", f"_{n}\\1", base); n += 1
    used.add(name.lower())
    path = os.path.join(outdir, name)
    status = "ok"
    for attempt in range(3):
        try:
            with S.get(u, timeout=180, stream=True) as r:
                if r.status_code != 200: status = f"http {r.status_code}"; time.sleep(3); continue
                with open(path, "wb") as f:
                    for chunk in r.iter_content(1 << 16): f.write(chunk)
                status = "ok"; break
        except Exception as e:
            status = f"err {e}"; time.sleep(3)
    index.append({"file": name, "url": u, "label": meta["label"], "found_on": meta["found_on"], "status": status,
                  "bytes": os.path.getsize(path) if os.path.exists(path) else 0})
    if i % 50 == 0: print(f"{i}/{len(docs)}", flush=True)
    time.sleep(0.2)
json.dump(index, open(os.path.join(os.path.dirname(outdir.rstrip('/')), "doc_index.json"), "w"), indent=1)
bad = [x for x in index if x["status"] != "ok"]
print(f"DL DONE ok={len(index)-len(bad)} failed={len(bad)} total_MB={sum(x['bytes'] for x in index)/1e6:.0f}")
for x in bad: print("FAIL", x["status"], x["url"])
