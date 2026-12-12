"""Walk PCBL Strapi API endpoints, collect every document URL with its nearest title/context."""
import json, sys, time, requests
eps = [l.strip() for l in open(sys.argv[1]) if l.strip()]
out = sys.argv[2]
S = requests.Session(); S.headers["User-Agent"] = "Mozilla/5.0"
API = "https://api.pcblltd.com"
docs, raw = {}, {}
def walk(o, ctx, ep):
    if isinstance(o, dict):
        t = o.get("Title") or o.get("title") or o.get("Name") or o.get("name") or o.get("Heading")
        c = ctx + ([str(t)] if t and isinstance(t,(str,int)) else [])
        u = o.get("url")
        if isinstance(u, str) and o.get("ext") and o["ext"].lower() in (".pdf",".doc",".docx",".xls",".xlsx",".ppt",".pptx",".zip"):
            full = u if u.startswith("http") else API + u
            docs.setdefault(full, {"label": " | ".join(c[-4:]), "found_on": ep, "created": o.get("created_at")})
        for k, v in o.items():
            if k in ("created_by","updated_by"): continue
            walk(v, c, ep)
    elif isinstance(o, list):
        for v in o: walk(v, ctx, ep)
    elif isinstance(o, str) and ("/uploads/" in o) and o.lower().split("?")[0].endswith((".pdf",".xlsx",".xls",".docx",".doc")):
        full = o if o.startswith("http") else API + o
        docs.setdefault(full, {"label": " | ".join(ctx[-4:]), "found_on": ep, "created": None})
for ep in eps:
    sep = "&" if "?" in ep else "?"
    url = API + ep + sep + "_limit=-1"
    try:
        r = S.get(url, timeout=60); j = r.json()
    except Exception as e:
        print("ERR", ep, e); continue
    raw[ep] = j
    n0 = len(docs); walk(j, [], ep)
    print(f"{ep}: +{len(docs)-n0}", flush=True)
    time.sleep(0.3)
json.dump({"pages": {}, "docs": docs}, open(out, "w"), indent=1)
json.dump(raw, open(out.replace(".json", "_raw.json"), "w"))
print("TOTAL docs", len(docs))
