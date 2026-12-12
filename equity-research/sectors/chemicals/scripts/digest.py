import json,re,sys
d=json.load(open("ar_text.json"))
def clean(t): return re.sub(r"\s+"," ",t)
PS=re.compile(r"products?\s*/\s*services?\s+sold\s+by\s+the\s+entity",re.I)
BA=re.compile(r"(details\s+of\s+business\s+activit|principal\s+business\s+activit)",re.I)
SENT=re.compile(r"[^.]{0,40}\b(the company|we|company)\b[^.]{0,60}\b(manufactur\w*|produc\w*|engaged|portfolio|leading|maker|supplier|exporter|range)\b[^.]{20,260}\.",re.I)
JUNK=re.compile(r"(policy|committee|director|auditor|remuneration|shareholder|dividend|CSR|employee|whistle|insider|independent|compliance|maternity|harassment|code of conduct|depreciation|accounting)",re.I)
out={}
for k,v in d.items():
    if v["status"]!="ok": continue
    txt={p:clean(t) for p,t in v["pages"].items()}
    tab=""
    for t in txt.values():
        m=PS.search(t)
        if m: tab=t[m.end():m.end()+550]; break
    if not tab:
        for t in txt.values():
            m=BA.search(t)
            if m: tab=t[m.start():m.start()+500]; break
    sents=[]
    for t in txt.values():
        for m in SENT.finditer(t):
            s=m.group(0).strip()
            if JUNK.search(s) or s in sents: continue
            sents.append(s)
    sents=sorted(sents,key=lambda s:-len(re.findall(r"chemic|pigment|dye|polymer|resin|pharma|agro|pesticid|fertili|intermediat|API|fluor|coating|paint|adhesive|surfact|gas|explosiv|fragranc|flavour|solvent|acid|alkali|soda|carbon|rubber|textile|leather|water|enzyme|excipient|petro|oil|wax|caustic|chlor|bromin|phosph|amine|ester",s,re.I)))
    body=" | ".join(sents[:3])[:900]
    out[k]={"name":v["name"],"sub":v["sub"],"tab":tab,"txt":body}
json.dump(out,open("digest.json","w"),indent=0)
print(len(out), sum(1 for x in out.values() if x["tab"]), sum(1 for x in out.values() if not x["tab"] and not x["txt"]))
print(sum(len(x["tab"])+len(x["txt"]) for x in out.values()))
