"""Phase 9 post-edit acronym audit on a DOCX (flag list only).
Scopes: chapter = the document's top body heading level (Heading 2 in the guide, Heading 1 in the annexes);
each box / case example (table whose first cell starts 'Box' or 'Case example') and each text box is its own scope;
footnotes take the scope of the paragraph that cites them. FAO and COVID-19 exempt. Citation keys, document symbols
and Roman numerals exempt. Annexes: abbreviations defined in the guide need no redefinition (OVR-01)."""
import sys,re,json,collections,docx
from docx.oxml.ns import qn
f,top=sys.argv[1],sys.argv[2]; ctx=set(json.loads(sys.argv[3])) if len(sys.argv)>3 else set()
d=docx.Document(f); body=d.element.body
def text(el, skip_tb=True):
    out=[]
    for t in el.iter(qn("w:t")):
        a=t.getparent()
        while a is not None and skip_tb:
            if a.tag==qn("w:txbxContent"): break
            a=a.getparent()
        if a is None or not skip_tb: out.append(t.text or "")
    return "".join(out)
def style(p):
    pPr=p.find(qn("w:pPr")); s=pPr.find(qn("w:pStyle")) if pPr is not None else None
    return d.styles.get_by_id(s.get(qn("w:val")),1).name if s is not None else "Normal"
units=[]; chapter="(front)"; fnref={}
for el in body.iterchildren():
    if el.tag==qn("w:p"):
        st=style(el); t=text(el)
        if st==top and t.strip(): chapter=t.strip()[:50]
        units.append((chapter,"heading" if st.startswith("Heading") else "body",t))
        for r in el.iter(qn("w:footnoteReference")): fnref.setdefault(r.get(qn("w:id")),chapter)
        for tb in el.iter(qn("w:txbxContent")):
            tt="\n".join(text(p,False) for p in tb.iter(qn("w:p")))
            if tt.strip(): units.append(("TEXTBOX: "+tt.strip()[:40],"box",tt))
    elif el.tag==qn("w:tbl"):
        tt="\n".join(text(p) for p in el.iter(qn("w:p")))
        first=tt.strip().split("\n")[0]
        sc=("BOX: "+first[:45]) if re.match(r"^(Box|Case example)\s",first) else chapter
        units.append((sc,"box" if sc.startswith("BOX") else "table",tt))
        for r in el.iter(qn("w:footnoteReference")): fnref.setdefault(r.get(qn("w:id")),sc)
fp=[rel.target_part for rel in d.part.rels.values() if rel.reltype.endswith("/footnotes")]
if fp:
    from lxml import etree
    root=etree.fromstring(fp[0].blob)
    for fn in root.iter(qn("w:footnote")):
        i=fn.get(qn("w:id"))
        if i in fnref: units.append((fnref[i],"footnote",text(fn)))
seen_dup=set(); U=[]
for u in units:
    k=(u[0],u[2])
    if u[1]=="box" and k in seen_dup: continue
    seen_dup.add(k); U.append(u)
acr=re.compile(r"(?<![\w/.-])([A-Z][A-Z0-9]*[A-Z](?:\+)?(?:-[A-Z]+)?(?: 169)?)(s)?(?![\w])")
EX={"FAO","COVID","UN","II","III","IV","VI","VII","VIII","IX","XI","XII","DC","USD","BOX","NEEDED","EXPANSION","TITLE","URL","CN","PUU","ESS"}
res=collections.OrderedDict()
for sc,kind,t in U:
    tt=re.sub(r"https?://\S+","",t)
    for m in acr.finditer(tt):
        a=m.group(1)
        if a in EX or re.fullmatch(r"[IVXLC]+",a): continue
        after=tt[m.end():m.end()+12]; before=tt[max(0,m.start()-1):m.start()]
        if re.match(r"(s)?,?\s*\(?\d{4}|\s+and\s+[A-Z][\w-]*,\s*\d{4}|\s*&",after) or re.match(r",\s*n\.d\.",after): continue   # citation key
        if re.match(r"/",after) or before=="/": continue                                     # document symbol
        ph=tt[max(0,m.start()-22):m.start()].rstrip().endswith("[EXPANSION NEEDED]")
        defined=(before in "([" and tt[m.end():m.end()+1] in ")]") or (tt[m.end():m.end()+2]==" (" and not re.match(r" \(\d",tt[m.end():m.end()+3]))
        res.setdefault((sc,a),[]).append((kind,defined,ph,tt[max(0,m.start()-60):m.end()+20].replace("\n"," ")))
out=collections.defaultdict(list)
for (sc,a),u in res.items():
    if a in ctx: continue
    if sc.startswith(("Acronyms","Bibliography","References","Selected references","Principal sources")): continue
    first=u[0]; defs=[x for x in u if x[1]]
    if first[0]=="heading" and len(u)>1: first=u[1] if not u[0][1] else u[0]
    if first[2]: out[sc].append(f"PLACEHOLDER {a}")
    elif not first[1] and first[0]!="heading": out[sc].append(f"UNDEFINED   {a:8} n={len(u):<2} …{first[3][-70:]}")
    if len(defs)>1: out[sc].append(f"REDUNDANT   {a:8} {len(defs)} definitions in scope")
for sc,l in out.items():
    print(f"## {sc}"); [print("   ",x) for x in l]
# abbreviations list (guide)
P=d.paragraphs; heads=[i for i,p in enumerate(P) if p.style.name.startswith("Heading") and p.text.strip()=="Acronyms"]
if heads:
    i=heads[0]+1; L=[]
    while i<len(P) and not P[i].style.name.startswith("Heading"):
        if re.match(r"^[A-Z][A-Za-z0-9+\- ]*:",P[i].text): L.append(P[i].text.split(":")[0].strip())
        i+=1
    used=set(a for (sc,a) in res if not sc.startswith("Acronyms"))
    norm=lambda x:re.sub(r"s$","",x)
    print("\nLIST:",len(L),"entries; sorted:",L==sorted(L,key=str.upper))
    print("  listed but not used:",[x for x in L if norm(x) not in {norm(u) for u in used} and x!="FAO"])
    print("  used but not listed:",sorted(u for u in used if norm(u) not in {norm(x) for x in L} and u not in EX))
    json.dump(sorted(set(L)|{a for (sc,a),u in res.items() if any(x[1] for x in u) and not sc.startswith(("TEXTBOX","BOX"))}),open(sys.argv[1]+".defs.json","w"))  # a box definition holds only inside its box (decision 109)
