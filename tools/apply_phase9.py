r"""Phase 9 for one document: editor_tool import, then the DOCX action sheet applied by script.
Usage: python -X utf8 apply_phase9.py <base_headings.docx> <import.md> <action_sheet.tsv|-> <out_dir> <out_name>
Anchors are resolved on the imported DOCX before anything moves. Labels [N] = body paragraph N
(as editor_tool v3.4 exports them, content-control paragraphs included); T<k> = k-th top-level table.
Writes <out_dir>/<out_name>.docx and a log. Needs editor_tool v3.4 (EDITOR_TOOL_DIR, default D:\Git\conling-thesis-tools\thesis)."""
import sys,os,re,csv,shutil,subprocess,copy
import docx
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
# Ported to editor_tool v3.4 (28 Nov 2026, job FAO27112026): v3.4 only (path below or EDITOR_TOOL_DIR), import only a v3.4 export,
# [N] and T<k> labels come from editor_tool's own numbering (content-control paragraphs included), [^N] is Word's own footnote number.
import tempfile
EDITOR_DIR=os.environ.get("EDITOR_TOOL_DIR",r"D:\Git\conling-thesis-tools\thesis")
sys.path.insert(0,EDITOR_DIR); import editor_tool as ET
for _s in (sys.stdout,sys.stderr): _s.reconfigure(encoding="utf-8",errors="replace")
base,md,sheet,out,name=sys.argv[1:6]
os.makedirs(out,exist_ok=True)
head=open(md,encoding="utf-8-sig").read(600)
assert "editor_tool v3.4 export" in head, "the markdown is not a v3.4 export: editor_tool 3.4 imports only 3.4 exports (re-export the base DOCX with v3.4)"
tmp=tempfile.mkdtemp(dir=os.path.abspath(out),prefix="_import_work_"); work=os.path.join(tmp,"_import_base.docx"); shutil.copy(base,work)
r=subprocess.run([sys.executable,"-X","utf8",os.path.join(EDITOR_DIR,"editor_tool.py"),"--import",md,work],capture_output=True,text=True,encoding="utf-8",errors="replace")
log=[r.stdout.strip()+("\n"+r.stderr.strip() if r.stderr.strip() else "")]
v1=work.replace(".docx","_v1.docx"); assert os.path.exists(v1),r.stdout+r.stderr
d=docx.Document(v1); body=d.element.body
P=[p._p for p in ET.body_paragraphs(d)]; T=[tbl for _,tbl in ET.body_tables(d)]
from lxml import etree
FN={}
def fn_root():
    if "root" not in FN:
        part=[rel.target_part for rel in d.part.rels.values() if rel.reltype.endswith("/footnotes")][0]
        FN["part"]=part; FN["root"]=etree.fromstring(part.blob)
    return FN["root"]
def anchor(loc):
    m=re.match(r"^(before|after) \[(\d+)\]$",loc.strip())
    if m: return m.group(1),P[int(m.group(2))]
    m=re.match(r"^(before|after) table T(\d+)$",loc.strip(),re.I)
    if m: return m.group(1),T[int(m.group(2))-1]
    raise ValueError("bad Location: "+loc)
def para(text,style):
    if isinstance(style,tuple):
        p=OxmlElement("w:p"); src=style[1].find(qn("w:pPr"))
        if src is not None: p.append(copy.deepcopy(src))
        return runs_into(p,text)
    p=OxmlElement("w:p"); pPr=OxmlElement("w:pPr"); ps=OxmlElement("w:pStyle")
    try: sid=d.styles[style].style_id
    except KeyError: log.append(f"style {style!r} missing; Normal used"); sid=d.styles["Normal"].style_id
    ps.set(qn("w:val"),sid); pPr.append(ps); p.append(pPr)
    return runs_into(p,text)
def runs_into(p,text):
    bold=ital=False; buf=""; i=0
    def flush():
        nonlocal buf
        if not buf: return
        rr=OxmlElement("w:r"); rPr=OxmlElement("w:rPr")
        if bold: rPr.append(OxmlElement("w:b"))
        if ital: rPr.append(OxmlElement("w:i"))
        if len(rPr): rr.append(rPr)
        te=OxmlElement("w:t"); te.text=buf; te.set(qn("xml:space"),"preserve"); rr.append(te); p.append(rr); buf=""
    while i<len(text):
        if text.startswith("**",i): flush(); bold=not bold; i+=2
        elif text[i]=="*": flush(); ital=not ital; i+=1
        else: buf+=text[i]; i+=1
    flush()
    return p
rows=[] if sheet=="-" else list(csv.DictReader(open(sheet,encoding="utf-8-sig"),delimiter="\t"))
plan=[]  # resolve everything first
for row in rows:
    act=row["Action"].strip().upper(); loc=(row.get("Location") or "").strip()
    if act=="INSERT":
        style=re.match(r"^\s*style:\s*([^.;\n]+)",row.get("Notes") or "")
        style=re.split(r"[(,]",style.group(1))[0].strip() if style else "Normal"
        if re.match(r"^\*\*(Table|Figure|Box) A\d",row["Text to apply"]) and "Caption" in [s.name for s in d.styles]: style="Caption"
        same=re.search(r"same as \[(\d+)\]",row.get("Notes") or "")
        plan.append(("INSERT",anchor(loc),row["Text to apply"],("CLONE",P[int(same.group(1))]) if same else style,row["#"]))
    elif act=="REORDER":
        order=[int(x) for x in re.findall(r"\[(\d+)\]",row["Text to apply"])]
        plan.append(("REORDER",[P[n] for n in order],None,None,row["#"]))
    elif act.startswith("DELETE"):
        labs=[int(x) for x in re.findall(r"\[(\d+)\]",row["Label"])]
        plan.append(("DELETE",[P[n] for n in labs],None,None,row["#"]))
    elif act=="STYLE":
        labs=[int(x) for x in re.findall(r"\[(\d+)\]",row["Label"])]
        plan.append(("STYLE",[P[n] for n in labs],row["Text to apply"].strip(),None,row["#"]))
    elif act=="NUMOFF":
        labs=[int(x) for x in re.findall(r"\[(\d+)\]",row["Label"])]
        plan.append(("NUMOFF",[P[n] for n in labs],None,None,row["#"]))
    elif act=="FOOTNOTE_SET":
        n=int(re.search(r"\^(\d+)",row["Label"]).group(1))
        plan.append(("FOOTNOTE_SET",n,row["Text to apply"],None,row["#"]))
    elif act in ("FOOTNOTE","TEXTBOX"):
        old,new=row["Text to apply"].split(" ⇒ ")
        plan.append((act,None,(old,new),row["Label"],row["#"]))
    else:
        log.append(f"row {row['#']}: {act} left for manual handling: {row['Text to apply'][:160]}")
last={}
plan=[x for x in plan if x[0]!="DELETE"]+[x for x in plan if x[0]=="DELETE"]  # deletions last, so no insert anchor is detached
for kind,a,text,style,num in plan:
    if kind=="INSERT":
        side,el=a; key=(side,id(el)); new=para(text,style)
        if side=="before": el.addprevious(new)
        else: (last.get(key,el)).addnext(new); last[key]=new
        log.append(f"row {num}: INSERT {side} ({style}): {text[:90]}")
    elif kind=="REORDER":
        els=a; idx={id(e):list(body).index(e) for e in els}
        slots=sorted(els,key=lambda e:idx[id(e)]); first=slots[0]; prev=first.getprevious()
        for e in els: body.remove(e)
        cur=prev
        for e in els: cur.addnext(e); cur=e
        log.append(f"row {num}: REORDER {len(els)} paragraphs")
    elif kind=="STYLE":
        sid=d.styles[text].style_id
        for e in a:
            pPr=e.find(qn("w:pPr"))
            if pPr is None: pPr=OxmlElement("w:pPr"); e.insert(0,pPr)
            ps=pPr.find(qn("w:pStyle"))
            if ps is None: ps=OxmlElement("w:pStyle"); pPr.insert(0,ps)
            ps.set(qn("w:val"),sid)
            for r in e.iter(qn("w:r")):
                rp=r.find(qn("w:rPr"))
                if rp is not None and text.startswith("Heading"):
                    for b in rp.findall(qn("w:b"))+rp.findall(qn("w:bCs")): rp.remove(b)
        log.append(f"row {num}: STYLE {text} on {len(a)} paragraphs")
    elif kind=="NUMOFF":
        for e in a:
            pPr=e.find(qn("w:pPr")); np_=pPr.find(qn("w:numPr")) if pPr is not None else None
            if np_ is not None: pPr.remove(np_)
            nm=OxmlElement("w:numPr"); il=OxmlElement("w:ilvl"); il.set(qn("w:val"),"0"); ni=OxmlElement("w:numId"); ni.set(qn("w:val"),"0"); nm.append(il); nm.append(ni)
            (pPr if pPr is not None else e.get_or_add_pPr()).append(nm)
        log.append(f"row {num}: numbering removed from {len(a)} paragraphs")
    elif kind in ("FOOTNOTE","TEXTBOX"):
        old,new=text; hits=0
        roots=[body] if kind=="TEXTBOX" else [fn_root()]
        for root in roots:
            scope=list(root.iter(qn("w:txbxContent"))) if kind=="TEXTBOX" else [root]
            for sc in scope:
                for pe in sc.iter(qn("w:p")):
                    ts=list(pe.iter(qn("w:t"))); full="".join(x.text or "" for x in ts)
                    if old in full:
                        i=full.index(old); j=i+len(old); pos=0
                        for x in ts:
                            s=x.text or ""; a0=pos; a1=pos+len(s); pos=a1
                            if a1<=i or a0>=j: continue
                            pre=s[:i-a0] if a0<=i else ""; post=s[j-a0:] if a1>=j else ""
                            mid=new if a0<=i<a1 else ""
                            x.text=pre+mid+post; x.set(qn("xml:space"),"preserve")
                        hits+=1
        log.append(f"row {num}: {kind} replace {'OK' if hits else 'NOT FOUND'}: {old[:50]} -> {new[:50]}")
    elif kind=="FOOTNOTE_SET":
        # [^N] is editor_tool's footnote number: in v3.4 it is Word's own number (v3.2 numbered body first, then table cells).
        # Take the id from editor_tool's map, never from the order of w:footnote elements.
        if "seqmap" not in FN:
            ctx=ET.scan_document(docx.Document(v1),ET.read_footnotes_xml(v1))[0]
            FN["seqmap"]={seq:fid for fid,seq in ctx.fn_seq_map.items()}
        fid=FN["seqmap"][a]
        fn=[f for f in fn_root().iter(qn("w:footnote")) if f.get(qn("w:id"))==fid][0]
        ps=fn.findall(qn("w:p")); first=ps[0]
        for extra in ps[1:]: fn.remove(extra)
        keep=[r for r in first.findall(qn("w:r")) if r.find(qn("w:footnoteRef")) is not None]
        for r in list(first):
            if r.tag!=qn("w:pPr") and r not in keep: first.remove(r)
        sp=OxmlElement("w:r"); te=OxmlElement("w:t"); te.text=" "; te.set(qn("xml:space"),"preserve"); sp.append(te); first.append(sp)
        runs_into(first,text)
        log.append(f"row {num}: footnote [^{a}] = Word footnote id {fid} set: {text[:60]}")
    elif kind=="DELETE":
        for e in a: e.getparent().remove(e)
        log.append(f"row {num}: DELETE {len(a)} paragraphs")
# normalise the reference-list paragraph format (indent, spacing) to the majority form
from collections import Counter
paras=d.paragraphs
heads=[i for i,p in enumerate(paras) if p.style.name.startswith("Heading") and p.text.strip() in ("Bibliography","References")]
if heads:
    h0=heads[0]; lvl=paras[h0].style.name
    ents=[]
    for p in paras[h0+1:]:
        if p.style.name.startswith("Heading") and p.style.name<=lvl and p.text.strip() not in ("References","Further reading"): break
        if p.text.strip() and not p.style.name.startswith("Heading"): ents.append(p)
    def fmt(p):
        pPr=p._p.pPr; return tuple(copy.deepcopy(pPr.find(qn(x))) if pPr is not None and pPr.find(qn(x)) is not None else None for x in ("w:ind","w:spacing"))
    key=lambda f:tuple(None if e is None else tuple(sorted(e.attrib.items())) for e in f)
    c=Counter(key(fmt(p)) for p in ents); best=c.most_common(1)[0][0]
    model=[fmt(p) for p in ents if key(fmt(p))==best][0]; n=0
    for p in ents:
        if key(fmt(p))==best: continue
        pPr=p._p.get_or_add_pPr()
        for tag,el in zip(("w:ind","w:spacing"),model):
            old=pPr.find(qn(tag))
            if old is not None: pPr.remove(old)
            if el is not None: pPr.append(copy.deepcopy(el))
        n+=1
    log.append(f"reference list: {len(ents)} entries; {n} normalised to the majority indent/spacing")
# trim edge spaces in headings (the importer ignores whitespace-only differences)
nh=0
for p_ in d.paragraphs:
    if p_.style.name.startswith("Heading") and p_.text and p_.text!=p_.text.strip():
        ts=[x for x in p_._p.iter(qn("w:t"))]
        for x in ts:
            if x.text and x.text.strip(): x.text=x.text.lstrip(); break
            elif x.text: x.text=""
        for x in reversed(ts):
            if x.text and x.text.strip(): x.text=x.text.rstrip(); break
            elif x.text: x.text=""
        nh+=1
log.append(f"headings trimmed: {nh}")
if "root" in FN: FN["part"]._blob=etree.tostring(FN["root"],xml_declaration=True,encoding="UTF-8",standalone=True)
dst=os.path.join(out,name+".docx"); d.save(dst)
shutil.copy(v1,os.path.join(out,name+"_imported_v1.docx")); shutil.rmtree(tmp,ignore_errors=True)
open(os.path.join(out,name+"_phase9_log.txt"),"w",encoding="utf-8").write("\n".join(log)+"\n")
print("\n".join(log)); print("WROTE",dst)
