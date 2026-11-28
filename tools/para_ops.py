"""Run-aware paragraph operations on a DOCX (body incl. text boxes, both copies).
ops JSON list: {"op":"replace","find":regex-on-para-text,"old":..,"new":..,"expect":n}
 {"op":"insert_after","find":..,"text":..,"template":regex,"after":twips|null,"expect":n}
 {"op":"move_after","find":..,"dest":..,"pPr_from":regex}
 {"op":"set_after","find":..,"after":twips}"""
import sys,json,re,copy,docx
from docx.oxml.ns import qn
W=qn('w:p'); T=qn('w:t')
def own_ts(p):
    out=[]
    for t in p.iter(T):
        a=t.getparent()
        while a is not None and a.tag!=W: a=a.getparent()
        if a is p: out.append(t)
    return out
def text(p): return ''.join(t.text or '' for t in own_ts(p))
def paras(d): return list(d.element.body.iter(W))
def replace(p,old,new):
    ts=own_ts(p); s=''.join(t.text or '' for t in ts); i=s.find(old)
    if i<0: return 0
    j=i+len(old); pos=0; first=True
    for t in ts:
        tx=t.text or ''; a,b=pos,pos+len(tx); pos=b
        if b<=i or a>=j: continue
        lo=max(i,a)-a; hi=min(j,b)-a
        if first: t.text=tx[:lo]+new+tx[hi:]; first=False
        else: t.text=tx[:lo]+tx[hi:]
        t.set('{http://www.w3.org/XML/1998/namespace}space','preserve')
    return 1
def strip_num(pPr):
    for x in pPr.findall(qn('w:numPr')): pPr.remove(x)
def set_after(p,tw):
    pPr=p.get_or_add_pPr(); sp=pPr.find(qn('w:spacing'))
    if sp is None:
        sp=pPr.makeelement(qn('w:spacing'),{}); 
        # schema order: spacing after pStyle/keepNext/.../numPr...; append before ind/jc/rPr if present
        anchor=next((c for c in pPr if c.tag in (qn('w:ind'),qn('w:contextualSpacing'),qn('w:jc'),qn('w:rPr'))),None)
        anchor.addprevious(sp) if anchor is not None else pPr.append(sp)
    sp.set(qn('w:after'),str(tw))
def newpara(tpl,txt):
    n=copy.deepcopy(tpl)
    for c in list(n):
        if c.tag!=qn('w:pPr'): n.remove(c)
    pPr=n.find(qn('w:pPr'))
    if pPr is not None: strip_num(pPr)
    r0=next((r for r in tpl.iter(qn('w:r')) if r.find(T) is not None),None)
    r=n.makeelement(qn('w:r'),{})
    if r0 is not None and r0.find(qn('w:rPr')) is not None:
        rp=copy.deepcopy(r0.find(qn('w:rPr')))
        for b in rp.findall(qn('w:b'))+rp.findall(qn('w:bCs'))+rp.findall(qn('w:i'))+rp.findall(qn('w:iCs')): rp.remove(b)
        r.append(rp)
    t=r.makeelement(T,{}); t.text=txt; t.set('{http://www.w3.org/XML/1998/namespace}space','preserve'); r.append(t); n.append(r)
    return n
def run(src,dst,ops,log):
    d=docx.Document(src); ok=True
    for o in ops:
        ps=[p for p in paras(d) if re.search(o['find'],text(p))]
        n=0
        if o['op']=='replace':
            for p in ps: n+=replace(p,o['old'],o['new'])
        elif o['op']=='set_after':
            for p in ps: set_after(p,o['after']); n+=1
        elif o['op']=='insert_after':
            tpl=next(p for p in paras(d) if re.search(o['template'],text(p)))
            for p in ps:
                q=newpara(tpl,o['text'])
                if o.get('after') is not None: set_after(q,o['after'])
                p.addnext(q); n+=1
        elif o['op']=='move_after':
            dest=[p for p in paras(d) if re.search(o['dest'],text(p))]
            src_p=ps[0]; pf=next(p for p in paras(d) if re.search(o['pPr_from'],text(p)))
            old=src_p.find(qn('w:pPr'))
            if old is not None: src_p.remove(old)
            src_p.insert(0,copy.deepcopy(pf.find(qn('w:pPr'))))
            dest[0].addnext(src_p); n=1 if len(ps)==1 and len(dest)==1 else 0
        exp=o.get('expect',1); st='OK' if n==exp else 'MISMATCH'
        if n!=exp: ok=False
        log.append(f"{st}\t{o['op']}\t{n}/{exp}\t{o.get('old',o.get('text',o['find']))[:70]}\t->\t{o.get('new','')[:70]}")
    d.save(dst); return ok
if __name__=='__main__':
    src,dst,opsf=sys.argv[1:4]; log=[]
    ok=run(src,dst,json.load(open(opsf,encoding='utf-8')),log); print('\n'.join(log)); sys.exit(0 if ok else 1)
