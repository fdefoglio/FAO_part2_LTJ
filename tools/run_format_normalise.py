"""Normalise stray direct run formatting in top-level running text (10 Nov 2026).
Scope: top-level body paragraphs (not tables, text boxes, headings, captions, ToC), from the first heading
to Bibliography/References. Per run: font size -> the document's dominant body size; colour other than
black/auto removed; condensed/expanded character spacing removed. Usage: in.docx out.docx [--dry]"""
import sys,re,collections,docx
from docx.oxml.ns import qn
src,dst=sys.argv[1:3]; dry='--dry' in sys.argv
d=docx.Document(src); body=d.element.body
def text(p): return ''.join(t.text or '' for t in p.iter(qn('w:t')))
def sty(p):
    s=p.find(qn('w:pPr')+'/'+qn('w:pStyle')); return s.get(qn('w:val')) if s is not None else 'Normal'
tops=[c for c in body if c.tag==qn('w:p')]
start=next(i for i,p in enumerate(tops) if sty(p).lower().startswith('heading') and text(p).strip())
end=next((i for i,p in enumerate(tops) if i>start and sty(p).lower().startswith('heading') and re.match(r'^(Bibliography|References)\b',text(p).strip())),len(tops))
scope=[p for p in tops[start:end] if not re.match(r'(?i)heading|caption|toc|title',sty(p)) and text(p).strip()]
def own_runs(p):
    for r in p.iter(qn('w:r')):
        a=r.getparent(); ok=True
        while a is not p:
            if a.tag in (qn('w:txbxContent'),'{http://schemas.openxmlformats.org/markup-compatibility/2006}Fallback'): ok=False;break
            a=a.getparent()
        if ok: yield r
cnt=collections.Counter()
for p in scope:
    for r in own_runs(p):
        sz=r.find(qn('w:rPr')+'/'+qn('w:sz'))
        cnt[sz.get(qn('w:val')) if sz is not None else None]+=len(''.join(t.text or '' for t in r.iter(qn('w:t'))))
dom=cnt.most_common(1)[0][0]; print('dominant size',dom,dict(cnt))
log=collections.Counter(); paras=set()
for p in scope:
    for r in own_runs(p):
        rp=r.find(qn('w:rPr'))
        if rp is None: continue
        for tag in ('w:sz','w:szCs'):
            e=rp.find(qn(tag))
            if dom and e is not None and e.get(qn('w:val'))!=dom: log[f'size {e.get(qn("w:val"))}->{dom}']+=1; paras.add(id(p)); e.set(qn('w:val'),dom) if not dry else None
        c=rp.find(qn('w:color'))
        if c is not None and c.get(qn('w:val')) not in ('000000','auto'): log['colour '+c.get(qn('w:val'))+' removed']+=1; paras.add(id(p)); rp.remove(c) if not dry else None
        s=rp.find(qn('w:spacing'))
        if s is not None and s.get(qn('w:val'))!='0': log['char spacing '+s.get(qn('w:val'))+' removed']+=1; paras.add(id(p)); rp.remove(s) if not dry else None
# stray highlight anywhere in the body, tables included (30 Nov 2026, FAO27112026 decision 44)
for h in list(body.iter(qn('w:highlight'))):
    rp=h.getparent()
    if rp.tag!=qn('w:rPr') or rp.getparent().tag!=qn('w:r'): continue
    log['highlight '+(h.get(qn('w:val')) or '')+' removed']+=1
    if not dry: rp.remove(h)
for k,v in sorted(log.items()): print(f'{v:5} runs  {k}')
print('paragraphs touched',len(paras))
if not dry: d.save(dst)
