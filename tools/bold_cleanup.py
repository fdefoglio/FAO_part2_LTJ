"""Remove bold from running text (FAOSTYLE 9.2: avoid bold in the text unless there is a clear purpose).
Scope: top-level body paragraphs (not tables/boxes, not text boxes), not headings or captions, from the
first heading to the heading 'Bibliography'/'References' (reference list untouched; front matter before
the first heading untouched). Removes direct w:b/w:bCs and the 'Strong' character style from runs;
bold inside quotation marks is kept (12.3.3). Usage: python3 bold_cleanup.py in.docx out.docx [--dry]"""
import sys,re,collections,docx
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
src,dst=sys.argv[1:3]; DRY='--dry' in sys.argv
d=docx.Document(src); log=collections.Counter(); kept=[]; done=[]
kids=[k for k in d.element.body if k.tag==qn('w:p')]
started=False
for pe in kids:
    P=Paragraph(pe,d.part); txt=P.text
    st=P.style.name
    if st.startswith('Heading') and txt.strip() in ('Bibliography','References'): break
    if st.startswith('Heading'): started=True; continue
    if not started or st=='Caption' or not txt.strip(): continue
    # character offsets of runs to detect quotations
    pos=0; changed=False
    qspans=[(m.start(),m.end()) for m in re.finditer(r'“[^”]*”',txt)]
    for r in P.runs:
        t=r.text; s=pos; pos+=len(t)
        rPr=r._r.rPr
        if rPr is None or not t: continue
        b=rPr.find(qn('w:b')); bcs=rPr.find(qn('w:bCs')); rs=rPr.find(qn('w:rStyle'))
        isb=(b is not None and b.get(qn('w:val')) not in ('0','false')) or (rs is not None and rs.get(qn('w:val'))=='Strong')
        if not isb: continue
        if t.strip() and any(a<=s and pos<=e for a,e in qspans): kept.append(t[:40]); continue
        for e in (b,bcs):
            if e is not None: rPr.remove(e)
        if rs is not None and rs.get(qn('w:val'))=='Strong': rPr.remove(rs)
        changed=True
    if changed: log['paragraphs: bold removed']+=1; done.append(txt[:70])
if not DRY: d.save(dst)
print(dict(log)); print('kept inside quotations:',kept)
for t in done[:3]: print('  e.g.',t)
