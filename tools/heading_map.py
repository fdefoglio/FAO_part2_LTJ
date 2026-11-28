import sys,re,glob; sys.path.insert(0,'_tools')
import para_ops,docx
from docx.oxml.ns import qn
def lvl(p,styles):
    st=p.find(qn('w:pPr')+'/'+qn('w:pStyle')); sid=st.get(qn('w:val')) if st is not None else 'Normal'
    name=styles.get(sid,sid)
    m=re.match(r'(?i)heading\s*(\d)',name) or re.match(r'(?i)kop\s*(\d)',name)
    ol=p.find(qn('w:pPr')+'/'+qn('w:outlineLvl'))
    return (int(m.group(1)) if m else (int(ol.get(qn('w:val')))+1 if ol is not None else None)), name
for f in sys.argv[1:]:
    d=docx.Document(f); styles={s.style_id:s.name for s in d.styles}
    print('=====',f.split('/')[-2] if 'DELIVERY' in f else f)
    for p in d.element.body.iterchildren(qn('w:p')):
        L,name=lvl(p,styles); t=para_ops.text(p).strip()
        if not t: continue
        runs=[r for r in p.iter(qn('w:r')) if ''.join(x.text or '' for x in r.iter(qn('w:t'))).strip()]
        allb=runs and all(r.find(qn('w:rPr')+'/'+qn('w:b')) is not None for r in runs)
        if L or (allb and len(t.split())<=14 and not t.endswith('.') and not re.match(r'(Box|Table|Figure|Case example|Source|Note)',t)):
            print(f"  {('H'+str(L)) if L else 'BOLD':5} {name[:14]:14} | {t[:95]}")
