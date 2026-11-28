import sys,re,docx
from docx.oxml.ns import qn
d=docx.Document(sys.argv[1]); pats=sys.argv[2:]
ps=[p for p in d.element.body.iter(qn('w:p'))]
def txt(p): return ''.join(t.text or '' for t in p.iter(qn('w:t')))
def sty(p):
    s=p.find(qn('w:pPr')+'/'+qn('w:pStyle')); n=p.find(qn('w:pPr')+'/'+qn('w:numPr'))
    return (s.get(qn('w:val')) if s is not None else 'Normal')+('#' if n is not None else '')
for i,p in enumerate(ps):
    t=txt(p)
    if any(re.search(x,t) for x in pats):
        for j in range(max(0,i-1),min(len(ps),i+5)):
            print(('>>' if j==i else '  '),j,sty(ps[j]),'|',txt(ps[j])[:150])
        print('--')
