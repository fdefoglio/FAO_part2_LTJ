"""acr_firstmention.py (10 Nov 2026, VGGT decision 106b). Run from the job folder: python -I -X utf8 ..\\_tools\\acr_firstmention.py
Per chapter/box scope: is the first mention of an abbreviation a written-out name without "(ABBR)"
while the abbreviation follows in the same scope? Also counts definitions per scope (redundant ones).
Job settings come from job_config.json in the job folder (Research-LE, 27 Nov 2026):
  main_folder        DELIVERY subfolder of the main report, whose Acronyms list is read (default "MAIN")
  extra_acronyms     {"ABBR": "full form"} not in the Acronyms list (default {})
  case_insensitive   abbreviations matched regardless of case (default [])
  skip_acronyms      abbreviations not checked (default ["FAO"])"""
import sys,os,re,glob,json,collections
import docx
from docx.oxml.ns import qn
MC='{http://schemas.openxmlformats.org/markup-compatibility/2006}'
CFG=json.load(open('job_config.json',encoding='utf-8')) if os.path.exists('job_config.json') else {}
MAIN=CFG.get('main_folder','MAIN')
EXP={}
g=docx.Document(glob.glob(os.path.join('DELIVERY',MAIN,'REF*_Edited.docx'))[0])
on=False
for p in g.paragraphs:
    if p.style.name.startswith('Heading'): on=(p.text.strip()=='Acronyms'); continue
    m=re.match(r'^([A-Z][A-Za-z0-9+\-&]+): (.+)$',p.text.strip())
    if on and m: EXP[m.group(1)]=m.group(2).strip()
EXP.update(CFG.get('extra_acronyms',{}))
for ab in CFG.get('skip_acronyms',['FAO']): EXP.pop(ab,None)
CI=set(CFG.get('case_insensitive',[]))
def txt(el,tb=False):
    out=[]
    for t in el.iter(qn('w:t')):
        a=t.getparent(); skip=False
        while a is not None and a is not el:
            if a.tag==MC+'Fallback' or (not tb and a.tag==qn('w:txbxContent')): skip=True; break
            a=a.getparent()
        if not skip: out.append(t.text or '')
    return ''.join(out).replace('\xa0',' ')
for f in sorted(glob.glob('DELIVERY/*/*_Edited.docx')):
    name=os.path.basename(os.path.dirname(f)); d=docx.Document(f); top=CFG.get('chapter_style',{}).get(name,'Heading 1')
    units=[]; ch='(front)'
    for el in d.element.body.iterchildren():
        if el.tag==qn('w:p'):
            st=el.find(qn('w:pPr')+'/'+qn('w:pStyle')); sn=d.styles.get_by_id(st.get(qn('w:val')),1).name if st is not None else 'Normal'
            t=txt(el)
            if sn==top and t.strip(): ch=t.strip()[:45]
            units.append((ch, 'head' if sn.startswith('Heading') or sn.lower().startswith('toc') else 'body', t))
            for tb in el.iter(qn('w:txbxContent')):
                if any(a.tag==MC+'Fallback' for a in tb.iterancestors()): continue
                units.append(('TEXTBOX '+txt(tb,True)[:30],'body',txt(tb,True)))
        elif el.tag==qn('w:tbl'):
            t=' \n'.join(txt(p) for p in el.iter(qn('w:p')))
            first=t.strip().split('\n')[0]
            sc=('BOX '+first[:40]) if re.match(r'(Box|Case example) \d',first) else ch
            units.append((sc,'body',t))
    skip=lambda sc: sc.startswith(('Acronyms','Bibliography','References')) or (name!=MAIN and sc=='(front)')  # annex title block (decided 3 Nov)
    for ab,full in EXP.items():
        rx=re.compile(r'(?<![\w-])'+re.escape(ab)+r'(?![\w-])|'+re.escape(full),re.I if ab in CI else 0)
        per=collections.OrderedDict()
        for sc,kind,t in units:
            if skip(sc) or kind=='head': continue
            for m in rx.finditer(t):
                isfull=m.group(0).lower()==full.lower()
                defd=isfull and re.match(r"s?\s*[(\[]"+re.escape(ab),t[m.end():])
                if not isfull and t[max(0,m.start()-1):m.start()] in '([' : continue   # the "(ABBR)" of a definition
                per.setdefault(sc,[]).append(('FULL+' if defd else 'FULL' if isfull else 'ABBR', t[max(0,m.start()-45):m.end()+25]))
        for sc,u in per.items():
            kinds=[k for k,_ in u]
            if kinds[0]=='FULL' and 'ABBR' in kinds[1:]:
                print(f'ADD       {name:8} {ab:7} [{sc[:30]}] …{u[0][1]}')
            if kinds.count('FULL+')>1:
                print(f'REDUNDANT {name:8} {ab:7} [{sc[:30]}] {kinds.count("FULL+")} definitions: …{[x for k,x in u if k=="FULL+"][1]}')
