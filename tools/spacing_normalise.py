"""Uniform paragraph spacing in the main text (after spacing_cleanup.py), 10 Nov 2026.
Scope: top-level body paragraphs from the first Heading 2 'Introduction' to the heading
'Bibliography'/'References' (front matter, boxes/tables and the reference list are left alone).
Rules: body paragraph (Normal / Body Text, not a list item) -> Space After 12 pt, Space Before 0,
except a lead-in directly followed by a list item -> Space After 4 pt; list item (List Paragraph or
numbered) -> unchanged, but the last item of a list -> Space After 12 pt.
Usage: python3 spacing_normalise.py in.docx out.docx"""
import sys,collections,docx
from docx.shared import Pt
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
src,dst=sys.argv[1:3]; d=docx.Document(src); log=collections.Counter()
kids=[k for k in d.element.body if k.tag in (qn('w:p'),qn('w:tbl'))]
def para(k): return Paragraph(k,d.part) if k is not None and k.tag==qn('w:p') else None
def is_list(p):
    """A list item has numbering (direct or through its style). A List Paragraph without numbering is a
    body paragraph in the wrong style (hidden numbering removed, decision 12)."""
    if p._p.pPr is not None and p._p.pPr.find(qn('w:numPr')) is not None: return True
    st=p.style
    while st is not None:
        if st.element.pPr is not None and st.element.pPr.find(qn('w:numPr')) is not None: return True
        st=st.base_style
    return False
def no_contextual(p):
    pPr=p._p.get_or_add_pPr(); cs=pPr.find(qn('w:contextualSpacing'))
    if p.style.name.startswith('List') and (cs is None or cs.get(qn('w:val')) not in ('0','false')):
        if cs is None:
            from docx.oxml import OxmlElement
            cs=OxmlElement('w:contextualSpacing'); 
            # schema order: contextualSpacing comes after spacing/ind; python-docx handles via insert_element_before
            pPr.insert_element_before(cs,'w:mirrorIndents','w:suppressOverlap','w:jc','w:textDirection','w:textAlignment','w:textboxTightWrap','w:outlineLvl','w:divId','w:cnfStyle','w:rPr','w:sectPr','w:pPrChange')
        cs.set(qn('w:val'),'0'); return True
    return False
start=end=None
for i,k in enumerate(kids):
    p=para(k)
    if p is None: continue
    if start is None and p.style.name=='Heading 2' and p.text.strip()=='Introduction': start=i
    if start is not None and p.style.name.startswith('Heading') and p.text.strip() in ('Bibliography','References'): end=i; break
assert start is not None and end is not None, (start,end)
for i in range(start,end):
    p=para(kids[i]); 
    if p is None or not p.text.strip() or p.style.name.startswith('Heading'): continue
    nxt=para(kids[i+1]) if i+1<len(kids) else None
    pf=p.paragraph_format
    if is_list(p):
        if nxt is None or not is_list(nxt):
            if pf.space_after is None or pf.space_after.pt!=12: pf.space_after=Pt(12); log['last list item -> 12 pt after']+=1
        continue
    if p.style.name not in ('Normal','Body Text','List Paragraph'): continue
    if no_contextual(p): log['List Paragraph without numbering: contextual spacing off']+=1
    want=4 if (nxt is not None and nxt.text.strip() and is_list(nxt)) else 12
    if pf.space_after is None or pf.space_after.pt!=want: pf.space_after=Pt(want); log[f'body paragraph -> {want} pt after']+=1
    if pf.space_before is not None and pf.space_before.pt!=0 and not (i>0 and kids[i-1].tag==qn('w:tbl')):
        pf.space_before=Pt(0); log['space before cleared']+=1
d.save(dst); [print(f'{k}: {v}') for k,v in log.items()]
