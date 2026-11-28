"""DOCX-stage formatting cleanup (10 Nov 2026).
1. Empty paragraphs used as spacing (typed with Enter) are removed; their height goes into paragraph
   spacing: Space After of the paragraph before (body text), or Space Before of the paragraph after
   (after a table, or at the start of a cell). A blank line after a heading is dropped: the heading
   style has its own spacing. Kept: empty paragraphs holding a page/section break, a drawing or an
   object, the last paragraph of a cell, the paragraph before a body-level sectPr.
   Bookmarks in a removed paragraph move to the next paragraph. Body, table cells and text boxes
   (both copies) are treated alike.
2. Runs without font/size in Normal / Body Text paragraphs that were inserted at the DOCX stage take
   the run format of the nearest paragraph of the same style that has one (bold/italic kept).
3. Body paragraphs styled "annotation text" (comment style) become Normal, formatted like Normal.
4. Heading paragraphs lose direct font size and colour on their runs, so every heading looks as its
   Heading style says (headings promoted from bold text kept body-text size and colour).
   Exception: on a shaded heading (a coloured bar) the text colour stays (fixed 10 Nov 2026 after
   the Annex 4 Step headings turned blue on blue).
Usage: python3 spacing_cleanup.py in.docx out.docx [--empties-and-headings-only]
(the option skips steps 2 and 3, for documents formatted through styles, such as the annexes)"""
import sys,copy,collections
import docx
from docx.oxml.ns import qn
from docx.shared import Pt
from docx.text.paragraph import Paragraph
src,dst=sys.argv[1:3]; ONLY='--empties-and-headings-only' in sys.argv
d=docx.Document(src); log=collections.Counter(); notes=[]
W=lambda t: qn('w:'+t)
def is_empty(p):
    if ''.join(t.text or '' for t in p.iter(W('t'))).strip(): return False
    for tag in ('br','drawing','pict','object','txbxContent','fldChar','fldSimple','footnoteReference','sym'):
        if p.find('.//'+W(tag)) is not None: return False
    if p.pPr is not None and p.pPr.find(W('sectPr')) is not None: return False
    return True
def style_id(p):
    ps=None if p.pPr is None else p.pPr.find(W('pStyle'))
    return ps.get(W('val')) if ps is not None else 'Normal'
def is_heading(p): return style_id(p).lower().startswith('heading')
def mark_size(p):
    sz=None if p.pPr is None else p.pPr.find(W('rPr')+'/'+W('sz'))
    return int(sz.get(W('val')))/2 if sz is not None else 10.0
def add_space(p,which,pts):
    P=Paragraph(p,d.part); pf=P.paragraph_format
    cur=getattr(pf,which); base=cur.pt if cur is not None else 0
    setattr(pf,which,Pt(round(base+pts)))
def clean_container(container,label):
    kids=[k for k in container if k.tag in (W('p'),W('tbl'),W('sdt'))]
    i=0
    while i<len(kids):
        k=kids[i]
        if k.tag!=W('p') or not is_empty(k): i+=1; continue
        # a run of empty paragraphs
        j=i; h=0.0
        while j<len(kids) and kids[j].tag==W('p') and is_empty(kids[j]): h+=mark_size(kids[j])*1.2; j+=1
        prev=kids[i-1] if i>0 else None; nxt=kids[j] if j<len(kids) else None
        if nxt is None and prev is None: i=j; continue
        if nxt is None and container.tag==W('tc'):    # keep one paragraph at the end of a cell only if nothing else
            pass
        if nxt is None and container.tag==W('body'):  # trailing empties before body sectPr: keep last one
            i=j; continue
        # move bookmarks
        for e in kids[i:j]:
            for b in list(e):
                if b.tag in (W('bookmarkStart'),W('bookmarkEnd')) and nxt is not None and nxt.tag==W('p'):
                    pPr=nxt.find(W('pPr')); pos=1 if pPr is not None else 0
                    nxt.insert(pos,b)
        if prev is not None and prev.tag==W('p'):
            if is_heading(prev): log['dropped after heading']+=j-i
            else: add_space(prev,'space_after',h); log['moved to Space After']+=j-i
        elif nxt is not None and nxt.tag==W('p'):
            add_space(nxt,'space_before',h); log['moved to Space Before']+=j-i
        else:
            log['between tables, dropped']+=j-i
        for e in kids[i:j]: container.remove(e)
        log[f'removed in {label}']+=j-i
        kids=kids[:i]+kids[j:]
    return
body=d.element.body
clean_container(body,'body')
for tc in body.iter(W('tc')):
    if len(tc.findall(W('p')))>1: clean_container(tc,'table cells')
for tb in body.iter(W('txbxContent')): clean_container(tb,'text boxes')
ORDER=['rStyle','rFonts','b','bCs','i','iCs','caps','smallCaps','strike','dstrike','outline','shadow','emboss','imprint',
 'noProof','snapToGrid','vanish','webHidden','color','spacing','w','kern','position','sz','szCs','highlight','u','effect',
 'bdr','shd','fitText','vertAlign','rtl','cs','em','lang','eastAsianLayout','specVanish','oMath']
def insert_ordered(rp,el):
    """Insert el into rPr in CT_RPr schema order (Word rejects out-of-order children)."""
    k=ORDER.index(el.tag.split('}')[1])
    for idx,c in enumerate(rp):
        name=c.tag.split('}')[1]
        if name in ORDER and ORDER.index(name)>k: rp.insert(idx,el); return
    rp.append(el)
# 2 + 3: run formatting
def rfmt(r):
    rp=r.find(W('rPr'));
    return rp if rp is not None and rp.find(W('sz')) is not None else None
last={}
P=d.paragraphs
for p in P:
    if p.style.name.startswith('Heading'):
        n=0
        for r in p._p.iter(W('r')):
            rp=r.find(W('rPr'))
            if rp is None: continue
            shd=p._p.find(W('pPr')+'/'+W('shd'))
            shaded=shd is not None and shd.get(W('fill')) not in (None,'auto','FFFFFF')
            # keep the text colour on a shaded heading (white on a coloured bar), or the text becomes invisible
            for tag in (('sz','szCs') if shaded else ('sz','szCs','color')):
                e=rp.find(W(tag))
                if e is not None: rp.remove(e); n=1
        log['headings: direct size/colour removed']+=n
        continue
    if ONLY: continue
    sid=p.style.name
    if sid=='annotation text':
        p.style=d.styles['Normal']; log['annotation text -> Normal']+=1; sid='Normal'
    runs=[r for r in p._p.iter(W('r')) if ''.join(t.text or '' for t in r.findall(W('t'))).strip()]
    sized=[rfmt(r) for r in runs if rfmt(r) is not None]
    if sized: last[sid]=sized[0]; continue
    if sid not in ('Normal','Body Text') or not runs or sid not in last: continue
    tmpl=last[sid]
    for r in runs:
        rp=r.find(W('rPr'))
        if rp is None: rp=r.makeelement(W('rPr'),{}); r.insert(0,rp)
        for tag in ('rFonts','sz','szCs','color','lang'):
            src_el=tmpl.find(W(tag))
            if src_el is not None and rp.find(W(tag)) is None:
                insert_ordered(rp,copy.deepcopy(src_el))
    log['inserted paragraphs given run format']+=1
d.save(dst)
for k,v in log.items(): print(f'{k}: {v}')
