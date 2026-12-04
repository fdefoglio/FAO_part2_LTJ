"""Run-aware paragraph operations on a DOCX (body incl. text boxes, both copies).
ops JSON list: {"op":"replace","find":regex-on-para-text,"old":..,"new":..,"expect":n}
 {"op":"insert_after","find":..,"text":..,"template":regex,"after":twips|null,"expect":n}
 {"op":"move_after","find":..,"dest":..,"pPr_from":regex}
 {"op":"set_after","find":..,"after":twips}
 {"op":"delete","find":..,"expect":n}                     remove whole paragraphs (e.g. unused abbreviation-list entries)
 {"op":"set_run","find":..,"old":..,"prop":"b"|"i"|..,"nth":k} set a run property on exactly the text `old` (k-th occurrence, default 1; runs split at both ends)
 {"op":"set_style","find":..,"pPr_from":regex,"pPr_style":style|null,"clear":[rPr tags]}
                                                          copy the paragraph properties of the first match of pPr_from
 {"op":"clear_run_prop","find":..,"props":[rPr tags]}       remove direct run properties (e.g. ["b","bCs"])
 {"op":"join_next","find":..}                              drop manual page breaks in the paragraph and join the next one to it
 {"op":"note_prefix","id":footnote_id,"text":..}           prefix a footnote's text (once)
 {"op":"insert_after_table","find":..,"text":..,"template":regex}  new paragraph after the (outermost) table holding the match
 {"op":"note_replace","find":..,"old":..,"new":..}         replace text inside footnote paragraphs (find = regex on note text)
 {"op":"drop_orphan_media"}                              remove image relationships no drawing references (after deleting a figure)
 {"op":"note_set_run","find":..,"old":..,"prop":..,"nth":k}  set_run inside footnote paragraphs (4 Dec 2026: note_replace across runs loses et al. italics)
Filters on any op: "in_table": true|false, "style": paragraph style id, "txbx": regex on a text box's text, "drawing": true|false (paragraph holds an image).
Every op takes "expect": n (default 1); a different count is a MISMATCH."""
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
    j=i+len(old)
    # The new text goes into the run that holds the first non-space character of `old`, not into the run of a
    # leading space (30 Nov 2026, FAO27112026: " Author" lost its bold when the space sat in a plain run).
    # Leading whitespace shared by old and new stays where it is.
    ws=len(old)-len(old.lstrip())
    if ws<len(old):
        k=0
        while k<ws and k<len(new) and new[k]==old[k]: k+=1
        i+=k; new=new[k:]
        anchor=i+(ws-k)
    else:
        anchor=i
    pos=0; done=False
    for t in ts:
        tx=t.text or ''; a,b=pos,pos+len(tx); pos=b
        if b<=i or a>=j: continue
        lo=max(i,a)-a; hi=min(j,b)-a
        if not done and a<=anchor<b: t.text=tx[:lo]+new+tx[hi:]; done=True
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

# ---- 30 Nov 2026 (FAO27112026 round v05): run-level and paragraph-level ops ----
def _in_table(p):
    a=p.getparent()
    while a is not None:
        if a.tag==qn('w:tc'): return True
        a=a.getparent()
    return False
def _sty(p):
    s=p.find(qn('w:pPr')+'/'+qn('w:pStyle')); return s.get(qn('w:val')) if s is not None else 'Normal'
def _own_runs(p):
    out=[]
    for r in p.iter(qn('w:r')):
        a=r.getparent()
        while a is not None and a.tag!=W: a=a.getparent()
        if a is p: out.append(r)
    return out
def _alltext(p): return ''.join(x.text or '' for x in p.iter(T))
RPR_ORDER=['rStyle','rFonts','b','bCs','i','iCs','caps','smallCaps','strike','dstrike','outline','shadow','emboss','imprint','noProof','snapToGrid','vanish','webHidden','color','spacing','w','kern','position','sz','szCs','highlight','u','effect','bdr','shd','fitText','vertAlign','rtl','cs','em','lang','eastAsianLayout','specVanish','oMath']
def _set_prop(r,prop):
    rp=r.find(qn('w:rPr'))
    if rp is None: rp=r.makeelement(qn('w:rPr'),{}); r.insert(0,rp)
    for tag in ([prop,prop+'Cs'] if prop in ('b','i') else [prop]):
        if rp.find(qn('w:'+tag)) is not None: continue
        e=rp.makeelement(qn('w:'+tag),{}); i=RPR_ORDER.index(tag)
        later=[c for c in rp if c.tag.split('}')[1] in RPR_ORDER and RPR_ORDER.index(c.tag.split('}')[1])>i]
        later[0].addprevious(e) if later else rp.append(e)
def _split_run(r,cut):
    """split run r at character offset cut of its single w:t; returns the new right-hand run"""
    ts=r.findall(T)
    if len(ts)!=1: return None
    tx=ts[0].text or ''
    if cut<=0 or cut>=len(tx): return None
    r2=copy.deepcopy(r); ts[0].text=tx[:cut]; r2.findall(T)[0].text=tx[cut:]
    for x in (ts[0],r2.findall(T)[0]): x.set('{http://www.w3.org/XML/1998/namespace}space','preserve')
    r.addnext(r2); return r2
def set_run(p,old,prop,nth=1):
    s=''.join(x.text or '' for x in own_ts(p)); i=s.find(old)
    for _ in range(nth-1):
        if i<0: break
        i=s.find(old,i+1)
    if i<0: return 0
    j=i+len(old)
    for _ in range(2):  # split at both ends
        pos=0
        for r in _own_runs(p):
            tx=''.join(x.text or '' for x in r.findall(T)); a,b=pos,pos+len(tx); pos=b
            for cut in (i,j):
                if a<cut<b: _split_run(r,cut-a); break
    pos=0
    for r in _own_runs(p):
        tx=''.join(x.text or '' for x in r.findall(T)); a,b=pos,pos+len(tx); pos=b
        if tx and a>=i and b<=j: _set_prop(r,prop)
    return 1
def run(src,dst,ops,log):
    d=docx.Document(src); ok=True
    for o in ops:
        ps=[p for p in paras(d) if re.search(o.get('find','.^') if o['op'] not in ('note_prefix','note_replace') else '.^',text(p))]
        if o.get('in_table') is not None: ps=[p for p in ps if _in_table(p)==o['in_table']]
        if o.get('style'): ps=[p for p in ps if _sty(p)==o['style']]
        if o.get('txbx'): ps=[p for p in ps if p.find('.//'+qn('w:txbxContent')) is not None and re.search(o['txbx'],_alltext(p))]
        if o.get('drawing') is not None: ps=[p for p in ps if (p.find('.//'+qn('w:drawing')) is not None)==o['drawing']]  # 4 Dec 2026: target an image paragraph (no text)
        n=0
        if o['op']=='replace':
            for p in ps: n+=replace(p,o['old'],o['new'])
        elif o['op']=='set_run':
            for p in ps: n+=set_run(p,o['old'],o['prop'],o.get('nth',1))
        elif o['op']=='set_style':
            pf=next(p for p in paras(d) if re.search(o['pPr_from'],text(p)) and (not o.get('pPr_style') or _sty(p)==o['pPr_style']))
            for p in ps:
                old_ppr=p.find(qn('w:pPr'))
                if old_ppr is not None: p.remove(old_ppr)
                p.insert(0,copy.deepcopy(pf.find(qn('w:pPr'))))
                for r in _own_runs(p):
                    rp=r.find(qn('w:rPr'))
                    if rp is None: continue
                    for tag in o.get('clear',[]):
                        for x in rp.findall(qn('w:'+tag)): rp.remove(x)
                n+=1
        elif o['op']=='clear_run_prop':
            for p in ps:
                for r in _own_runs(p):
                    rp=r.find(qn('w:rPr'))
                    if rp is None: continue
                    for tag in o['props']:
                        for x in rp.findall(qn('w:'+tag)): rp.remove(x)
                n+=1
        elif o['op']=='join_next':
            for p in ps:
                for br in [b for r in _own_runs(p) for b in r.findall(qn('w:br')) if b.get(qn('w:type'))=='page']: br.getparent().remove(br)
                q=p.getnext()
                if q is None or q.tag!=W: continue
                for c in list(q):
                    if c.tag!=qn('w:pPr'): p.append(c)
                q.getparent().remove(q); n+=1
        elif o['op']=='note_prefix':
            fp=next(rel.target_part for rel in d.part.rels.values() if rel.reltype.endswith('/footnotes'))
            from lxml import etree as _et
            root=fp.element if hasattr(fp,'element') else _et.fromstring(fp.blob)
            for fn in root.findall(qn('w:footnote')):
                if fn.get(qn('w:id'))!=str(o['id']): continue
                tt=[x for x in fn.iter(T)]
                if tt and not (tt[0].text or '').startswith(o['text']):
                    tt[0].text=o['text']+(tt[0].text or ''); tt[0].set('{http://www.w3.org/XML/1998/namespace}space','preserve'); n+=1
            if not hasattr(fp,'element'): fp._blob=_et.tostring(root,xml_declaration=True,encoding='UTF-8',standalone=True)
        elif o['op']=='drop_orphan_media':  # 4 Dec 2026 (VGGT Annex 1): drop image relationships no drawing uses any more (a deleted third-party map stayed in the package)
            from lxml import etree as _et
            xml=_et.tostring(d.element).decode()
            for rid,rel in list(d.part.rels.items()):
                if rel.reltype.endswith('/image') and ('"%s"'%rid) not in xml:
                    d.part.drop_rel(rid) if hasattr(d.part,'drop_rel') else d.part.rels.pop(rid); n+=1
        elif o['op']=='note_set_run':  # 4 Dec 2026 (VGGT, Annex 1 round): run property inside a footnote paragraph
            fp=next(rel.target_part for rel in d.part.rels.values() if rel.reltype.endswith('/footnotes'))
            from lxml import etree as _et
            root=fp.element if hasattr(fp,'element') else _et.fromstring(fp.blob)
            for fq in root.iter(W):
                if re.search(o['find'],text(fq)): n+=set_run(fq,o['old'],o['prop'],o.get('nth',1))
            if not hasattr(fp,'element'): fp._blob=_et.tostring(root,xml_declaration=True,encoding='UTF-8',standalone=True)
        elif o['op']=='note_replace':  # 3 Dec 2026 (VGGT finalization): replace text inside footnotes; find = regex on a note paragraph
            fp=next(rel.target_part for rel in d.part.rels.values() if rel.reltype.endswith('/footnotes'))
            from lxml import etree as _et
            root=fp.element if hasattr(fp,'element') else _et.fromstring(fp.blob)
            for fq in root.iter(W):
                if re.search(o['find'],text(fq)): n+=replace(fq,o['old'],o['new'])
            if not hasattr(fp,'element'): fp._blob=_et.tostring(root,xml_declaration=True,encoding='UTF-8',standalone=True)
        elif o['op']=='delete':  # remove whole paragraphs (30 Nov 2026, FAO27112026: unused abbreviation-list entries)
            for q in ps: q.getparent().remove(q); n+=1
        elif o['op']=='set_after':
            for p in ps: set_after(p,o['after']); n+=1
        elif o['op']=='insert_after':
            tpl=next(p for p in paras(d) if re.search(o['template'],text(p)))
            for p in ps:
                q=newpara(tpl,o['text'])
                if o.get('after') is not None: set_after(q,o['after'])
                p.addnext(q); n+=1
        elif o['op']=='insert_after_table':  # 3 Dec 2026 (VGGT finalization): new paragraph after the table that holds a matching paragraph (source lines under tables)
            tpl=next(p for p in paras(d) if re.search(o['template'],text(p)))
            done=set()
            for p in ps:
                tb=p.getparent()
                while tb is not None and tb.tag!=qn('w:tbl'): tb=tb.getparent()
                while tb is not None and tb.getparent() is not None and tb.getparent().tag!=qn('w:body'):
                    tb=tb.getparent()  # outermost table
                    while tb is not None and tb.tag!=qn('w:tbl'): tb=tb.getparent()
                if tb is None or id(tb) in done: continue
                done.add(id(tb)); q=newpara(tpl,o['text'])
                if o.get('after') is not None: set_after(q,o['after'])
                tb.addnext(q); n+=1
        elif o['op']=='move_after':
            dest=[p for p in paras(d) if re.search(o['dest'],text(p))]
            src_p=ps[0]; pf=next(p for p in paras(d) if re.search(o['pPr_from'],text(p)))
            new_ppr=pf.find(qn('w:pPr')); new_ppr=copy.deepcopy(new_ppr) if new_ppr is not None else None  # copy first: pPr_from may be the moved paragraph (30 Nov 2026)
            old=src_p.find(qn('w:pPr'))
            if old is not None: src_p.remove(old)
            if new_ppr is not None: src_p.insert(0,new_ppr)
            dest[0].addnext(src_p); n=1 if len(ps)==1 and len(dest)==1 else 0
        exp=o.get('expect',1); st='OK' if n==exp else 'MISMATCH'
        if n!=exp: ok=False
        log.append(f"{st}\t{o['op']}\t{n}/{exp}\t{str(o.get('old',o.get('text',o.get('find',''))))[:70]}\t->\t{o.get('new','')[:70]}")
    d.save(dst); return ok
if __name__=='__main__':
    src,dst,opsf=sys.argv[1:4]; log=[]
    ok=run(src,dst,json.load(open(opsf,encoding='utf-8')),log); print('\n'.join(log)); sys.exit(0 if ok else 1)
