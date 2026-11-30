"""Uniform footnote text size and font (10 Nov 2026). Every text run in word/footnotes.xml (not the note
reference mark) gets the dominant size of the client original's footnotes (default 8 pt = sz 16).
Font: every text run gets the body font (default Calibri; theme fonts such as Aptos removed).
Usage: python3 footnote_format.py in.docx out.docx [--size 16] [--font Calibri] [--dry]"""
import sys,zipfile,shutil,collections,re
from lxml import etree
W='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
src,dst=sys.argv[1:3]; dry='--dry' in sys.argv
size=sys.argv[sys.argv.index('--size')+1] if '--size' in sys.argv else '16'
font=sys.argv[sys.argv.index('--font')+1] if '--font' in sys.argv else 'Calibri'
z=zipfile.ZipFile(src); fn=etree.fromstring(z.read('word/footnotes.xml'))
ORDER=['rStyle','rFonts','b','bCs','i','iCs','caps','smallCaps','strike','dstrike','outline','shadow','emboss','imprint','noProof','snapToGrid','vanish','webHidden','color','spacing','w','kern','position','sz','szCs','highlight','u','effect','bdr','shd','fitText','vertAlign','rtl','cs','em','lang','eastAsianLayout','specVanish','oMath']
def setv(rp,tag,val):
    e=rp.find(W+tag)
    if e is None:
        e=rp.makeelement(W+tag,{}); i=ORDER.index(tag)
        later=[c for c in rp if etree.QName(c).localname in ORDER and ORDER.index(etree.QName(c).localname)>i]
        later[0].addprevious(e) if later else rp.append(e)
    old=e.get(W+'val'); e.set(W+'val',val); return old
log=collections.Counter()
for n in fn.findall(W+'footnote'):
    if int(n.get(W+'id'))<1: continue
    for r in n.iter(W+'r'):
        rp=r.find(W+'rPr')
        if rp is None:
            if not r.findall(W+'t'): continue
            rp=r.makeelement(W+'rPr',{}); r.insert(0,rp)
        rs=rp.find(W+'rStyle')
        if rs is not None and 'FootnoteReference' in (rs.get(W+'val') or ''):
            f=rp.find(W+'rFonts')  # the note number keeps its size but takes the body font
            if f is not None and any(etree.QName(a).localname.lower().endswith('theme') for a in f.attrib):
                log['note number font->'+font]+=1
                if not dry:
                    for a in list(f.attrib): del f.attrib[a]
                    for k in ('ascii','hAnsi','cs'): f.set(W+k,font)
            continue
        if not r.findall(W+'t'): continue  # spaces count too: a 12 pt space changes the line height
        if rp.find(W+'vertAlign') is not None and rp.find(W+'vertAlign').get(W+'val')=='superscript' and not r.findall(W+'t'): continue
        e=rp.find(W+'sz'); old=e.get(W+'val') if e is not None else 'style'
        if old!=size: log[f'{old}->{size}']+=1
        f=rp.find(W+'rFonts'); cur=(f.get(W+'ascii') if f is not None else None)
        if cur!=font or (f is not None and any(k.lower().endswith('theme') for k in [etree.QName(a).localname for a in f.attrib])): log[f'font {cur or "theme/style"}->{font}']+=1
        if not dry:
            setv(rp,'sz',size); setv(rp,'szCs',size)
            f=rp.find(W+'rFonts')
            if f is None:
                setv(rp,'rFonts',font); f=rp.find(W+'rFonts')
            for a in list(f.attrib):
                if etree.QName(a).localname.lower().endswith('theme') or etree.QName(a).localname in ('eastAsia','val'): del f.attrib[a]
            for k in ('ascii','hAnsi','cs'): f.set(W+k,font)
for para in [q for n in fn.findall(W+'footnote') if int(n.get(W+'id'))>=1 for q in n.iter(W+'p')]:  # paragraph marks: a 12 pt mark can raise the height of the note's last line
    pm=para.find(W+'pPr')
    if pm is None: pm=para.makeelement(W+'pPr',{}); para.insert(0,pm)
    rp=pm.find(W+'rPr')
    if rp is None:
        if dry: log['paragraph mark size->'+size]+=1; continue
        rp=pm.makeelement(W+'rPr',{}); ch=pm.find(W+'pPrChange'); ch.addprevious(rp) if ch is not None else pm.append(rp)
    f=rp.find(W+'rFonts')
    if f is not None and any(etree.QName(a).localname.lower().endswith('theme') for a in f.attrib):
        log['paragraph mark font->'+font]+=1
        if not dry:
            for a in list(f.attrib): del f.attrib[a]
            for k in ('ascii','hAnsi','cs'): f.set(W+k,font)
    e=rp.find(W+'sz')
    if e is None or e.get(W+'val')!=size:
        log['paragraph mark size->'+size]+=1
        if not dry: setv(rp,'sz',size); setv(rp,'szCs',size)
for para in [q for n in fn.findall(W+'footnote') if int(n.get(W+'id'))>=1 for q in n.iter(W+'p')]:  # every note paragraph in the Footnote Text style (30 Nov 2026)
    pm=para.find(W+'pPr')
    if pm is None: pm=para.makeelement(W+'pPr',{}); para.insert(0,pm)
    st=pm.find(W+'pStyle')
    if st is None or st.get(W+'val')!='FootnoteText':
        log['paragraph style->FootnoteText']+=1
        if not dry:
            if st is None: st=pm.makeelement(W+'pStyle',{}); pm.insert(0,st)
            st.set(W+'val','FootnoteText')
print(dict(log))
if not dry:
    zo=zipfile.ZipFile(dst,'w',zipfile.ZIP_DEFLATED)
    for it in z.infolist():
        zo.writestr(it, etree.tostring(fn,xml_declaration=True,encoding='UTF-8',standalone=True) if it.filename=='word/footnotes.xml' else z.read(it.filename))
    zo.close()
