"""Extract every text unit from a DOCX, tagged by where it lives."""
import zipfile, re
from lxml import etree
W='http://schemas.openxmlformats.org/wordprocessingml/2006/main'
MC='http://schemas.openxmlformats.org/markup-compatibility/2006'
A='http://schemas.openxmlformats.org/drawingml/2006/main'
WP='http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
ns={'w':W,'mc':MC,'a':A,'wp':WP}
def ptext(p):
    out=[]
    for el in p.iter():
        if el.tag==f'{{{W}}}t': out.append(el.text or '')
        elif el.tag==f'{{{W}}}tab': out.append(' ')
        elif el.tag in (f'{{{W}}}br',f'{{{W}}}cr'): out.append(' ')
        elif el.tag==f'{{{W}}}txbxContent': break
    return ''.join(out)
def own_text(p):
    # text of p excluding any nested text box content and excluding mc:Fallback
    out=[]
    def walk(e):
        for c in e:
            t=c.tag
            if t==f'{{{MC}}}Fallback' or t==f'{{{W}}}txbxContent' or t==f'{{{W}}}delText': continue
            if t==f'{{{W}}}t': out.append(c.text or '')
            elif t in (f'{{{W}}}tab',f'{{{W}}}br',f'{{{W}}}cr'): out.append(' ')
            walk(c)
    walk(p); return re.sub(r'\s+',' ',''.join(out)).strip()
def in_fallback(e):
    while e is not None:
        if e.tag==f'{{{MC}}}Fallback': return True
        e=e.getparent()
    return False
def where(p):
    tags=[]; e=p.getparent()
    while e is not None:
        if e.tag==f'{{{W}}}txbxContent': tags.append('textbox')
        elif e.tag==f'{{{W}}}tc': tags.append('table')
        e=e.getparent()
    return tags
def units(path):
    z=zipfile.ZipFile(path); res=[]
    for name in z.namelist():
        if not name.endswith('.xml'): continue
        kind=None
        if name=='word/document.xml': kind='body'
        elif re.match(r'word/footnotes\.xml',name): kind='footnote'
        elif re.match(r'word/endnotes\.xml',name): kind='endnote'
        elif re.match(r'word/(header|footer)\d*\.xml',name): kind='header/footer'
        elif re.match(r'word/comments\.xml',name): kind='comment'
        elif name.startswith('word/diagrams/data'): kind='smartart'
        elif name.startswith('word/charts/chart'): kind='chart'
        if not kind: continue
        root=etree.fromstring(z.read(name))
        if kind in ('smartart','chart'):
            for p in root.iter(f'{{{A}}}p'):
                t=re.sub(r'\s+',' ',''.join(x.text or '' for x in p.iter(f'{{{A}}}t'))).strip()
                if t: res.append((kind,t))
            continue
        for p in root.iter(f'{{{W}}}p'):
            if in_fallback(p): continue
            t=own_text(p)
            if not t: continue
            w=where(p)
            k=kind
            if 'textbox' in w: k=kind+'/textbox'
            elif 'table' in w: k=kind+'/table'
            res.append((k,t))
        # alt text on images
        if kind=='body':
            for d in root.iter(f'{{{WP}}}docPr'):
                if in_fallback(d): continue
                ds=(d.get('descr') or '').strip()
                if ds: res.append(('image alt text',ds))
    return res
