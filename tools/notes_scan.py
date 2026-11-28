import sys,glob,zipfile,re
from lxml import etree
W='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
MC='{http://schemas.openxmlformats.org/markup-compatibility/2006}'
def scan(f):
    z=zipfile.ZipFile(f); d=etree.fromstring(z.read('word/document.xml')); out=[]
    for p in d.iter(W+'p'):
        if any(a.tag==MC+'Fallback' for a in p.iterancestors()): continue
        seq=[]
        for e in p.iter(W+'t',W+'footnoteReference',W+'endnoteReference'):
            par=e
            # own paragraph only
            q=e.getparent()
            while q is not None and q.tag!=W+'p': q=q.getparent()
            if q is not p: continue
            seq.append(('T',e.text or '') if e.tag==W+'t' else ('N',e.get(W+'id')))
        txt=''; marks=[]
        for k,v in seq:
            if k=='T': txt+=v
            else: marks.append((len(txt),v)); txt+='⁣'
        for pos,fid in marks:
            after=txt[pos+1:pos+3]; before=txt[max(0,pos-2):pos]
            if re.match(r'\s*[.,;:!?]',after) and not re.match(r'\s*\.\.\.',after):
                out.append(('BEFORE-PUNCT',fid,txt[max(0,pos-60):pos]+'[^]'+txt[pos+1:pos+25]))
            elif re.match(r'\s*[–—]',after):
                pass  # en dash: note before the dash is correct
            elif before.endswith(' '):
                out.append(('SPACE-BEFORE',fid,txt[max(0,pos-60):pos]+'[^]'+txt[pos+1:pos+25]))
    return out
for f in sorted(glob.glob(sys.argv[1])):
    r=scan(f); print('==',f.split('/')[-2] if '/' in f else f,len(r))
    for x in r: print('  ',x[0],'id',x[1],'|',x[2].replace('⁣','[^]'))
