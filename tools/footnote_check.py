"""Compare every footnote of a delivered DOCX with the edit master, using editor_tool's own [^N] -> Word id map.
Usage: python3 footnote_check.py <original.docx> <master.md> <delivered.docx>"""
import sys,os,re,zipfile,unicodedata
sys.path.insert(0,r'D:\Git\conling-thesis-tools\thesis')  # editor_tool v3.4 (Research-LE, 27 Nov 2026; VGGT used v3.2 from the job folder)
import docx, editor_tool as ET
from lxml import etree
W='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
orig,md,deliv=sys.argv[1:4]
ctx=ET.scan_document(docx.Document(orig),ET.read_footnotes_xml(orig))[0]
seq2id={s:f for f,s in ctx.fn_seq_map.items()}
def fns(p):
    r=etree.fromstring(zipfile.ZipFile(p).read('word/footnotes.xml'))
    return {f.get(W+'id'):' '.join(''.join(t.text or '' for t in q.iter(W+'t')) for q in f.iter(W+'p')) for f in r.iter(W+'footnote')}
def n(s):
    s=unicodedata.normalize('NFKC',s); s=s.replace('[SPECIAL]','').replace('*','')
    s=re.sub(r'\\(.)',r'\1',s); s=re.sub(r'\[\^\d+\.\d+\]:\s*','',s); return re.sub(r'\s+',' ',s).strip()
mdtxt=open(md,encoding='utf-8').read()
mdf={int(m.group(1)):m.group(2) for m in re.finditer(r'^\[\^(\d+)\]:?\s*(.*?)(?=^\[\^\d+\]:|^<!--|\Z)',mdtxt,re.M|re.S)}
D=fns(deliv); bad=0
for seq in sorted(mdf):
    fid=seq2id[seq]; ok=n(mdf[seq])==n(D.get(fid,''))
    bad+=not ok
    print(f"[^{seq}] -> Word fn {fid}: {'OK' if ok else 'DIFF'}" + ('' if ok else f"\n   master: {n(mdf[seq])[:140]}\n   docx  : {n(D.get(fid,''))[:140]}"))
print(f"{len(mdf)} footnotes, {bad} differ" if bad else f"{len(mdf)} footnotes, all match the master")
sys.exit(1 if bad else 0)
