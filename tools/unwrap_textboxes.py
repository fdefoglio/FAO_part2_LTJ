"""Comparison copy for Word Compare (decision 106, 10 Nov 2026): every text box in the body is unwrapped into ordinary
paragraphs placed right after its anchor paragraph, and the text-box run is removed. Only for producing a readable
tracked-changes copy; never deliver the output. Usage: unwrap_textboxes.py in.docx out.docx"""
import sys,zipfile,copy
from lxml import etree
W='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
MC='{http://schemas.openxmlformats.org/markup-compatibility/2006}'
src,dst=sys.argv[1:3]
z=zipfile.ZipFile(src); root=etree.fromstring(z.read('word/document.xml'))
n=0
while True:
    tb=next((t for t in root.iter(W+'txbxContent') if not any(a.tag==MC+'Fallback' for a in t.iterancestors())),None)
    if tb is None: break
    run=next(a for a in tb.iterancestors() if a.tag==W+'r')
    anchor=next(a for a in run.iterancestors() if a.tag==W+'p')
    ins=anchor
    boxes=[t for t in run.iter(W+'txbxContent') if not any(a.tag==MC+'Fallback' for a in t.iterancestors())]  # grouped shapes hold several boxes
    for box in boxes:
        for child in list(box):
            if child.tag in (W+'p',W+'tbl'):
                c=copy.deepcopy(child)
                for col in list(c.iter(W+'color')):   # white text was for the dark box; make it readable on the page
                    if (col.get(W+'val') or '').upper() in ('FFFFFF','FFFFFE','F2F2F2'): col.getparent().remove(col)
                for shd in list(c.iter(W+'shd')): shd.getparent().remove(shd)
                ins.addnext(c); ins=c
        n+=1
    run.getparent().remove(run)
with zipfile.ZipFile(dst,'w',zipfile.ZIP_DEFLATED) as zo:
    for it in z.infolist():
        data=etree.tostring(root,xml_declaration=True,encoding='UTF-8',standalone=True) if it.filename=='word/document.xml' else z.read(it.filename)
        zo.writestr(it,data)
print(f'{src}: {n} text boxes unwrapped -> {dst}')
