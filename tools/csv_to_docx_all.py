"""csv_to_docx.py over every paragraph of the document body: top-level, table cells at any depth
(nested boxes), text boxes (both copies Word keeps: mc:Choice and the VML mc:Fallback), plus
headers and footers. Each paragraph is visited once (python-docx repeats merged cells and skips
nested tables). Usage: python3 csv_to_docx_all.py --csv edits.csv --docx in.docx --output out.docx"""
import sys,os
sys.path.insert(0,os.path.dirname(os.path.abspath(__file__)))
import csv_to_docx as C
from docx.text.paragraph import Paragraph
from docx.oxml.ns import qn
def all_paragraphs(doc):
    for p in doc.element.body.iter(qn('w:p')): yield Paragraph(p,doc.part)
    for s in doc.sections:
        for part in (s.header,s.footer):
            if part:
                for p in part.paragraphs: yield p
C.all_paragraphs=all_paragraphs
if __name__=='__main__': C.main()
