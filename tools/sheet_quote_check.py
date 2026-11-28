"""Author comment sheet against the delivered file (10 Nov 2026).

Every passage quoted in a row's Position ("…text…") must occur in the delivered DOCX
(body, tables, text boxes, footnotes; non-breaking spaces and curly quotes normalized).
Also lists placeholders in the text ([TITLE NEEDED], [EXPANSION NEEDED], [… to be supplied by
author], [name to be confirmed]) so each can be matched to a row.

Usage: python3 sheet_quote_check.py <delivered.docx> <rows.tsv | rows_dir_with_json>
"""
import sys, os, re, csv, json, glob, zipfile
from lxml import etree

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'


def norm(s):
    s = s.replace(' ', ' ').replace(' ', ' ').replace('’', "'").replace('‘', "'")
    s = s.replace('“', '"').replace('”', '"').replace('–', '-').replace('—', '-')
    return re.sub(r'\s+', ' ', s).strip()


def doc_text(path):
    z = zipfile.ZipFile(path)
    paras = []
    for part in ('word/document.xml', 'word/footnotes.xml', 'word/endnotes.xml'):
        if part not in z.namelist():
            continue
        x = etree.fromstring(z.read(part))
        for p in x.iter(W + 'p'):
            own = []
            for t in p.iter(W + 't'):
                a = t.getparent()
                while a is not None and a.tag != W + 'p':
                    a = a.getparent()
                if a is p:
                    own.append(t.text or '')
            paras.append(''.join(own))
    return paras


def rows(src):
    if os.path.isdir(src):
        for f in sorted(glob.glob(os.path.join(src, '*.json'))):
            d = json.load(open(f, encoding='utf-8'))
            yield os.path.basename(f)[:-5], d.get('position', ''), d.get('issue', '')
    else:
        with open(src, encoding='utf-8-sig') as f:
            for i, r in enumerate(csv.reader(f, delimiter='\t')):
                if i and len(r) > 2:
                    yield r[0], r[1], r[2]


def main():
    docx, src = sys.argv[1:3]
    paras = [norm(p) for p in doc_text(docx)]
    full = '\n'.join(paras)
    bad = 0
    for rid, pos, issue in rows(src):
        for q in re.findall(r'"([^"]{6,})"|“([^”]{6,})”', pos):
            q = q[0] or q[1]
            pieces = [norm(x) for x in re.split(r'…|\.\.\.| \| ', q) if len(norm(x)) >= 6]
            for piece in pieces:
                if piece not in full:
                    bad += 1
                    print(f'NOT FOUND\t{rid}\t{issue[:50]}\t{piece[:90]}')
    ph = re.compile(r'\[(TITLE NEEDED|EXPANSION NEEDED|[^\]]*to be (?:supplied|confirmed) by author|name to be confirmed)[^\]]*\]')
    found = sorted({m.group(0) for p in paras for m in ph.finditer(p)})
    print(f'quotes not found: {bad}')
    print('placeholders in the text:', '; '.join(found) if found else 'none')
    sys.exit(1 if bad else 0)


if __name__ == '__main__':
    main()
