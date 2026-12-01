"""fao_extra_checks.py: FAO-only checks for the pre-export clean-up (27 Nov 2026, job FAO27112026).

Runs beside the thesis preflight (preflight_docx.py) and covers what it does not, for FAO products:
  E1 heading-styled paragraph that is a caption ("Table 3: ...", "Figure 2. ...", "Box 1 ...") -> proposed: Caption
  E2 direct run formatting on headings (bold, size, colour, font): Word copies it into ToC entries
     (dissertation-standardisation, pipeline.md, stage 3)                                            -> report
  E3 numbering gaps and level jumps in numbered headings (1.2 -> 1.4, 2.2 -> 2.2.2)                   -> author row
  E4 text boxes: unique boxes (mc:Choice copy), first words; FAO keeps them and edits them separately  -> plan
  E5 ToC field with a cached result: refresh after the clean-up (stale-cache trap)                     -> report
  E6 bold in running text (FAOSTYLE 9.2): count only; removed at Phase 9 with bold_cleanup.py         -> report
  E7 abbreviation list entries: format "ABBR<sep>Full name", separator used, alphabetical order       -> report
  E8 paragraph with text but no letter or digit (stray ".", "–", "*"), body, tables, text boxes        -> report
  E11 zero-width characters U+200B, U+200C, U+200D, U+FEFF in body, notes and text boxes              -> report
     (E8 and E11: 30 Nov 2026, FAO27112026 D15, D16, E07: three U+200B reached the final check)

  Dry run:  python fao_extra_checks.py IN.docx --out fao_extra_report.md --approvals fao_extra_approvals.csv
  Apply:    python fao_extra_checks.py IN.docx --apply --approved fao_extra_approvals.csv --output OUT.docx
            (applies approved E1 rows only: style change, text untouched; verifies text unchanged)
"""
import argparse, csv, os, re, sys, zipfile
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import hp_checks  # G5/G6 of the JWGD final check, detection only (decision 28)
import docx
from docx.oxml.ns import qn

MC = '{http://schemas.openxmlformats.org/markup-compatibility/2006}'
CAPTION = re.compile(r'^\s*(Table|Figure|Box|Map|Graph|Chart|Annex table)\s+[A-Z]?\d+(\.\d+)*\s*[:.–—-]?\s', re.I)
NUM = re.compile(r'^\s*(\d+(?:\.\d+)*)\.?\s+\S')


def headings(d):
    for i, p in enumerate(d.paragraphs):
        if p.style.name.lower().startswith('heading'):
            yield i, p


def e1(d):
    rows = []
    for i, p in headings(d):
        if p.text.strip() and CAPTION.match(p.text):
            cap = 'Caption' if 'Caption' in [s.name for s in d.styles] else None
            rows.append(dict(type='E1 caption styled as heading', para=i, style=p.style.name,
                             proposed=cap or 'Caption (style missing: add in Word)', text=p.text.strip()[:120], approve=''))
    return rows


def e2(d):
    out = []
    for i, p in headings(d):
        for r in p.runs:
            rp = r._r.rPr
            if rp is None or not r.text.strip():
                continue
            tags = {c.tag.split('}')[1] for c in rp}
            bad = tags & {'b', 'sz', 'color', 'rFonts', 'i', 'caps', 'u'}
            if bad:
                out.append((i, p.style.name, ','.join(sorted(bad)), p.text.strip()[:70]))
                break
        # a heading promoted from List Paragraph keeps its bullet or list number (FAO27112026, 27 Nov 2026)
        ppr = p._p.pPr
        if ppr is not None and ppr.find(qn('w:numPr')) is not None and not re.match(r'^\s*\d', p.text):
            out.append((i, p.style.name, 'list numbering (bullet?)', p.text.strip()[:70]))
    return out


def e3(d):
    out, prev = [], None
    for i, p in headings(d):
        m = NUM.match(p.text)
        if not m:
            continue
        cur = [int(x) for x in m.group(1).split('.')]
        if prev:
            # next number at some level k (deeper levels restart at 1), or the first child of prev
            ok = cur == prev + [1] or any(
                cur[:k] == prev[:k] and len(cur) > k and cur[k] == prev[k] + 1 and all(x == 1 for x in cur[k + 1:])
                for k in range(len(prev)))
            if not ok:
                out.append((i, '.'.join(map(str, prev)), '.'.join(map(str, cur)), p.text.strip()[:70]))
        prev = cur
    return out


def e4(path):
    xml = zipfile.ZipFile(path).read('word/document.xml')
    from lxml import etree
    root = etree.fromstring(xml)
    boxes = []
    for tb in root.iter(qn('w:txbxContent')):
        if any(a.tag == MC + 'Fallback' for a in tb.iterancestors()):
            continue
        t = ''.join(x.text or '' for x in tb.iter(qn('w:t')))
        boxes.append((len(t.split()), t[:80]))
    fallback = sum(1 for tb in root.iter(qn('w:txbxContent')) if any(a.tag == MC + 'Fallback' for a in tb.iterancestors()))
    return boxes, fallback


def e5(path):
    xml = zipfile.ZipFile(path).read('word/document.xml').decode('utf8')
    return bool(re.search(r'instrText[^>]*>\s*TOC\s', xml)), len(re.findall(r'PAGEREF _Toc', xml))


def e6(d):
    n = 0
    for p in d.paragraphs:
        if p.style.name.lower().startswith(('heading', 'caption', 'toc', 'title')):
            continue
        runs = [r for r in p.runs if r.text.strip()]
        if runs and any(r.bold for r in runs) and not all(r.bold for r in runs):
            n += 1
    return n


def e7(d):
    on, rows = False, []
    for p in d.paragraphs:
        if p.style.name.lower().startswith('heading'):
            on = bool(re.match(r'^(Abbreviations|Acronyms|Abbreviations and acronyms)$', p.text.strip(), re.I))
            continue
        if on and p.text.strip():
            m = re.match(r'^(\S+)\s*(\t|–|—|-|:)\s*(.+)$', p.text.strip())
            rows.append((m.group(1), repr(m.group(2)), m.group(3)[:50]) if m else (p.text.strip()[:20], 'no separator', ''))
    if not rows:            # list kept in a table
        for t in d.tables:
            cells = [[c.text.strip() for c in r.cells] for r in t.rows]
            if cells and len(cells[0]) >= 2 and all(re.match(r'^[A-Z][A-Za-z0-9\-&/]*$', r[0] or 'x') for r in cells[:5]):
                rows = [(r[0], 'table', r[1][:50]) for r in cells]
                break
    keys = [r[0] for r in rows]
    unsorted = [k for a, k in zip(keys, keys[1:]) if k.lower() < a.lower()]
    return rows, unsorted


ZW = {'\u200b': 'U+200B', '\u200c': 'U+200C', '\u200d': 'U+200D', '\ufeff': 'U+FEFF'}
W_ = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'


def _xml_paras(path):
    """(part, paragraph text) for every paragraph in the body (tables and text boxes included) and the notes."""
    from lxml import etree
    out = []
    with zipfile.ZipFile(path) as z:
        for name in ('word/document.xml', 'word/footnotes.xml', 'word/endnotes.xml'):
            try:
                root = etree.fromstring(z.read(name))
            except KeyError:
                continue
            seen = set()
            for p in root.iter(W_ + 'p'):
                if p.getparent() is not None and p.getparent().tag.endswith('}fallback') or any(a.tag == '{http://schemas.openxmlformats.org/markup-compatibility/2006}Fallback' for a in p.iterancestors()):
                    continue  # VML fallback copy of a text box: counted once, in mc:Choice
                t = ''.join(e.text or '' for e in p.iter(W_ + 't') if next(e.iterancestors(W_ + 'p')) is p)
                has_obj = any(True for _ in p.iter(W_ + 'drawing', '{urn:schemas-microsoft-com:vml}shape', W_ + 'object'))
                out.append((name.split('/')[-1][:-4], t, has_obj))
    return out


def e8(path):
    """Paragraphs with text but no letter or digit (and no picture or object)."""
    return [(part, t) for part, t, obj in _xml_paras(path)
            if t.strip() and not obj and not any(ch.isalnum() for ch in t)]


def e11(path):
    """Zero-width characters: (part, code, paragraph text)."""
    out = []
    for part, t, _ in _xml_paras(path):
        for ch, code in ZW.items():
            out += [(part, code, t)] * t.count(ch)
    return out


def report(args):
    d = docx.Document(args.docx)
    r1, r2, r3 = e1(d), e2(d), e3(d)
    boxes, fb = e4(args.docx)
    toc, pagerefs = e5(args.docx)
    bold = e6(d)
    abbr, unsorted = e7(d)
    r8, r11 = e8(args.docx), e11(args.docx)
    L = [f'# FAO extra checks: {args.docx}', '', 'Dry run: nothing changed.', '',
         f'## E1 Captions styled as headings ({len(r1)}): proposals in the approvals sheet', '']
    L += [f'- ¶{r["para"]} {r["style"]} → {r["proposed"]}: "{r["text"]}"' for r in r1] or ['- none']
    L += ['', f'## E2 Direct formatting on headings ({len(r2)}): leaks into the ToC; clear in Word or with run_format_normalise.py', '']
    L += [f'- ¶{i} {s} [{t}]: "{x}"' for i, s, t, x in r2] or ['- none']
    L += ['', f'## E3 Numbering gaps or jumps in numbered headings ({len(r3)}): author rows, not clean-up', '']
    L += [f'- ¶{i}: {a} → {b}: "{x}"' for i, a, b, x in r3] or ['- none']
    L += ['', f'## E4 Text boxes: {len(boxes)} unique (+{fb} VML fallback copies). FAO keeps them: edit each as its own small text and write back to both copies (csv_to_docx_all.py / para_ops.py).', '']
    L += [f'- {w} words: "{t}"' for w, t in boxes] or ['- none']
    L += ['', f'## E5 ToC field: {"yes" if toc else "no"}; cached entries with page links: {pagerefs}. ' +
          ('Refresh after the clean-up (update_lists.py --check, or F9 on the ToC only).' if toc else ''), '',
          f'## E6 Paragraphs with bold inside running text: {bold} (FAOSTYLE §9.2; removed at Phase 9 with bold_cleanup.py, after the edit)', '',
          f'## E7 Abbreviations list: {len(abbr)} entries; not alphabetical at: {", ".join(unsorted) or "none"}', '']
    seps = sorted({s for _, s, _ in abbr})
    L += [f'- separators used: {", ".join(seps) or "n/a"}']
    L += ['', f'## E8 Paragraphs with text but no letter or digit ({len(r8)}): delete in the clean-up, or keep if deliberate', '']
    L += [f'- {part}: {t.strip()[:40]!r}' for part, t in r8] or ['- none']
    L += ['', f'## E11 Zero-width characters ({len(r11)}): remove in the clean-up (Word shows nothing; they split words for search and spellcheck)', '']
    L += [f'- {part}: {code} in "' + ''.join('⟦' + ZW[c] + '⟧' if c in ZW else c for c in t)[:120] + '"' for part, code, t in r11] or ['- none']
    # E9 pronouns (G5) and E10 headings (G6, numbering gaps, level jumps): one table, detection only
    pr = hp_checks.pronouns(d)
    hd = hp_checks.headings(d) + hp_checks.numbering_gaps(d) + hp_checks.level_jumps(d)
    fnd = [('E9 first-person pronoun', x['para'], x['text'], f'"{x["word"]}" in {x["where"]}', 'editor row: name the actor the text already names (001NM1); author row if the actor is unclear') for x in pr]
    fnd += [('E10 heading', i, t, r, route) for i, r, t, route in hd]
    L += ['', f'## E9 First-person pronouns outside quotations and the reference list ({len(pr)}): detection only', '']
    L += [f'- {x["where"]} ¶{x["para"]}: "{x["word"]}" in "{x["text"]}"' for x in pr] or ['- none']
    L += ['', f'## E10 Heading rules, numbering and levels ({len(hd)}): detection only, wording is an editor row (G6)', '']
    by_rule = {}
    for i, r, t, route in hd:
        by_rule.setdefault(r.split(' (')[0], []).append((i, r, t))
    for rule, items in sorted(by_rule.items()):
        L += [f'- **{rule}** ({len(items)}): ' + '; '.join(f'¶{i} "{t[:50]}"' for i, r, t in items[:6]) + (' …' if len(items) > 6 else '')]
    with open(os.path.splitext(args.out)[0] + '_heading_pronoun.csv', 'w', encoding='utf-8-sig', newline='') as f:
        w = csv.writer(f, delimiter='\t', quoting=csv.QUOTE_ALL)
        w.writerow(['ID', 'Check', 'Para', 'Text', 'Finding', 'Route', 'Decision'])
        for n, (chk, i, t, fi, route) in enumerate(fnd, 1):
            w.writerow([f'HP{n:03d}', chk, '' if i is None else i, t, fi, route, ''])
    open(args.out, 'w', encoding='utf-8').write('\n'.join(L) + '\n')
    with open(args.approvals, 'w', encoding='utf-8-sig', newline='') as f:
        w = csv.DictWriter(f, fieldnames=['type', 'para', 'style', 'proposed', 'text', 'approve'])
        w.writeheader()
        w.writerows(r1)
    print(f'E1 {len(r1)} | E2 {len(r2)} | E3 {len(r3)} | E4 {len(boxes)} boxes | E5 ToC {toc} | E6 {bold} | E7 {len(abbr)} entries, {len(unsorted)} out of order')
    print(f'E8 no letter or digit {len(r8)} | E11 zero-width characters {len(r11)}')
    print(f'E9 pronouns {len(pr)} | E10 heading findings {len(hd)} (numbering gaps {len(hp_checks.numbering_gaps(d))}, level jumps {len(hp_checks.level_jumps(d))})')
    print(f'Report: {args.out}\nApprovals: {args.approvals}')


def apply(args):
    d = docx.Document(args.docx)
    before = [p.text for p in d.paragraphs]
    rows = [r for r in csv.DictReader(open(args.approved, encoding='utf-8-sig')) if r['approve'].strip().lower() in ('y', 'yes', 'approve')]
    done = 0
    for r in rows:
        # match by text, not index: the thesis preflight removes empty paragraphs first, so indexes shift
        hits = [p for p in d.paragraphs if p.style.name.lower().startswith('heading') and p.text.strip() == r['text'].strip()]
        if len(hits) != 1:
            print(f'SKIPPED ¶{r["para"]}: {len(hits)} heading(s) with this text'); continue
        p = hits[0]
        p.style = d.styles[r['proposed']]
        done += 1
    d.save(args.output)
    after = [p.text for p in docx.Document(args.output).paragraphs]
    if after != before:
        print('FAILED: paragraph text changed'); sys.exit(1)
    print(f'Applied {done} of {len(rows)} approved rows; text verified unchanged. Wrote {args.output}')


if __name__ == '__main__':
    a = argparse.ArgumentParser()
    a.add_argument('docx'); a.add_argument('--out', default='fao_extra_report.md')
    a.add_argument('--approvals', default='fao_extra_approvals.csv')
    a.add_argument('--apply', action='store_true'); a.add_argument('--approved'); a.add_argument('--output')
    a = a.parse_args()
    apply(a) if a.apply else report(a)
