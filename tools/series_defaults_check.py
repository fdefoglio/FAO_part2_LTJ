"""series_defaults_check.py: count the FAO series defaults (FAO_series_defaults.md) in a DOCX (28 Nov 2026).

Read-only. Writes a short report and prints the one-line "confirm defaults" row for the decision table.
Usage: python -I -X utf8 ..\\_tools\\series_defaults_check.py WORK\\REF<epoch>_x.docx [--out PREFLIGHT\\series_defaults_check.md]
Detectors are counts, not verdicts: a non-zero count means "look", and the default stands unless Frans overrides it.
--hits FILE writes every S2 and S9 hit (id <TAB> text), one per line; run_gates.py uses it as the series-defaults gate
(retro row 14, FAO27112026: those hits are Verify items that must be decided before delivery)."""
import argparse, re, sys, zipfile
import docx
from docx.oxml.ns import qn

ap = argparse.ArgumentParser(); ap.add_argument('docx'); ap.add_argument('--out', default='series_defaults_check.md'); ap.add_argument('--hits')
a = ap.parse_args()
d = docx.Document(a.docx)
paras = [p for p in d.paragraphs if p.text.strip()]
body = [p for p in paras if not p.style.name.lower().startswith(('heading', 'toc', 'caption', 'title'))]
txt = '\n'.join(p.text for p in paras)
alltxt = txt + '\n' + '\n'.join(c.text for t in d.tables for r in t.rows for c in r.cells)
rows = []


def add(i, what, n, note=''):
    rows.append((i, what, n, note))


# D1 S1: straight vs curly
add('S1', 'straight quotes/apostrophes (curly: %d)' % sum(alltxt.count(c) for c in '“”‘’'), alltxt.count('"') + alltxt.count("'"))
# D2 S2: serial comma in short lists "a, b, and c"
sc = re.findall(r'\b[\w-]+, [\w-]+, (?:and|or) [\w-]+', txt)
add('S2', 'possible serial comma ("a, b, and c")', len(sc), '; '.join(sc[:3]))
# D3 S4: Box numbering style
bx = re.findall(r'\bBox \d+\.\d+\b', alltxt); bs = re.findall(r'\bBox \d+\b(?!\.\d)', alltxt)
add('S4', 'Box X.Y numbers (consecutive "Box n" mentions: %d)' % len(bs), len(bx), '; '.join(sorted(set(bx))[:4]))
# D4 S5: annex-style numbers
at = re.findall(r'\b(?:Table|Figure|Box) A\d+\.\d+\b', alltxt)
add('S5', 'A-prefix table/figure/box numbers (expected only in annexes)', len(at))
# D5 S6: reference list headings
rh = [p.text.strip() for p in paras if p.style.name.lower().startswith('heading') and re.match(r'(?i)^(\d+\.?\s*)?(references?|bibliography|further reading|reference list|sources)$', p.text.strip())]
add('S6', 'reference-list headings', len(rh), '; '.join(rh))
# D6 S7: deepest heading level, question headings
lv = [int(m.group(1)) for p in paras for m in [re.match(r'(?i)heading\s*(\d)', p.style.name)] if m]
q = [p.text.strip() for p in paras if p.style.name.lower().startswith('heading') and p.text.strip().endswith('?')]
add('S7', 'deepest heading level (max 4 below the title; body starts at Heading 1 or 2)', max(lv) if lv else 0, f'{len(q)} question heading(s)')
# D7 S8: et al. not italic
etal_rom = 0
for p in paras:
    for m in re.finditer(r'et al\.?', p.text):
        pos = 0; ok = False
        for r in p.runs:
            s, e = pos, pos + len(r.text); pos = e
            if s <= m.start() and m.end() <= e and r.italic:
                ok = True
        etal_rom += (not ok)
add('S8', '"et al." not in italic', etal_rom)
# D8 S9: sentences opening with an abbreviation
# abbreviation + lower-case word = a sentence subject ("MSPs are…"); list entries ("ADR – …"), cover lines and FAO/UN are not
sent_ab = [s for p in body for s in re.split(r'(?<=[.!?])\s+', p.text)
           if re.match(r'^(?!FAO\b|UN\b)[A-Z][A-Z0-9+\-]{1,}s?\s+[a-z]', s.strip())]
add('S9', 'sentences opening with an abbreviation', len(sent_ab), '; '.join(s.strip()[:30] for s in sent_ab[:3]))
# D9 S14: bold in running text
b = sum(1 for p in body if any(r.bold for r in p.runs if r.text.strip()) and not all(r.bold for r in p.runs if r.text.strip()))
add('S14', 'running-text paragraphs with bold', b)

L = [f'# Series defaults check: {a.docx}', '', 'Counts only; the defaults in `FAO_series_defaults.md` stand unless Frans overrides one.', '',
     '| ID | What was counted | Count | Note |', '|---|---|---|---|']
L += [f'| {i} | {w} | {n} | {note.replace("|", "/")} |' for i, w, n, note in rows]
open(a.out, 'w', encoding='utf-8').write('\n'.join(L) + '\n')
if a.hits:
    with open(a.hits, 'w', encoding='utf-8', newline='\n') as h:
        for s in sc:
            h.write('S2\t' + ' '.join(s.split()) + '\n')
        for s in sent_ab:
            h.write('S9\t' + ' '.join(s.split()) + '\n')
hits = [f'{i} {n}' for i, w, n, _ in rows if n and i in ('S1', 'S2', 'S4', 'S8', 'S9', 'S14')]
print('Series defaults: confirm S1–S24 (FAO_series_defaults.md). Counts to fix under them: ' + (', '.join(hits) or 'none') + f'. Details: {a.out}')
