"""series_defaults_check.py: count the FAO series defaults (FAO_series_defaults.md) in a DOCX (28 Nov 2026).

Read-only. Writes a short report and prints the one-line "confirm defaults" row for the decision table.
Usage: python -I -X utf8 ..\\_tools\\series_defaults_check.py WORK\\REF<epoch>_x.docx [--out PREFLIGHT\\series_defaults_check.md]
Detectors are counts, not verdicts: a non-zero count means "look", and the default stands unless Frans overrides it.
--hits FILE writes every S2 and S9 hit (id <TAB> text), one per line; run_gates.py uses it as the series-defaults gate
(retro row 14, FAO27112026: those hits are Verify items that must be decided before delivery).
S2 and S9 skip reference lists and text inside quotation marks; S9 skips a heading (or an all-bold heading line in Normal)
that opens with an abbreviation listed in job_config.json "heading_abbr_exceptions" (--job-config; VGGT D10). Body
hits are printed and written first (retro row 6, VGGT)."""
import argparse, json, os, re, sys, zipfile
import docx
from docx.oxml.ns import qn

ap = argparse.ArgumentParser(); ap.add_argument('docx'); ap.add_argument('--out', default='series_defaults_check.md'); ap.add_argument('--hits')
ap.add_argument('--job-config', help='job_config.json; "heading_abbr_exceptions": abbreviations allowed to open a heading (VGGT D10)')
a = ap.parse_args()
cfg = json.load(open(a.job_config, encoding='utf-8')) if a.job_config and os.path.exists(a.job_config) else {}
HAX = set(cfg.get('heading_abbr_exceptions') or (cfg.get('gates') or {}).get('heading_abbr_exceptions') or [])
d = docx.Document(a.docx)
paras = [p for p in d.paragraphs if p.text.strip()]
body = [p for p in paras if not p.style.name.lower().startswith(('heading', 'toc', 'caption', 'title'))]
txt = '\n'.join(p.text for p in paras)
alltxt = txt + '\n' + '\n'.join(c.text for t in d.tables for r in t.rows for c in r.cells)

# retro row 6 (VGGT): S2 and S9 read prose only. Reference lists (from a References / Bibliography / Further reading
# heading to the next heading) and text inside quotation marks are verbatim titles and quotations, not house style.
REFHEAD = re.compile(r'(?i)^(\d+\.?\s*)?(references?|bibliography|further reading|reference list|selected references|sources)$')
def is_head(p): return p.style.name.lower().startswith(('heading', 'title'))
def pseudo_head(p):  # a short all-bold line without a full stop (a heading set in Normal)
    rs = [r for r in p.runs if r.text.strip()]
    return bool(rs) and all(r.bold for r in rs) and len(p.text.split()) <= 12 and not p.text.rstrip().endswith('.')
in_refs = False; refpara = set()
for p in paras:
    if (is_head(p) or pseudo_head(p)) and REFHEAD.match(p.text.strip()):
        in_refs = True; continue
    if is_head(p):
        in_refs = False
    if in_refs:
        refpara.add(id(p))
QUOTED = re.compile(r'“[^”]*”|"[^"]*"|‘[^’]{12,}’')
def prose(p): return QUOTED.sub(' “…” ', p.text)
def rank(p): return 1 if p.style.name.lower().startswith(('heading', 'toc', 'caption', 'title')) else 0  # body hits first
rows = []


def add(i, what, n, note=''):
    rows.append((i, what, n, note))


# D1 S1: straight vs curly
add('S1', 'straight quotes/apostrophes (curly: %d)' % sum(alltxt.count(c) for c in '“”‘’'), alltxt.count('"') + alltxt.count("'"))
# D2 S2: serial comma in short lists "a, b, and c"
sc = [s for _, s in sorted(((rank(p), s) for p in paras if id(p) not in refpara
                            for s in re.findall(r'\b[\w-]+, [\w-]+, (?:and|or) [\w-]+', prose(p))), key=lambda x: x[0])]
add('S2', 'possible serial comma ("a, b, and c"; reference lists and quotations skipped)', len(sc), '; '.join(sc[:3]))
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
# a heading (or a bold heading line in Normal) opening with an abbreviation the job exempted is skipped (VGGT D10)
def exempt(p, s):
    m = re.match(r'^([A-Z][A-Z0-9+\-]{1,})', s.strip())
    return bool(m) and m.group(1) in HAX and (is_head(p) or pseudo_head(p))
sent_ab = [s for p in body if id(p) not in refpara for s in re.split(r'(?<=[.!?])\s+', prose(p))
           if re.match(r'^(?!FAO\b|UN\b)[A-Z][A-Z0-9+\-]{1,}s?\s+[a-z]', s.strip()) and not exempt(p, s)]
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
for s in sc:
    print('S2 hit:', ' '.join(s.split()))
for s in sent_ab:
    print('S9 hit:', ' '.join(s.split())[:100])
hits = [f'{i} {n}' for i, w, n, _ in rows if n and i in ('S1', 'S2', 'S4', 'S8', 'S9', 'S14')]
print('Series defaults: confirm S1–S24 (FAO_series_defaults.md). Counts to fix under them: ' + (', '.join(hits) or 'none') + f'. Details: {a.out}')
