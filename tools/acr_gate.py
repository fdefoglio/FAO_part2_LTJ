r"""acr_gate.py: the abbreviation gate on a delivered DOCX (30 Nov 2026, FAO27112026 retro row 13; E02-E06, E19:
15 list entries deleted and 6 definitions removed in v04, none caught by a gate before Phase 10).

Fails (exit 1) on:
  A  a list entry that is not used in the body, tables, text boxes or notes (the list itself does not count)
  B  a list that is not in alphabetical order
Lists for a human read (Verify; they fail only with --strict):
  C  "(ABBR)" defined in a chapter or box (series default S10 scope) and not used again in that scope
  D  a list expansion that differs from the expansion in front of "(ABBR)" in the body. Accepted: case, plural, "the",
     a bracketed translation in the list used in the body ("Unidad ... (Rural Planning Unit)"), and up to two extra
     words at the end of the list form (a country: "Technical Working Group Sierra Leone").
C and D stay Verify until a job's rulings show they can gate: on FAO27112026 v08 (delivered) they still list 4 items.
FAO and COVID-19 and the job's skip_acronyms (job_config.json) are exempt. Chapter = --top style (default from
job_config.json chapter_style[main_folder], else Heading 1); each box table ("Box ..."/"Case example ...") and each
text box is its own scope; a footnote takes the scope of the paragraph that cites it.

--ops FILE writes para_ops ops for what a script can fix safely: delete the unused list entries (A) and move the
entries into alphabetical order (B). C and D need wording and are listed only. Dry-run the ops in a word_round round.

Usage: python -I -X utf8 acr_gate.py X.docx [--top "Heading 1"] [--ops acr_ops.json] [--verified decided.txt]
--verified: one finding line per line (as printed, from the code onwards) that Frans has decided; those do not fail."""
import argparse, collections, json, os, re, sys
import docx
from docx.oxml.ns import qn

LIST_HEAD = re.compile(r'^(abbreviations|acronyms|abbreviations and acronyms|acronyms and abbreviations)$', re.I)
# "ABBR – expansion", "CSO(s) – ...", "UN DESA – ...", "ENDA Pronat – ...", "ABBR<TAB>...", "ABBR: ..."
ENTRY = re.compile(r'^\s*([A-Z][^\t:–—]{0,24}?)\s*(?:\t|\s[–—-]\s|:\s)\s*(.+?)\s*$')


def base(key):
    """List key without a plural marker: "CSO(s)" -> "CSO"."""
    return re.sub(r'\(s\)$', '', key.strip())
DEF = re.compile(r'\(([A-Z][A-Za-z0-9+&\-]*[A-Z0-9+])(s?)\)')
EXEMPT = {'FAO', 'COVID-19', 'COVID'}


def ptext(el):
    """Own text of a paragraph, excluding text boxes anchored in it."""
    out = []
    for t in el.iter(qn('w:t')):
        a = t.getparent()
        while a is not None and a.tag not in (qn('w:p'), qn('w:txbxContent')):
            a = a.getparent()
        if a is el:
            out.append(t.text or '')
    return ''.join(out)


def norm_words(s):
    s = re.sub(r'\([^)]*\)', ' ', s)                       # translation or note in brackets
    s = s.casefold().replace('’', "'")
    s = re.sub(r'[-–—/,]', ' ', s)
    w = [x for x in re.findall(r"[\w']+", s) if x not in ('the', 'a', 'an')]
    return [x[:-1] if len(x) > 3 and x.endswith('s') else x for x in w]   # plural-insensitive


def main():
    ap = argparse.ArgumentParser(); ap.add_argument('docx'); ap.add_argument('--top'); ap.add_argument('--ops'); ap.add_argument('--verified')
    ap.add_argument('--strict', action='store_true', help='C and D fail too')
    a = ap.parse_args()
    cfg = json.load(open('job_config.json', encoding='utf-8')) if os.path.exists('job_config.json') else {}
    top = a.top or (cfg.get('chapter_style') or {}).get(cfg.get('main_folder', ''), '') or 'Heading 1'
    exempt = EXEMPT | set(cfg.get('skip_acronyms', []))
    d = docx.Document(a.docx)
    sty = {s.style_id: s.name for s in d.styles}

    def style(p):
        s = p.find(qn('w:pPr') + '/' + qn('w:pStyle'))
        return sty.get(s.get(qn('w:val')), s.get(qn('w:val'))) if s is not None else 'Normal'

    units, entries = [], []           # units: (scope, text); entries: (abbr, expansion, paragraph text)
    chapter, in_list, fnref, nbox = '(front)', False, {}, 0
    for el in d.element.body.iterchildren():
        if el.tag == qn('w:p'):
            st, t = style(el), ptext(el)
            if st.lower().startswith('heading'):
                in_list = bool(LIST_HEAD.match(t.strip()))
                if st == top and t.strip():
                    chapter = t.strip()[:60]
            elif in_list:
                m = ENTRY.match(t)
                if m and re.search(r'[A-Z].*[A-Z]', m.group(1)):
                    entries.append((base(m.group(1)), m.group(2), t))
                continue
            units.append((chapter, t))
            for r in el.iter(qn('w:footnoteReference')):
                fnref.setdefault(r.get(qn('w:id')), chapter)
            for tb in el.iter(qn('w:txbxContent')):
                if any(x.tag.endswith('}Fallback') for x in tb.iterancestors()):
                    continue
                nbox += 1
                units.append((f'TEXTBOX {nbox}', '\n'.join(ptext(p) for p in tb.iter(qn('w:p')))))
        elif el.tag == qn('w:tbl'):
            tt = '\n'.join(ptext(p) for p in el.iter(qn('w:p')))
            first = tt.strip().split('\n')[0] if tt.strip() else ''
            sc = ('BOX ' + first[:50]) if re.match(r'^(Box|Case example)\s', first) else chapter
            units.append((sc, tt))
            for r in el.iter(qn('w:footnoteReference')):
                fnref.setdefault(r.get(qn('w:id')), sc)
    fp = [rel.target_part for rel in d.part.rels.values() if rel.reltype.endswith('/footnotes')]
    if fp:
        from lxml import etree
        root = etree.fromstring(fp[0].blob)
        for fn in root.iter(qn('w:footnote')):
            if fn.get(qn('w:id')) in fnref:
                units.append((fnref[fn.get(qn('w:id'))], ''.join(t.text or '' for t in fn.iter(qn('w:t')))))

    def tok(ab):
        return re.compile(r'(?<![\w\-])' + re.escape(ab) + r"(?:s|’s|'s)?(?![\w\-])")
    alltext = '\n'.join(t for _, t in units)
    find = []
    # A: list entries not used
    unused = [e for e in entries if e[0] not in exempt and not tok(e[0]).search(alltext)]
    find += [f'A unused list entry: {e[0]} – {e[1][:60]}' for e in unused]
    # B: alphabetical order (after removing unused entries)
    kept = [e for e in entries if e not in unused]
    keys = [e[0].casefold() for e in kept]
    if keys != sorted(keys):
        bad = [kept[i + 1][0] for i in range(len(keys) - 1) if keys[i + 1] < keys[i]]
        find.append('B list not in alphabetical order at: ' + ', '.join(bad))
    # C: definition not used again in its scope
    by_scope = collections.OrderedDict()
    for sc, t in units:
        by_scope.setdefault(sc, []).append(t)
    for sc, ts in by_scope.items():
        txt = '\n'.join(ts)
        for m in DEF.finditer(txt):
            ab = m.group(1)
            if ab in exempt or re.fullmatch(r'[IVXLC]+', ab):
                continue
            rest = txt[:m.start()] + ' ' + txt[m.end():]
            if not tok(ab).search(rest):
                find.append(f'C "({ab})" defined but not used again in {sc[:50]}')
    # D: list expansion against the body's expansion
    def same(got, want):
        if not want:
            return True
        for extra in (0, 1, 2):            # list form = body form + up to two trailing words (a country)
            w = want[:len(want) - extra]
            if len(w) >= 2 and got[-len(w):] == w:
                return True
        return False
    for ab, exp, _ in kept:
        alts = [norm_words(exp)] + [norm_words(x) for x in re.findall(r'\(([^)]*)\)', exp)]
        if not alts[0]:
            continue
        for m in re.finditer(r'\(' + re.escape(ab) + r's?\)', alltext):
            before = alltext[max(0, m.start() - 300):m.start()].split('\n')[-1]
            got = norm_words(before)
            if not any(same(got, w) for w in alts):
                find.append(f'D expansion differs for {ab}: list "{exp[:50]}", body "…{before.strip()[-60:]}"')
                break
    decided = set()
    if a.verified and os.path.exists(a.verified):
        decided = {l.strip() for l in open(a.verified, encoding='utf-8-sig') if l.strip()}
    gating = ('A', 'B', 'C', 'D') if a.strict else ('A', 'B')
    open_f = [f for f in find if f not in decided and f[0] in gating]
    print(f'abbreviation list: {len(entries)} entries; findings {len(find)}; failing {len(open_f)} (A unused, B order'
          + (', C, D' if a.strict else '; C and D are Verify') + ')')
    for f in find:
        print(('  FAIL   ' if f in open_f else '  decided ' if f in decided else '  VERIFY ') + f)
    if a.ops:
        ops = [{'op': 'delete', 'find': '^' + re.escape(e[2]) + '$', 'expect': 1} for e in unused]
        if keys != sorted(keys):
            order = sorted(kept, key=lambda e: e[0].casefold())
            prev = None
            for e in order:
                if prev is not None:
                    ops.append({'op': 'move_after', 'find': '^' + re.escape(e[2]) + '$', 'dest': '^' + re.escape(prev[2]) + '$',
                                'pPr_from': '^' + re.escape(e[2]) + '$'})
                prev = e
        json.dump(ops, open(a.ops, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
        print(f'{len(ops)} op(s) written to {a.ops} (A deletions, B moves); C and D need wording')
    sys.exit(1 if open_f else 0)


if __name__ == '__main__':
    main()
