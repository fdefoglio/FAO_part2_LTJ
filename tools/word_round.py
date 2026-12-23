"""word_round.py: one numbered Word-phase round per command, so the DOCX never forks by hand (29 Nov 2026).

After the first export and the Phase 9 import, every fix Frans asks for in Word becomes one round:
the current version goes in, the next version comes out, the old one stays untouched, and each round is
checked against its parent and logged. Replaces the dated ad hoc folders of the VGGT job (BOLD_, BOX6_, TITLES_ ...).

Run from the job folder:
  python -I -X utf8 C:\\Temp\\Research-LE\\_tools\\word_round.py start  WORK\\<delivered-so-far>.docx
  python -I -X utf8 ...\\word_round.py round --note "bold out of running text" --step bold [--step format] [--step footnotes] [--ops ops.json] [--dry]
  python -I -X utf8 ...\\word_round.py round --note "ToC updated" --step toc --allow-structure
  python -I -X utf8 ...\\word_round.py round --note "final-check CSV" --csv <doc>_editor_changes.csv [--dry]
  python -I -X utf8 ...\\word_round.py status
  python -I -X utf8 ...\\word_round.py diff v01 v02
  python -I -X utf8 ...\\word_round.py ruling v07 v08     (one numbered table for Frans: changes + open gate items)

start (retro row 4) refuses unless original, sheet and top are given, as arguments or in job_config.json "gates":
  python -I -X utf8 ...\\word_round.py start WORK\\x.docx --original WORK\\REF<epoch>_x.docx --sheet WORK\\x_sheet.tsv
         --top "Heading 1" [--master WORK\\x_final.md | --master "n/a: Word edits after delivery"] [--source-md ...]
         [--no-gates "<reason>"]   (logged in WORD_VERSIONS.md; in a finalization round --sheet is the returned sheet's TSV)
Guards added from the VGGT retro (4 Dec 2026): a toc round compares text outside the ToC only and reports "ToC entries
updated: N" (row 8); a round with text changes after the last toc round marks the version "ToC stale" and the gate
toc_fresh fails (row 7); a deleted drawing whose image stays in the package refuses the round unless the ops include
drop_orphan_media (row 13); --dry prints reference entries out of order after the ops (row 11); an op that leaves an
Appendix 2 italic term roman is REFUSED (row 9); Rule B: a fix kind seen in three rounds of the job is printed and
drafted into SKILL_CANDIDATES.md (row 24). --dry also prints the sentences over 34 words the edit introduced
(sentence_cap.py against "original", or against the parent when there is none; retro R2 row 7, 23 Dec 2026).
Every round with ops keeps vNN_ops.json and vNN_kinds.json.
Steps (text-preserving; the round is refused if any text changes):
  bold       bold_cleanup.py       (FAOSTYLE 9.2: bold out of running text; boxes, tables, captions, quotations kept)
  format     run_format_normalise.py (stray colour, highlight, character spacing)
  footnotes  footnote_format.py    (note text size and font; every note paragraph in Footnote Text)
  toc        toc_update.py         (updates every ToC field through Word COM, the F9 equivalent; needs Word and pywin32).
             Only ToC entries may change text in a toc round (no --allow-structure needed). Run it last, before Phase 10.
ops.json (para_ops.py, run-aware, body and text boxes, both copies); text changes are allowed and counted:
  {"op":"replace","find":regex,"old":..,"new":..,"expect":n} | insert_after | move_after | set_after | delete
  | set_run | set_style | clear_run_prop | join_next | note_prefix | note_replace | note_set_run | insert_after_table
  | note_delete (needs --allow-structure) | insert_ref | drop_orphan_media; filters in_table, style, txbx, drawing (see para_ops.py).
--csv: the final check's *_editor_changes.csv becomes replace ops (csv_to_ops.py), expect = the count in the parent;
rows it cannot apply safely are listed for Word. Combine with --ops if needed.
Every round: structure guard against the parent (footnote references, tables, drawings, text boxes, section breaks,
comments), paragraph-level text diff, then run_gates.py on the new version. A guard failure writes nothing.
Gate inputs come from job_config.json "gates" (paths relative to the job folder), so footnote_check, check_labels and
sheet_quote_check run in every round:
  "gates": {"original": "WORK\\REF<epoch>_x.docx", "master": "WORK\\x_final.md", "source_md": "WORK\\x_for_ai.md",
            "sheet": "WORK\\<job>_CommentSheet_AUTHOR.tsv", "top": "Heading 1",
            "series_verified": "WORK\\series_verified.txt"}   (optional: S2/S9 hits Frans has decided, one per line)
A key left out is reported and its gate is SKIPPED. "top" falls back to chapter_style[main_folder].
Headings: every heading whose text changed is printed and logged; update the author row "Headings reworded (for
information)" (series default S7) in the same round.
Layout: WORK\\WORD\\v00.docx, v01.docx ...; vNN_GATE_REPORT.md; vNN_ops_log.tsv; WORD_VERSIONS.md (the record).
"""
import argparse, csv, glob, hashlib, json, os, re, shutil, subprocess, sys, tempfile, zipfile, datetime

TOOLS = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, TOOLS)
STEPS = {'bold': 'bold_cleanup.py', 'format': 'run_format_normalise.py', 'footnotes': 'footnote_format.py', 'toc': 'toc_update.py'}
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'


def sha(p):
    return hashlib.sha256(open(p, 'rb').read()).hexdigest()


def part(z, name):
    try:
        return z.read(name).decode('utf-8')
    except KeyError:
        return ''


def _toc_styles(z):
    """Style ids of the ToC entry styles (TOC1-TOC9 / "toc 1" ... in any language build)."""
    from lxml import etree
    ids = set()
    x = part(z, 'word/styles.xml')
    if x:
        for s in etree.fromstring(x.encode('utf-8')).iter(W + 'style'):
            n = s.find(W + 'name'); sid = s.get(W + 'styleId') or ''
            if re.match(r'(?i)^toc\s*\d$', sid) or (n is not None and re.match(r'(?i)^toc \d$', n.get(W + 'val') or '')):
                ids.add(sid)
    return ids


def _in_toc(p, toc_ids):
    s = p.find(W + 'pPr/' + W + 'pStyle')
    if s is not None and s.get(W + 'val') in toc_ids:
        return True
    for a in p.iterancestors(W + 'sdt'):
        g = a.find(W + 'sdtPr/' + W + 'docPartObj/' + W + 'docPartGallery')
        if g is not None and 'table of contents' in (g.get(W + 'val') or '').lower():
            return True
    return False


def para_texts(path, toc=None):
    """Every paragraph's own text: body, text boxes, footnotes, endnotes, in document order.
    toc=False leaves out ToC entries (TOC1-9 styles or the ToC content control); toc=True keeps only them (retro row 8)."""
    from lxml import etree
    out = []
    with zipfile.ZipFile(path) as z:
        toc_ids = _toc_styles(z) if toc is not None else set()
        for name in ('word/document.xml', 'word/footnotes.xml', 'word/endnotes.xml'):
            x = part(z, name)
            if not x:
                continue
            root = etree.fromstring(x.encode('utf-8'))
            for p in root.iter(W + 'p'):
                if toc is not None and _in_toc(p, toc_ids) != toc:
                    continue
                t = ''.join(e.text or '' for e in p.iter(W + 't') if next(e.iterancestors(W + 'p')) is p)
                out.append((name.split('/')[-1][:3], t))
    return out


def has_toc(path):
    with zipfile.ZipFile(path) as z:
        d = part(z, 'word/document.xml')
    return bool(re.search(r'<w:instrText[^>]*>\s*TOC\b|w:instr="\s*TOC\b|w:docPartGallery w:val="Table of Contents"', d))


def orphan_media(path):
    """Image relationships of the main document that no drawing references any more (retro row 13)."""
    with zipfile.ZipFile(path) as z:
        d = part(z, 'word/document.xml'); rels = part(z, 'word/_rels/document.xml.rels')
    out = set()
    for m in re.finditer(r'<Relationship\b[^>]*>', rels):
        tag = m.group(0)
        if not re.search(r'Type="[^"]*/image"', tag):
            continue
        rid = re.search(r'Id="([^"]+)"', tag).group(1); tgt = re.search(r'Target="([^"]+)"', tag).group(1)
        if not re.search(r'r:(?:embed|id|link|pict)="%s"' % re.escape(rid), d):
            out.add(tgt)
    return out


def structure(path):
    with zipfile.ZipFile(path) as z:
        d = part(z, 'word/document.xml')
        f = part(z, 'word/footnotes.xml')
        c = part(z, 'word/comments.xml')
    return {
        'footnote refs': len(re.findall(r'<w:footnoteReference\b', d)),
        'footnotes': len(re.findall(r'<w:footnote\b', f)),
        'tables': len(re.findall(r'<w:tbl>', d)),
        'drawings': len(re.findall(r'<w:drawing>', d)),
        'text boxes': len(re.findall(r'<w:txbxContent>', d)),
        'section breaks': len(re.findall(r'<w:sectPr\b', d)),
        'comments': len(re.findall(r'<w:comment\b', c)),
    }


def diff_text(a, b, toc=None):
    """Paragraph-level changes between two versions: (changed, added, removed). toc: see para_texts."""
    import difflib
    ta = [t for _, t in para_texts(a, toc)]
    tb = [t for _, t in para_texts(b, toc)]
    sm = difflib.SequenceMatcher(None, ta, tb, autojunk=False)
    ch = []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag != 'equal':
            ch.append((tag, ta[i1:i2], tb[j1:j2]))
    return ch


def versions(job):
    d = os.path.join(job, 'WORK', 'WORD')
    return sorted(glob.glob(os.path.join(d, 'v[0-9][0-9].docx')))


def log_row(job, row, header=None):
    p = os.path.join(job, 'WORD_VERSIONS.md')
    if not os.path.exists(p):
        open(p, 'w', encoding='utf-8', newline='\n').write(
            '# Word-phase versions\n\nOne row per round. Old versions are never changed. Created by `word_round.py`.\n\n'
            '| Version | Parent | When | What | Text changes | Structure | Gates | sha256 (first 12) |\n|---|---|---|---|---|---|---|---|\n')
    open(p, 'a', encoding='utf-8', newline='\n').write(row + '\n')


GATE_KEYS = (('original', '--original'), ('master', '--master'), ('source_md', '--source-md'), ('sheet', '--sheet'),
             ('series_verified', '--series-verified'))


def is_na(v):
    return isinstance(v, str) and v.strip().lower().startswith('n/a')


def load_cfg(job):
    p = os.path.join(job, 'job_config.json')
    return json.load(open(p, encoding='utf-8')) if os.path.exists(p) else {}


def cmd_start(a):
    """Retro row 4 (VGGT: 13 of 13 finalization rounds ran with four gates SKIPPED): start refuses unless original,
    sheet and top are given, as arguments (written into job_config.json "gates") or already in job_config.json, or
    --no-gates "<reason>" is passed (logged in WORD_VERSIONS.md). master and source_md may be "n/a: <reason>"."""
    job = os.getcwd()
    d = os.path.join(job, 'WORK', 'WORD')
    if versions(job):
        sys.exit('Versions already exist. Use "round".')
    cfg = load_cfg(job); g = dict(cfg.get('gates') or {})
    for k, _ in GATE_KEYS + (('top', '--top'),):
        if getattr(a, k, None):
            g[k] = getattr(a, k)
    top = g.get('top') or (cfg.get('chapter_style') or {}).get(cfg.get('main_folder', ''), '')
    bad = [k for k in ('original', 'sheet') if not g.get(k)] + ([] if top else ['top'])
    for k, _ in GATE_KEYS:
        v = g.get(k)
        if v and not is_na(v) and not os.path.exists(v if os.path.isabs(v) else os.path.join(job, v)):
            bad.append(f'{k} (not found: {v})')
    if bad and not a.no_gates:
        sys.exit('Refused: gate inputs missing: ' + ', '.join(bad) + '.\nGive them (--original, --sheet, --top; --master and '
                 '--source-md as a path or "n/a: <reason>"; in a finalization round --sheet is the returned sheet\'s TSV export), '
                 'or pass --no-gates "<reason>" (logged in WORD_VERSIONS.md). Nothing written.')
    for k in ('master', 'source_md'):
        if not g.get(k):
            print(f'Note: "{k}" not set; footnote_check/check_labels will show SKIPPED. Set it to a path or "n/a: <reason>".')
    if a.no_gates:
        g['no_gates'] = a.no_gates
    if g != (cfg.get('gates') or {}):
        cfg['gates'] = g
        json.dump(cfg, open(os.path.join(job, 'job_config.json'), 'w', encoding='utf-8', newline='\n'), ensure_ascii=False, indent=1)
        print('job_config.json "gates" updated:', ', '.join(f'{k}={v}' for k, v in g.items()))
    os.makedirs(d, exist_ok=True)
    dst = os.path.join(d, 'v00.docx'); shutil.copy2(a.docx, dst)
    ng = f'; NO GATES: {a.no_gates} (missing: {", ".join(bad)})' if a.no_gates else ''
    log_row(job, f'| v00 | {os.path.basename(a.docx)} | {datetime.date.today()} | start: copy of the file as it stood{ng} | – | {json.dumps(structure(dst))} | – | {sha(dst)[:12]} |')
    print('v00 written:', dst)


def gate_args(job):
    """run_gates.py inputs from job_config.json "gates" (retro row 9, FAO27112026: without them footnote_check,
    check_labels and sheet_quote_check were skipped in every round). A value "n/a: <reason>" is passed on as it is;
    run_gates.py reports that gate as "SKIPPED (n/a: <reason>)" (retro row 4). job_config.json itself goes to run_gates
    for the logged exceptions and heading_abbr_exceptions (retro rows 5, 6)."""
    p = os.path.join(job, 'job_config.json')
    cfg = load_cfg(job)
    g = cfg.get('gates', {}) or {}
    top = g.get('top') or (cfg.get('chapter_style') or {}).get(cfg.get('main_folder', ''), '')
    args, missing = ([], []) if not os.path.exists(p) else (['--job-config', p], [])
    for key, flag in GATE_KEYS:
        v = g.get(key)
        if not v:
            if key != 'series_verified':
                missing.append(key)
            continue
        if is_na(v):
            args += [flag, v]; continue
        v = v if os.path.isabs(v) else os.path.join(job, v)
        if not os.path.exists(v):
            missing.append(f'{key} (not found: {v})'); continue
        args += [flag, v]
    if top:
        args += ['--top', top]
    else:
        missing.append('top')
    return args, missing


def heading_texts(path):
    """(style name, text) of every heading paragraph in the body, in order."""
    from lxml import etree
    with zipfile.ZipFile(path) as z:
        doc = etree.fromstring(z.read('word/document.xml'))
        try:
            sty = etree.fromstring(z.read('word/styles.xml'))
        except KeyError:
            sty = None
    names = {}
    if sty is not None:
        for s in sty.iter(W + 'style'):
            n = s.find(W + 'name')
            names[s.get(W + 'styleId')] = n.get(W + 'val') if n is not None else s.get(W + 'styleId')
    out = []
    for p in doc.iter(W + 'p'):
        ps = p.find(W + 'pPr/' + W + 'pStyle')
        if ps is None:
            continue
        name = names.get(ps.get(W + 'val'), ps.get(W + 'val'))
        if re.match(r'(?i)heading\s*\d', name):
            out.append((name, ''.join(e.text or '' for e in p.iter(W + 't') if next(e.iterancestors(W + 'p')) is p)))
    return out


def heading_changes(a, b):
    """Headings whose text changed between two versions (retro row 25): list of (old, new)."""
    import difflib
    ha = [t for _, t in heading_texts(a)]
    hb = [t for _, t in heading_texts(b)]
    out = []
    for tag, i1, i2, j1, j2 in difflib.SequenceMatcher(None, ha, hb, autojunk=False).get_opcodes():
        if tag == 'equal':
            continue
        x, y = ha[i1:i2], hb[j1:j2]
        for k in range(max(len(x), len(y))):
            out.append((x[k] if k < len(x) else '', y[k] if k < len(y) else ''))
    return out


def run_step(step, src, dst, dry):
    cmd = [sys.executable, '-I', '-X', 'utf8', os.path.join(TOOLS, STEPS[step]), src, dst] + (['--dry'] if dry else [])
    r = subprocess.run(cmd, capture_output=True, text=True, encoding='utf-8', errors='replace')
    return r.returncode, (r.stdout + r.stderr).strip()


def cmd_round(a):
    job = os.getcwd()
    vs = versions(job)
    if not vs:
        sys.exit('No v00. Run "start" first.')
    parent = vs[-1]
    pn = os.path.basename(parent)[:3]
    nn = 'v%02d' % (int(pn[1:]) + 1)
    wd = os.path.join(job, 'WORK', 'WORD')
    tmp = tempfile.mkdtemp(prefix='wround_')
    cur = parent; logs = []
    for i, step in enumerate(a.step or []):
        out = os.path.join(tmp, f's{i}_{step}.docx')
        rc, txt = run_step(step, cur, out, a.dry)
        logs.append(f'step {step}: exit {rc}\n{txt}')
        if rc:
            print('\n'.join(logs)); sys.exit(f'Step {step} failed: nothing written.')
        if not a.dry and os.path.exists(out):
            cur = out
    mism = 0
    ops = json.load(open(a.ops, encoding='utf-8')) if a.ops else []
    if a.csv:
        import csv_to_ops
        cops, held = csv_to_ops.build(cur, a.csv)
        logs.append(f'csv: {len(cops)} replace op(s) from {os.path.basename(a.csv)}')
        logs += [f'  HOLD for Word: {c[:60]!r} -> {r[:60]!r}: {why}' for c, r, why in held]
        ops += cops
        if not a.dry:
            json.dump(cops, open(os.path.join(wd, f'{nn}_csv_ops.json'), 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    if ops:
        import para_ops
        out = os.path.join(tmp, 'ops.docx'); olog = []
        para_ops.run(cur, out, ops, olog)
        mism = sum(1 for l in olog if l.startswith('MISMATCH'))
        refused = [l for l in olog if l.startswith('REFUSED')]
        logs.append('ops:\n' + '\n'.join(olog))
        if not a.dry:
            open(os.path.join(wd, f'{nn}_ops_log.tsv'), 'w', encoding='utf-8', newline='\n').write('\n'.join(olog) + '\n')
            json.dump(ops, open(os.path.join(wd, f'{nn}_ops.json'), 'w', encoding='utf-8', newline='\n'), ensure_ascii=False, indent=1)
        if refused:  # retro row 9: never overridden by --allow-mismatch
            if not a.dry:
                print('\n'.join(logs)); sys.exit(f'{len(refused)} op(s) REFUSED (Appendix 2 italic term would be roman): nothing written.')
            logs.append(f'DRY: {len(refused)} op(s) would be REFUSED (Appendix 2 italic term would be roman): add set_run i ops.')
        if mism and not a.allow_mismatch:
            print('\n'.join(logs)); sys.exit(f'{mism} op(s) matched a different number of paragraphs than expected: nothing written.')
        cur = out
    print('\n'.join(logs))
    sp, sn = structure(parent), structure(cur)
    ch = diff_text(parent, cur)
    nchg = sum(max(len(x), len(y)) for _, x, y in ch)
    problems = [f'{k}: {sp[k]} -> {sn[k]}' for k in sp if sp[k] != sn[k]]
    is_toc = 'toc' in (a.step or [])
    tocmsg = ''
    if is_toc:
        # retro row 8 (VGGT guide v06): ToC entries are expected to change in a toc round; anything else still refuses
        ntoc = sum(max(len(x), len(y)) for _, x, y in diff_text(parent, cur, toc=True))
        nbody = sum(max(len(x), len(y)) for _, x, y in diff_text(parent, cur, toc=False))
        tocmsg = f'; ToC entries updated: {ntoc}'
        print(f'ToC entries updated: {ntoc}')
        if not ops and nbody:
            problems.append(f'{nbody} paragraph(s) outside the ToC changed text in a text-preserving round')
        nchg = nbody
    elif a.step and not ops and nchg:
        problems.append(f'{nchg} paragraph(s) changed text in a text-preserving round')
    # retro row 13 (VGGT Annex 1 v01): a deleted drawing must not leave its image in the package
    orph = sorted(orphan_media(cur) - orphan_media(parent))
    if orph and not any(o.get('op') == 'drop_orphan_media' for o in ops):
        msg = '; '.join(f'deleted drawing left {t} in the package' for t in orph)
        if a.dry:
            problems.append(msg + ' (add {"op":"drop_orphan_media","expect":%d})' % len(orph))
        else:
            shutil.rmtree(tmp, ignore_errors=True)
            sys.exit(f'Refused, nothing written: {msg}. Add {{"op":"drop_orphan_media","expect":{len(orph)}}} to the ops.')
    # retro row 7 (VGGT guide v01-v03): text changes after the last toc round leave the ToC stale
    toc_state = ''
    if has_toc(cur):
        stale = parent_toc_stale(job, pn)
        if is_toc:
            stale = bool(ops) and nchg > 0
        elif nchg:
            stale = True
        toc_state = 'stale' if stale else 'fresh'
    hch = heading_changes(parent, cur)
    hmsg = ''
    if hch:
        print(f'\nHeadings reworded in this round ({len(hch)}): update the author row "Headings reworded (for information)" (S7).')
        for x, y in hch:
            print(f'  - {x}\n  + {y}')
        hmsg = f'; headings reworded {len(hch)}'
    if a.dry:
        if ops:
            for f in ref_order_new(parent, cur):  # retro row 11
                print('Reference order (docx_audit REF-12_5_1-001) after this round:', f)
            dry_sentence_cap(job, parent, cur, tmp)
        print(f'\nDRY: would write {nn}. Text changes {nchg} paragraph(s){tocmsg}. Structure guard: {"OK" if not problems else "; ".join(problems)}'
              + (f'. ToC would be {toc_state}' if toc_state else ''))
        shutil.rmtree(tmp, ignore_errors=True); return
    if problems and not a.allow_structure:
        shutil.rmtree(tmp, ignore_errors=True)
        sys.exit('Guard failed, nothing written: ' + '; '.join(problems) + '  (re-run with --allow-structure only if intended)')
    dst = os.path.join(wd, nn + '.docx'); shutil.copy2(cur, dst)
    rep = os.path.join(wd, f'{nn}_GATE_REPORT.md')
    gargs, gmissing = gate_args(job)
    if gmissing:
        ng = (load_cfg(job).get('gates') or {}).get('no_gates')
        print('Gate inputs missing from job_config.json "gates": ' + ', '.join(gmissing) + ' (those gates are SKIPPED)'
              + (f'; logged at start: NO GATES: {ng}' if ng else '') + '.')
    if toc_state:
        gargs += ['--toc-state', toc_state]
    g = subprocess.run([sys.executable, '-I', '-X', 'utf8', os.path.join(TOOLS, 'run_gates.py'), dst, '--name', nn, '--out', rep] + gargs,
                       capture_output=True, text=True, encoding='utf-8', errors='replace')
    gate = 'clean' if g.returncode == 0 else f'OPEN (see {nn}_GATE_REPORT.md)'
    smsg = '; ToC stale' if toc_state == 'stale' else ''
    log_row(job, f'| {nn} | {pn} | {datetime.date.today()} | {a.note}{hmsg}{tocmsg}{smsg} | {nchg} | {"unchanged" if not problems else "; ".join(problems)} | {gate} | {sha(dst)[:12]} |')
    shutil.rmtree(tmp, ignore_errors=True)
    if ops:
        rule_b(job, nn, ops, parent)
    print(f'\n{nn} written: {dst}\nText changes {nchg} paragraph(s){tocmsg}. Structure: {"unchanged" if not problems else "; ".join(problems)}. Gates: {gate}.'
          + (' ToC stale: end the delivery with a toc round (rule 6b).' if smsg else ''))


def parent_toc_stale(job, pn):
    p = os.path.join(job, 'WORD_VERSIONS.md')
    if not os.path.exists(p):
        return False
    for line in open(p, encoding='utf-8'):
        c = [x.strip() for x in line.strip().strip('|').split('|')]
        if c and c[0] == pn:
            return 'ToC stale' in line
    return False


def dry_sentence_cap(job, parent, cur, tmp):
    """Print the sentences over 34 words that the edit introduced, before anything is written (retro R2 row 7, D72)."""
    orig = (load_cfg(job).get('gates') or {}).get('original')
    orig = os.path.join(job, orig) if orig and not is_na(orig) else ''
    base, name = (orig, 'the original') if orig and os.path.exists(orig) else (parent, 'the parent version')
    tsv = os.path.join(tmp, 'sentence_cap.tsv')
    # no -I here, as in run_gates.py: spaCy needs packages from the user site-packages
    r = subprocess.run([sys.executable, '-X', 'utf8', os.path.join(TOOLS, 'sentence_cap.py'), cur, '--original', base, '--out', tsv],
                       capture_output=True, text=True, encoding='utf-8', errors='replace')
    if not os.path.exists(tsv):
        print('sentence_cap NOT RUN: ' + ((r.stdout + r.stderr).strip().splitlines() or ['no output'])[-1]); return
    with open(tsv, encoding='utf-8-sig', newline='') as f:
        rows = [x for x in csv.reader(f, delimiter='\t') if x and x[0] == 'INTRODUCED']
    print(f'Sentences over 34 words introduced by the edit (against {name}): {len(rows)}')
    for _, n, where, s in rows:
        print(f'  {n} words, {where}: {s}')


def ref_order_new(parent, cur):
    """Reference-order findings (docx_audit REF-12_5_1-001) in cur that the parent does not have (retro row 11)."""
    import docx_audit
    def find(path):
        au = docx_audit.Audit(path, 'dry'); au.citations(); au.references()
        return [f[4] for f in au.findings if f[0] == 'REF-12_5_1-001']
    old = find(parent)
    return [f for f in find(cur) if f not in old]


# ---- retro row 24 (VGGT): Rule B, a fix kind seen in three rounds is a skill candidate ----
def _a2_terms():
    try:
        import docx_audit
        return [t.lower() for t in docx_audit.Audit.A2_ITALIC]
    except Exception:
        return ['et al.', 'inter alia', 'in situ', 'ex ante', 'ex post']


def op_kinds(ops, parent=None):
    """Fix kinds of one round. parent (a docx) tells whether a move_after moves a reference entry."""
    a2 = _a2_terms(); kinds = set()
    refs = None
    if parent and any(o.get('op') == 'move_after' for o in ops):
        try:
            import docx_audit
            refs = [p.text for p in docx_audit.Audit(parent, '').refs]
        except Exception:
            refs = None
    bold_old = [o.get('old', '') for o in ops if o.get('op') == 'set_run' and o.get('prop') == 'b']
    for o in ops:
        op = o.get('op'); old = (o.get('old') or '').lower()
        if op in ('set_run', 'note_set_run') and o.get('prop', 'i') == 'i' and any(t in old for t in a2):
            kinds.add('Appendix 2 term set italic (set_run i)')
        if op == 'move_after':
            if refs is None:
                kinds.add('reference order (move_after in a reference list)')
            else:
                import para_ops
                if any(para_ops._m(o.get('find', '.^'), t) for t in refs):
                    kinds.add('reference order (move_after in a reference list)')
        if op in ('insert_after', 'insert_after_table') and 'text_md' not in o:
            if any(b and b in (o.get('text') or '') for b in bold_old):
                kinds.add('new entry formatted afterwards (insert_after + set_run b)')
    return kinds


def _kinds_from_log(path):
    """Fallback for rounds made before vNN_ops.json was kept: classify from vNN_ops_log.tsv (op and old/text only)."""
    ops = []
    for line in open(path, encoding='utf-8'):
        c = line.rstrip('\n').split('\t')
        if len(c) >= 4:
            ops.append({'op': c[1], 'old': c[3], 'text': c[3]} if c[1] not in ('set_run', 'note_set_run') else {'op': c[1], 'old': c[3], 'prop': 'i'})
    k = op_kinds(ops)
    # without the prop, a set_run on the text of an inserted entry is taken as the bold-after-insert kind
    ins = [o['text'] for o in ops if o['op'] in ('insert_after', 'insert_after_table')]
    if any(o['op'] == 'set_run' and o['old'] and any(o['old'] in t for t in ins) for o in ops):
        k.add('new entry formatted afterwards (insert_after + set_run b)')
    return k


def rule_b(job, nn, ops, parent):
    here = op_kinds(ops, parent)
    wd = os.path.join(job, 'WORK', 'WORD')
    json.dump(sorted(here), open(os.path.join(wd, f'{nn}_kinds.json'), 'w', encoding='utf-8'), indent=1)
    if not here:
        return
    # the job root holds DECISIONS.md; with per-document round folders (ROUNDS\<DOC>) all of them count
    root = next((r for r in (job, os.path.dirname(job), os.path.dirname(os.path.dirname(job)))
                 if os.path.exists(os.path.join(r, 'DECISIONS.md'))), job)
    dirs = [wd] if root == job else sorted(set(glob.glob(os.path.join(root, '**', 'WORK', 'WORD'), recursive=True)))
    seen = {}
    for d in dirs:
        tag = '' if root == job else os.path.basename(os.path.dirname(os.path.dirname(d))) + ' '
        for v in sorted(glob.glob(os.path.join(d, 'v[0-9][0-9].docx'))):
            n = os.path.basename(v)[:3]
            kf, jf, lf = (os.path.join(d, f'{n}_{s}') for s in ('kinds.json', 'ops.json', 'ops_log.tsv'))
            if os.path.exists(kf):
                ks = set(json.load(open(kf, encoding='utf-8')))
            elif os.path.exists(jf):
                ks = op_kinds(json.load(open(jf, encoding='utf-8')))
            elif os.path.exists(lf):
                ks = _kinds_from_log(lf)
            else:
                continue
            for k in ks:
                seen.setdefault(k, []).append(tag + n)
    sc = os.path.join(root, 'SKILL_CANDIDATES.md')
    for k in sorted(here):
        vs = seen.get(k, [])
        if len(vs) >= 3:
            line = f'- {datetime.date.today()} · Rule B (word_round.py): {k} in {", ".join(vs)}: draft: add a catalogue row or a step to fao-word-phase.'
            print(f'Rule B: {k} in {", ".join(vs)}: add a line to SKILL_CANDIDATES.md (draft appended).')
            old = open(sc, encoding='utf-8').read() if os.path.exists(sc) else ''
            if line not in old:
                open(sc, 'a', encoding='utf-8', newline='\n').write(('' if old.endswith('\n') or not old else '\n') + line + '\n')


def cmd_status(a):
    p = os.path.join(os.getcwd(), 'WORD_VERSIONS.md')
    print(open(p, encoding='utf-8').read() if os.path.exists(p) else 'No WORD_VERSIONS.md yet.')


def cmd_diff(a):
    wd = os.path.join(os.getcwd(), 'WORK', 'WORD')
    ch = diff_text(os.path.join(wd, a.a + '.docx'), os.path.join(wd, a.b + '.docx'))
    for tag, x, y in ch:
        print(f'[{tag}]'); [print('  - ' + t[:200]) for t in x]; [print('  + ' + t[:200]) for t in y]
    print(f'{len(ch)} change block(s)')


def cmd_ruling(a):
    """One numbered table for Frans (retro row 32, seed 4): every change block between two versions plus every gate
    row of the newer version that is not PASS or INFO. Frans answers by number; written to WORK\\WORD\\<b>_RULING.md."""
    job = os.getcwd(); wd = os.path.join(job, 'WORK', 'WORD')
    ch = diff_text(os.path.join(wd, a.a + '.docx'), os.path.join(wd, a.b + '.docx'))
    note = ''
    vp = os.path.join(job, 'WORD_VERSIONS.md')
    if os.path.exists(vp):
        for line in open(vp, encoding='utf-8'):
            c = [x.strip() for x in line.strip().strip('|').split('|')]
            if c and c[0] == a.b and len(c) > 3:
                note = c[3]
    cut = lambda s: ' '.join(s.split())[:160].replace('|', '/')
    rows = []
    for tag, x, y in ch:
        was = ' ¶ '.join(cut(t) for t in x) or '(none)'
        now = ' ¶ '.join(cut(t) for t in y) or '(removed)'
        rows.append(('change', f'{tag}: "{was}" → "{now}"', f'Keep (made in {a.b}' + (f': {note}' if note else '') + ')'))
    gp = os.path.join(wd, f'{a.b}_GATE_REPORT.md')
    if os.path.exists(gp):
        for line in open(gp, encoding='utf-8'):
            c = [x.strip() for x in line.strip().strip('|').split('|')]
            if len(c) == 3 and c[1] in ('FAIL', 'ERROR', 'SKIPPED'):
                act = 'Add the missing input to job_config.json "gates" and re-run the gates' if c[1] == 'SKIPPED' else 'Fix in the next round, then re-run the gates'
                rows.append(('gate', f'{c[0]} {c[1]}: {cut(c[2])}', act))
    else:
        rows.append(('gate', f'no {a.b}_GATE_REPORT.md', 'Run run_gates.py on ' + a.b))
    L = [f'# Ruling: {a.a} → {a.b}', '', f'{len(rows)} item(s). Answer by number: "all OK", or "OK except 3: …".', '',
         '| # | Kind | Item | Decision (proposed) |', '|---|---|---|---|']
    L += [f'| {i} | {k} | {t} | {d} |' for i, (k, t, d) in enumerate(rows, 1)]
    out = os.path.join(wd, f'{a.b}_RULING.md')
    open(out, 'w', encoding='utf-8', newline='\n').write('\n'.join(L) + '\n')
    print('\n'.join(L)); print(f'\nWritten: {out}')


if __name__ == '__main__':
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest='c', required=True)
    s = sub.add_parser('start'); s.add_argument('docx')
    for k in ('original', 'master', 'source-md', 'sheet', 'series-verified', 'top'):
        s.add_argument('--' + k, dest=k.replace('-', '_'), help='gate input, written into job_config.json "gates"' + (' (path or "n/a: <reason>")' if k in ('master', 'source-md') else ''))
    s.add_argument('--no-gates', metavar='REASON', help='start without the gate inputs; the reason is logged in WORD_VERSIONS.md')
    s.set_defaults(f=cmd_start)
    r = sub.add_parser('round'); r.add_argument('--note', required=True); r.add_argument('--step', action='append', choices=list(STEPS))
    r.add_argument('--ops'); r.add_argument('--csv'); r.add_argument('--dry', action='store_true'); r.add_argument('--allow-structure', action='store_true')
    r.add_argument('--allow-mismatch', action='store_true'); r.set_defaults(f=cmd_round)
    sub.add_parser('status').set_defaults(f=cmd_status)
    d = sub.add_parser('diff'); d.add_argument('a'); d.add_argument('b'); d.set_defaults(f=cmd_diff)
    u = sub.add_parser('ruling'); u.add_argument('a'); u.add_argument('b'); u.set_defaults(f=cmd_ruling)
    a = ap.parse_args(); a.f(a)
