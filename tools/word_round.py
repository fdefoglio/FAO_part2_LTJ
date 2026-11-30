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

Steps (text-preserving; the round is refused if any text changes):
  bold       bold_cleanup.py       (FAOSTYLE 9.2: bold out of running text; boxes, tables, captions, quotations kept)
  format     run_format_normalise.py (stray colour, highlight, character spacing)
  footnotes  footnote_format.py    (note text size and font; every note paragraph in Footnote Text)
  toc        toc_update.py         (updates every ToC field through Word COM, the F9 equivalent; needs Word and pywin32).
             The ToC text changes, so a toc round needs --allow-structure. Run it last, before the Phase 10 final check.
ops.json (para_ops.py, run-aware, body and text boxes, both copies); text changes are allowed and counted:
  {"op":"replace","find":regex,"old":..,"new":..,"expect":n} | insert_after | move_after | set_after | delete
  | set_run | set_style | clear_run_prop | join_next | note_prefix; filters in_table, style, txbx (see para_ops.py).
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
import argparse, glob, hashlib, json, os, re, shutil, subprocess, sys, tempfile, zipfile, datetime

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


def para_texts(path):
    """Every paragraph's own text: body, text boxes, footnotes, endnotes, in document order."""
    from lxml import etree
    out = []
    with zipfile.ZipFile(path) as z:
        for name in ('word/document.xml', 'word/footnotes.xml', 'word/endnotes.xml'):
            x = part(z, name)
            if not x:
                continue
            root = etree.fromstring(x.encode('utf-8'))
            for p in root.iter(W + 'p'):
                t = ''.join(e.text or '' for e in p.iter(W + 't') if next(e.iterancestors(W + 'p')) is p)
                out.append((name.split('/')[-1][:3], t))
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


def diff_text(a, b):
    """Paragraph-level changes between two versions: (changed, added, removed)."""
    import difflib
    ta = [t for _, t in para_texts(a)]
    tb = [t for _, t in para_texts(b)]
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


def cmd_start(a):
    job = os.getcwd()
    d = os.path.join(job, 'WORK', 'WORD'); os.makedirs(d, exist_ok=True)
    if versions(job):
        sys.exit('Versions already exist. Use "round".')
    dst = os.path.join(d, 'v00.docx'); shutil.copy2(a.docx, dst)
    log_row(job, f'| v00 | {os.path.basename(a.docx)} | {datetime.date.today()} | start: copy of the file as it stood | – | {json.dumps(structure(dst))} | – | {sha(dst)[:12]} |')
    print('v00 written:', dst)


def gate_args(job):
    """run_gates.py inputs from job_config.json "gates" (retro row 9, FAO27112026: without them footnote_check,
    check_labels and sheet_quote_check were skipped in every round)."""
    p = os.path.join(job, 'job_config.json')
    cfg = json.load(open(p, encoding='utf-8')) if os.path.exists(p) else {}
    g = cfg.get('gates', {}) or {}
    top = g.get('top') or (cfg.get('chapter_style') or {}).get(cfg.get('main_folder', ''), '')
    args, missing = [], []
    for key, flag in (('original', '--original'), ('master', '--master'), ('source_md', '--source-md'), ('sheet', '--sheet'),
                      ('series_verified', '--series-verified')):
        v = g.get(key)
        if not v:
            if key != 'series_verified':
                missing.append(key)
            continue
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
        logs.append('ops:\n' + '\n'.join(olog))
        if not a.dry:
            open(os.path.join(wd, f'{nn}_ops_log.tsv'), 'w', encoding='utf-8', newline='\n').write('\n'.join(olog) + '\n')
        if mism and not a.allow_mismatch:
            print('\n'.join(logs)); sys.exit(f'{mism} op(s) matched a different number of paragraphs than expected: nothing written.')
        cur = out
    print('\n'.join(logs))
    sp, sn = structure(parent), structure(cur)
    ch = diff_text(parent, cur)
    nchg = sum(max(len(x), len(y)) for _, x, y in ch)
    problems = [f'{k}: {sp[k]} -> {sn[k]}' for k in sp if sp[k] != sn[k]]
    if a.step and not ops and nchg:
        problems.append(f'{nchg} paragraph(s) changed text in a text-preserving round')
    hch = heading_changes(parent, cur)
    hmsg = ''
    if hch:
        print(f'\nHeadings reworded in this round ({len(hch)}): update the author row "Headings reworded (for information)" (S7).')
        for x, y in hch:
            print(f'  - {x}\n  + {y}')
        hmsg = f'; headings reworded {len(hch)}'
    if a.dry:
        print(f'\nDRY: would write {nn}. Text changes {nchg} paragraph(s). Structure guard: {"OK" if not problems else "; ".join(problems)}')
        shutil.rmtree(tmp, ignore_errors=True); return
    if problems and not a.allow_structure:
        shutil.rmtree(tmp, ignore_errors=True)
        sys.exit('Guard failed, nothing written: ' + '; '.join(problems) + '  (re-run with --allow-structure only if intended)')
    dst = os.path.join(wd, nn + '.docx'); shutil.copy2(cur, dst)
    rep = os.path.join(wd, f'{nn}_GATE_REPORT.md')
    gargs, gmissing = gate_args(job)
    if gmissing:
        print('Gate inputs missing from job_config.json "gates": ' + ', '.join(gmissing) + ' (those gates are SKIPPED).')
    g = subprocess.run([sys.executable, '-I', '-X', 'utf8', os.path.join(TOOLS, 'run_gates.py'), dst, '--name', nn, '--out', rep] + gargs,
                       capture_output=True, text=True, encoding='utf-8', errors='replace')
    gate = 'clean' if g.returncode == 0 else f'OPEN (see {nn}_GATE_REPORT.md)'
    log_row(job, f'| {nn} | {pn} | {datetime.date.today()} | {a.note}{hmsg} | {nchg} | {"unchanged" if not problems else "; ".join(problems)} | {gate} | {sha(dst)[:12]} |')
    shutil.rmtree(tmp, ignore_errors=True)
    print(f'\n{nn} written: {dst}\nText changes {nchg} paragraph(s). Structure: {"unchanged" if not problems else "; ".join(problems)}. Gates: {gate}.')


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
    s = sub.add_parser('start'); s.add_argument('docx'); s.set_defaults(f=cmd_start)
    r = sub.add_parser('round'); r.add_argument('--note', required=True); r.add_argument('--step', action='append', choices=list(STEPS))
    r.add_argument('--ops'); r.add_argument('--csv'); r.add_argument('--dry', action='store_true'); r.add_argument('--allow-structure', action='store_true')
    r.add_argument('--allow-mismatch', action='store_true'); r.set_defaults(f=cmd_round)
    sub.add_parser('status').set_defaults(f=cmd_status)
    d = sub.add_parser('diff'); d.add_argument('a'); d.add_argument('b'); d.set_defaults(f=cmd_diff)
    u = sub.add_parser('ruling'); u.add_argument('a'); u.add_argument('b'); u.set_defaults(f=cmd_ruling)
    a = ap.parse_args(); a.f(a)
