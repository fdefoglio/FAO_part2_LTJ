"""word_round.py: one numbered Word-phase round per command, so the DOCX never forks by hand (29 Nov 2026).

After the first export and the Phase 9 import, every fix Frans asks for in Word becomes one round:
the current version goes in, the next version comes out, the old one stays untouched, and each round is
checked against its parent and logged. Replaces the dated ad hoc folders of the VGGT job (BOLD_, BOX6_, TITLES_ ...).

Run from the job folder:
  python -I -X utf8 C:\\Temp\\Research-LE\\_tools\\word_round.py start  WORK\\<delivered-so-far>.docx
  python -I -X utf8 ...\\word_round.py round --note "bold out of running text" --step bold [--step format] [--step footnotes] [--ops ops.json] [--dry]
  python -I -X utf8 ...\\word_round.py round --note "ToC updated" --step toc --allow-structure
  python -I -X utf8 ...\\word_round.py status
  python -I -X utf8 ...\\word_round.py diff v01 v02

Steps (text-preserving; the round is refused if any text changes):
  bold       bold_cleanup.py       (FAOSTYLE 9.2: bold out of running text; boxes, tables, captions, quotations kept)
  format     run_format_normalise.py (stray colour, highlight, character spacing)
  footnotes  footnote_format.py    (note text size and font; every note paragraph in Footnote Text)
  toc        toc_update.py         (updates every ToC field through Word COM, the F9 equivalent; needs Word and pywin32).
             The ToC text changes, so a toc round needs --allow-structure. Run it last, before the Phase 10 final check.
ops.json (para_ops.py, run-aware, body and text boxes, both copies); text changes are allowed and counted:
  {"op":"replace","find":regex,"old":..,"new":..,"expect":n} | insert_after | move_after | set_after | delete
  | set_run | set_style | clear_run_prop | join_next | note_prefix; filters in_table, style, txbx (see para_ops.py).
Every round: structure guard against the parent (footnote references, tables, drawings, text boxes, section breaks,
comments), paragraph-level text diff, then run_gates.py on the new version. A guard failure writes nothing.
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
    if a.ops:
        import para_ops
        ops = json.load(open(a.ops, encoding='utf-8'))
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
    if a.step and not a.ops and nchg:
        problems.append(f'{nchg} paragraph(s) changed text in a text-preserving round')
    if a.dry:
        print(f'\nDRY: would write {nn}. Text changes {nchg} paragraph(s). Structure guard: {"OK" if not problems else "; ".join(problems)}')
        shutil.rmtree(tmp, ignore_errors=True); return
    if problems and not a.allow_structure:
        shutil.rmtree(tmp, ignore_errors=True)
        sys.exit('Guard failed, nothing written: ' + '; '.join(problems) + '  (re-run with --allow-structure only if intended)')
    dst = os.path.join(wd, nn + '.docx'); shutil.copy2(cur, dst)
    rep = os.path.join(wd, f'{nn}_GATE_REPORT.md')
    g = subprocess.run([sys.executable, '-I', '-X', 'utf8', os.path.join(TOOLS, 'run_gates.py'), dst, '--name', nn, '--out', rep],
                       capture_output=True, text=True, encoding='utf-8', errors='replace')
    gate = 'clean' if g.returncode == 0 else f'OPEN (see {nn}_GATE_REPORT.md)'
    log_row(job, f'| {nn} | {pn} | {datetime.date.today()} | {a.note} | {nchg} | {"unchanged" if not problems else "; ".join(problems)} | {gate} | {sha(dst)[:12]} |')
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


if __name__ == '__main__':
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest='c', required=True)
    s = sub.add_parser('start'); s.add_argument('docx'); s.set_defaults(f=cmd_start)
    r = sub.add_parser('round'); r.add_argument('--note', required=True); r.add_argument('--step', action='append', choices=list(STEPS))
    r.add_argument('--ops'); r.add_argument('--dry', action='store_true'); r.add_argument('--allow-structure', action='store_true')
    r.add_argument('--allow-mismatch', action='store_true'); r.set_defaults(f=cmd_round)
    sub.add_parser('status').set_defaults(f=cmd_status)
    d = sub.add_parser('diff'); d.add_argument('a'); d.add_argument('b'); d.set_defaults(f=cmd_diff)
    a = ap.parse_args(); a.f(a)
