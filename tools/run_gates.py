"""run_gates.py: run every FAO delivery gate on one DOCX and write one report (28 Nov 2026, from the VGGT job).

Replaces running ten scripts by hand. Gates (each is an existing script in this folder):
  docx_audit        Apply must be 0                      (Word-file rules, FAOSTYLE)
  thv_scan          blocked openers introduced must be 0 (This/These/Those/There + verb; with --original)
  nocs_check        Apply must be 0                      (country names; body, tables, text boxes, footnotes)
  notes_scan        0 note indicators before punctuation (FAOSTYLE §11)
  footnote_format   Info: how many note runs differ from the original's size/font (dry run)
  footnote_check    footnotes equal the master           (needs --master and --original)
  check_labels      label set and order identical         (needs --master and --source-md)
  sheet_quote_check every quoted passage of the author sheet is found (needs --sheet)
  acr_audit_postedit Info: acronym flags per chapter/box (needs --top, the chapter heading style)
  heading_map       Info: heading levels, saved beside the report

Usage (from the job folder):
  python -X utf8 ..\\_tools\\run_gates.py WORK\\REF<epoch>_x.docx --original original_from_author\\x.docx
         [--master WORK\\x_for_ai.md --source-md WORK\\x_source.md] [--sheet rows.tsv] [--top "Heading 1"]
         [--out DELIVERY\\GATE_REPORT.md]
Exit 0 only when every checked gate passes. Raw output of each gate goes to <report folder>\\GATE_RAW\\.
Before the edit the gates are expected to fail on the author's own text: that is the baseline."""
import argparse, os, re, subprocess, sys

HERE = os.path.dirname(os.path.abspath(__file__))
NOCS = os.path.join(HERE, 'data', 'nocs_export_20261030.csv')


def run(script, *args, cwd=None):
    cmd = [sys.executable, '-X', 'utf8', os.path.join(HERE, script), *args]
    env = dict(os.environ, PYTHONIOENCODING='utf-8')
    p = subprocess.run(cmd, capture_output=True, text=True, encoding='utf-8', errors='replace', cwd=cwd, env=env)
    return p.returncode, (p.stdout or '') + (p.stderr or '')


def main():
    a = argparse.ArgumentParser()
    a.add_argument('docx'); a.add_argument('--original'); a.add_argument('--master'); a.add_argument('--source-md')
    a.add_argument('--sheet'); a.add_argument('--top'); a.add_argument('--name', default='doc')
    a.add_argument('--out', default=os.path.join('DELIVERY', 'GATE_REPORT.md'))
    a = a.parse_args()
    out_dir = os.path.dirname(os.path.abspath(a.out)); raw = os.path.join(out_dir, 'GATE_RAW')
    os.makedirs(raw, exist_ok=True)
    rows = []

    def add(gate, status, detail, text=''):
        rows.append((gate, status, detail))
        open(os.path.join(raw, gate + '.txt'), 'w', encoding='utf-8').write(text)

    # docx_audit
    tsv = os.path.join(raw, 'docx_audit_findings.tsv')
    rc, t = run('docx_audit.py', a.docx, '--name', a.name, '--out', tsv)
    apply_n = sum(int(m.group(1)) for m in re.finditer(r'^\s+\S+\s+Apply\s+(\d+)\s*$', t, re.M))
    rows_by_rule = re.findall(r'^\s+(\S+)\s+Apply\s+(\d+)\s*$', t, re.M)
    add('docx_audit', 'PASS' if rc == 0 and apply_n == 0 else 'FAIL', f'Apply {apply_n}' + ('; ' + ', '.join(f'{r} {n}' for r, n in rows_by_rule[:8]) if rows_by_rule else ''), t)

    # thv_scan
    args = [a.docx, '--out', os.path.join(raw, 'thv_hits.tsv')] + (['--original', a.original] if a.original else [])
    rc, t = run('thv_scan.py', *args)
    m = re.search(r'blocked (\d+) \(introduced (\w+(?:/\w+)?)\), It-openers for review (\d+)', t)
    if m:
        intro = m.group(2)
        ok = (intro == '0') if a.original else (m.group(1) == '0')
        add('thv_scan', 'PASS' if ok else 'FAIL', f'blocked {m.group(1)}, introduced {intro}, "It" openers to review {m.group(3)}', t)
    else:
        add('thv_scan', 'ERROR', t.strip()[-200:], t)

    # nocs_check
    rc, t = run('nocs_check.py', a.docx, '--nocs', NOCS, '--out-dir', raw, '--gate')
    m = re.search(r'Apply (\d+), Verify (\d+), Protected (\d+)', t)
    add('nocs_check', ('PASS' if rc == 0 and m and m.group(1) == '0' else 'FAIL') if m else 'ERROR',
        f'Apply {m.group(1)}, Verify {m.group(2)}' if m else t.strip()[-200:], t)

    # notes_scan
    rc, t = run('notes_scan.py', a.docx)
    m = re.search(r'^==\s.*?\s(\d+)\s*$', t, re.M)
    n = int(m.group(1)) if m else -1
    add('notes_scan', 'PASS' if n == 0 else ('FAIL' if n > 0 else 'ERROR'), f'{n} indicator(s) before punctuation or spaced', t)

    # footnote_format (dry run, information)
    rc, t = run('footnote_format.py', a.docx, os.path.join(raw, '_fnfmt_dry.docx'), '--dry')
    add('footnote_format', 'INFO', ' '.join(t.split())[:160], t)

    # footnote_check
    if a.master and a.original:
        rc, t = run('footnote_check.py', a.original, a.master, a.docx)
        add('footnote_check', 'PASS' if rc == 0 and not re.search(r'DIFF|MISMATCH|differ', t, re.I) else 'FAIL', ' '.join(t.split())[:160], t)
    else:
        add('footnote_check', 'SKIPPED', 'needs --master and --original')

    # check_labels
    if a.master and a.source_md:
        rc, t = run('check_labels.py', a.source_md, a.master)
        add('check_labels', 'PASS' if rc == 0 else 'FAIL', ' '.join(t.split())[:160], t)
    else:
        add('check_labels', 'SKIPPED', 'needs --master and --source-md')

    # sheet_quote_check
    if a.sheet:
        rc, t = run('sheet_quote_check.py', a.docx, a.sheet)
        m = re.search(r'(\d+)\s+not found|not found:\s*(\d+)', t, re.I)
        add('sheet_quote_check', 'PASS' if (m and (m.group(1) or m.group(2)) == '0') else 'FAIL', ' '.join(t.split())[:160], t)
    else:
        add('sheet_quote_check', 'SKIPPED', 'needs --sheet')

    # acr_audit_postedit (information)
    if a.top:
        rc, t = run('acr_audit_postedit.py', a.docx, a.top)
        add('acr_audit_postedit', 'INFO', f'{len(t.splitlines())} line(s); see GATE_RAW', t)
    else:
        add('acr_audit_postedit', 'SKIPPED', 'needs --top (chapter heading style, e.g. "Heading 1")')

    # heading_map (information)
    rc, t = run('heading_map.py', a.docx)
    add('heading_map', 'INFO', f'{len([l for l in t.splitlines() if re.match(r"\s+H\d", l)])} headings listed', t)

    checked = [r for r in rows if r[1] in ('PASS', 'FAIL', 'ERROR')]
    ok = all(r[1] == 'PASS' for r in checked)
    L = [f'# Gate report: {os.path.basename(a.docx)}', '',
         f'Result: **{"ALL CHECKED GATES PASS" if ok else "NOT CLEAN"}** ({sum(r[1] == "PASS" for r in rows)} pass, '
         f'{sum(r[1] == "FAIL" for r in rows)} fail, {sum(r[1] == "ERROR" for r in rows)} error, '
         f'{sum(r[1] == "SKIPPED" for r in rows)} skipped, {sum(r[1] == "INFO" for r in rows)} info)', '',
         '| Gate | Status | Detail |', '|---|---|---|']
    L += [f'| {g} | {s} | {d.replace("|", "/")} |' for g, s, d in rows]
    L += ['', f'Raw output: `{raw}`', 'Before the edit, FAIL rows are the baseline from the author\'s own text.']
    open(a.out, 'w', encoding='utf-8').write('\n'.join(L) + '\n')
    print('\n'.join(L[:3] + L[4:]))
    sys.exit(0 if ok else 1)


if __name__ == '__main__':
    main()
