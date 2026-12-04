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
  acr_gate          abbreviation list: entries not used and list order must be 0 (A, B); "(ABBR)" not used again in
                    its scope and list/body expansion differences are listed for a read (C, D: Verify, not failing)
  series_defaults   S2 (serial comma) and S9 (sentence opening with an abbreviation) hits are Verify items: each must be
                    fixed or listed as decided (one hit text per line) in --series-verified; other counts are information
  sentence_cap      sentences over 34 words introduced by the edit must be 0; those already in the original are Verify
  toc_fresh         with --toc-state (word_round.py): FAIL when text changed after the last toc round
Logged exceptions (retro row 5): job_config.json "gates" "exceptions": [{"gate":"nocs_check","rule":"Apply",
  "match":"<regex on the finding>","decision":"D17"}, ...] (gate docx_audit, nocs_check or series_defaults; rule = a
  rule id or the action; match = a regex on the finding's row). Matching findings are subtracted and shown as
  "Apply 0 (+3 logged: D17, N001, N002)"; an exception without a decision number is an ERROR. A report is CLEAN only
  through them. Inputs given as "n/a: <reason>" show as "SKIPPED (n/a: <reason>)", never a silent skip (retro row 4).

Usage (from the job folder):
  python -X utf8 ..\\_tools\\run_gates.py WORK\\REF<epoch>_x.docx --original original_from_author\\x.docx
         [--master WORK\\x_for_ai.md --source-md WORK\\x_source.md] [--sheet rows.tsv] [--top "Heading 1"]
         [--series-verified WORK\\series_verified.txt] [--job-config job_config.json] [--toc-state fresh|stale]
         [--out DELIVERY\\GATE_REPORT.md]
Exit 0 only when every checked gate passes. Raw output of each gate goes to <report folder>\\GATE_RAW\\.
Before the edit the gates are expected to fail on the author's own text: that is the baseline."""
import argparse, collections, csv, json, os, re, subprocess, sys

HERE = os.path.dirname(os.path.abspath(__file__))
NOCS = os.path.join(HERE, 'data', 'nocs_export_20261030.csv')


def run(script, *args, cwd=None):
    cmd = [sys.executable, '-X', 'utf8', os.path.join(HERE, script), *args]
    env = dict(os.environ, PYTHONIOENCODING='utf-8')
    p = subprocess.run(cmd, capture_output=True, text=True, encoding='utf-8', errors='replace', cwd=cwd, env=env)
    return p.returncode, (p.stdout or '') + (p.stderr or '')


def na(v):
    """A gate input given as "n/a: <reason>" (retro row 4): the reason, else None."""
    return v.strip() if isinstance(v, str) and v.strip().lower().startswith('n/a') else None


def main():
    a = argparse.ArgumentParser()
    a.add_argument('docx'); a.add_argument('--original'); a.add_argument('--master'); a.add_argument('--source-md')
    a.add_argument('--sheet'); a.add_argument('--top'); a.add_argument('--name', default='doc'); a.add_argument('--series-verified')
    a.add_argument('--job-config', help='job_config.json: "gates" "exceptions" (logged exceptions) and "heading_abbr_exceptions"')
    a.add_argument('--toc-state', choices=('fresh', 'stale'), help='set by word_round.py: is the ToC updated after the last text change?')
    a.add_argument('--out', default=os.path.join('DELIVERY', 'GATE_REPORT.md'))
    a = a.parse_args()
    out_dir = os.path.dirname(os.path.abspath(a.out)); raw = os.path.join(out_dir, 'GATE_RAW')
    os.makedirs(raw, exist_ok=True)
    rows = []
    why = {k: na(getattr(a, k)) for k in ('original', 'master', 'source_md', 'sheet')}
    for k in why:
        if why[k]:
            setattr(a, k, None)
    skip = lambda *ks: next((f'SKIPPED ({why[k]})' for k in ks if why[k]), None)

    def add(gate, status, detail, text=''):
        rows.append((gate, status, detail))
        open(os.path.join(raw, gate + '.txt'), 'w', encoding='utf-8').write(text)

    # logged exceptions (retro row 5, VGGT D118/D120): a ruled finding is subtracted only with its decision number
    cfg = json.load(open(a.job_config, encoding='utf-8')) if a.job_config and os.path.exists(a.job_config) else {}
    gcfg = cfg.get('gates') or {}
    exc = gcfg.get('exceptions') or cfg.get('exceptions') or []
    no_dec = [e for e in exc if not str(e.get('decision') or '').strip()]
    if no_dec:
        add('exceptions', 'ERROR', f'{len(no_dec)} logged exception(s) without a decision number: ' + '; '.join(json.dumps(e, ensure_ascii=False)[:80] for e in no_dec[:3]))

    def logged(gate, rule, action, text):
        for e in exc:
            if e.get('gate') != gate or not str(e.get('decision') or '').strip():
                continue
            if e.get('rule') and e['rule'] not in (rule, action):
                continue
            if e.get('match') and not re.search(e['match'], text):
                continue
            return str(e['decision'])
        return None

    def plus(decs):
        return f' (+{len(decs)} logged: {", ".join(dict.fromkeys(decs))})' if decs else ''

    # docx_audit
    tsv = os.path.join(raw, 'docx_audit_findings.tsv')
    fcsv = os.path.join(raw, os.path.splitext(os.path.basename(a.docx))[0] + '_nocs_findings.csv')
    for f in (tsv, fcsv):  # never read a stale file from an earlier run
        if os.path.exists(f): os.remove(f)
    rc, t = run('docx_audit.py', a.docx, '--name', a.name, '--out', tsv)
    found = list(csv.reader(open(tsv, encoding='utf-8-sig', newline=''), delimiter='\t'))[1:] if os.path.exists(tsv) else []
    if found:
        apply_rows, decs = [], []
        for r in found:
            if len(r) < 6 or r[3] != 'Apply':
                continue
            d = logged('docx_audit', r[1], r[3], '\t'.join(r))
            (decs.append(d) if d else apply_rows.append(r))
        apply_n = len(apply_rows)
        by = collections.Counter(r[1] for r in apply_rows)
        add('docx_audit', 'PASS' if apply_n == 0 else 'FAIL',
            f'Apply {apply_n}{plus(decs)}' + ('; ' + ', '.join(f'{r} {n}' for r, n in by.most_common(8)) if by else ''), t)
    else:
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
    if m and os.path.exists(fcsv):
        left, decs = 0, []
        for r in csv.DictReader(open(fcsv, encoding='utf-8-sig', newline='')):
            if r.get('Action') != 'Apply':
                continue
            d = logged('nocs_check', r.get('Rule', ''), 'Apply', '\t'.join(str(v) for v in r.values()))
            if d: decs.append(d)
            else: left += 1
        add('nocs_check', 'PASS' if left == 0 else 'FAIL', f'Apply {left}{plus(decs)}, Verify {m.group(2)}', t)
    else:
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
        add('footnote_check', 'SKIPPED', skip('master', 'original') or 'needs --master and --original (not given)')

    # check_labels
    if a.master and a.source_md:
        rc, t = run('check_labels.py', a.source_md, a.master)
        add('check_labels', 'PASS' if rc == 0 else 'FAIL', ' '.join(t.split())[:160], t)
    else:
        add('check_labels', 'SKIPPED', skip('master', 'source_md') or 'needs --master and --source-md (not given)')

    # sheet_quote_check
    if a.sheet:
        rc, t = run('sheet_quote_check.py', a.docx, a.sheet)
        m = re.search(r'(\d+)\s+not found|not found:\s*(\d+)', t, re.I)
        add('sheet_quote_check', 'PASS' if (m and (m.group(1) or m.group(2)) == '0') else 'FAIL', ' '.join(t.split())[:160], t)
    else:
        add('sheet_quote_check', 'SKIPPED', skip('sheet') or 'needs --sheet (not given)')

    # acr_audit_postedit (information)
    if a.top:
        rc, t = run('acr_audit_postedit.py', a.docx, a.top)
        add('acr_audit_postedit', 'INFO', f'{len(t.splitlines())} line(s); see GATE_RAW', t)
    else:
        add('acr_audit_postedit', 'SKIPPED', 'needs --top (chapter heading style, e.g. "Heading 1")')

    # acr_gate (retro row 13, FAO27112026 E02-E06, E19): A and B fail, C and D are Verify
    ops_f = os.path.join(raw, 'acr_gate_ops.json')
    rc, t = run('acr_gate.py', a.docx, '--ops', ops_f, *(['--top', a.top] if a.top else []))
    m = re.search(r'findings (\d+); failing (\d+)', t)
    if m:
        nv = len(re.findall(r'^\s+VERIFY ', t, re.M))
        add('acr_gate', 'PASS' if m.group(2) == '0' and rc == 0 else 'FAIL',
            f'failing {m.group(2)} (unused list entries, list order); Verify {nv} (see GATE_RAW/acr_gate.txt)'
            + ('; fix ops: GATE_RAW/acr_gate_ops.json' if m.group(2) != '0' else ''), t)
    else:
        add('acr_gate', 'ERROR', t.strip()[-200:], t)

    # series_defaults_check (retro row 14, FAO27112026 E08, E09, E24): S2 and S9 hits must be fixed or decided
    hits_f = os.path.join(raw, 'series_defaults_hits.tsv')
    rc, t = run('series_defaults_check.py', a.docx, '--out', os.path.join(raw, 'series_defaults_check.md'), '--hits', hits_f,
                *(['--job-config', a.job_config] if a.job_config else []))
    if rc == 0 and os.path.exists(hits_f):
        hits = [l.rstrip('\n').split('\t', 1) for l in open(hits_f, encoding='utf-8') if '\t' in l]
        decided = set()
        if a.series_verified and os.path.exists(a.series_verified):
            decided = {' '.join(l.split()) for l in open(a.series_verified, encoding='utf-8-sig') if l.strip()}
        open_h, decs = [], []
        for i, s in hits:
            d = None if s in decided else logged('series_defaults', i, 'Verify', s)
            if d: decs.append(d)
            elif s not in decided: open_h.append((i, s))
        det = (f'Verify {len(open_h)} not decided{plus(decs)}: ' + '; '.join(f'{i} "{s[:40]}"' for i, s in open_h[:4])) if open_h else \
              f'S2/S9 hits {len(hits)}, all decided{plus(decs)}'
        add('series_defaults', 'PASS' if not open_h else 'FAIL', det, t + '\n' + open(hits_f, encoding='utf-8').read())
    else:
        add('series_defaults', 'ERROR', t.strip()[-200:], t)

    # sentence_cap (retro row 19, VGGT D110): a sentence over 34 words introduced by the edit fails
    if why['original']:
        add('sentence_cap', 'SKIPPED', f'SKIPPED ({why["original"]})')
    else:
        rc, t = run('sentence_cap.py', a.docx, *(['--original', a.original] if a.original else []), '--out', os.path.join(raw, 'sentence_cap.tsv'))
        m = re.search(r'introduced (\d+), in the original (\d+)', t)
        add('sentence_cap', ('PASS' if m.group(1) == '0' and rc == 0 else 'FAIL') if m else 'ERROR',
            f'over 34 words: introduced {m.group(1)}, in the original {m.group(2)} (Verify)' if m else t.strip()[-200:], t)

    # toc_fresh (retro row 7, VGGT guide v01-v03): set by word_round.py from the round history
    if a.toc_state:
        add('toc_fresh', 'PASS' if a.toc_state == 'fresh' else 'FAIL',
            'ToC updated after the last text change' if a.toc_state == 'fresh' else 'ToC stale: text changed after the last toc round; end with --step toc')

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
