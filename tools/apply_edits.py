r"""apply_edits.py: the label-keyed edit applier, the standard route for Phases 3-4 when no subagents run
(30 Nov 2026, FAO27112026 D46, retro row 20: 546 edits, labels identical, word drift +0.75%).

Edits are written as Python lists in an edits folder, one file per range:
  edits_A.py, edits_B.py ...   E = [(label, old, new, pass, rule), ...]
      `old` must occur exactly once in that label's line of the export; `old` = "*" replaces the whole line after the label.
  globals_Z.py (optional)      G = [(regex, replacement, rule, labels_excluded), ...]
      applied after the label edits to every body label before --global-end (default: the References heading).
Files are applied in name order. Nothing is written to the export itself.

Usage (from the job folder):
  python -I -X utf8 ..\_tools\apply_edits.py --source WORK\REF<epoch>_x_for_ai.md --edits WORK\edit
         --out WORK\edit\x_edited.md [--log WORK\edit\edit_log.csv] [--global-end 360]
Output keeps the export's line endings. The log (Label, Pass, Rule, Original, Replacement) feeds the comment sheet.
Exit 1 if any edit fails (label missing, or `old` found 0 or 2+ times): fix the edit file and rerun; the output is
still written so the failures can be read in context."""
import argparse, csv, glob, importlib.util, os, re, sys


def load(path, name):
    sp = importlib.util.spec_from_file_location(name, path); m = importlib.util.module_from_spec(sp); sp.loader.exec_module(m)
    return m


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('--source', required=True); ap.add_argument('--edits', required=True); ap.add_argument('--out', required=True)
    ap.add_argument('--log'); ap.add_argument('--global-end', help='label where the global stage stops (default: the References heading)')
    a = ap.parse_args()
    raw = open(a.source, 'rb').read().decode('utf-8')
    nl = '\r\n' if '\r\n' in raw else '\n'
    lines = raw.split(nl)
    idx = {}
    for i, l in enumerate(lines):
        m = re.match(r'^\[(\^?[^\]\s]+)\]:? ?', l)
        if m and not l.startswith('<!--'):
            idx.setdefault(m.group(1), i)
    E = []
    files = sorted(glob.glob(os.path.join(a.edits, 'edits_*.py')))
    for n, f in enumerate(files):
        E += [(os.path.basename(f),) + tuple(e) for e in load(f, f'edits_{n}').E]
    bad = 0; log = []
    for f, lab, old, new, ps, rule in E:
        i = idx.get(lab)
        if i is None:
            print('NO LABEL', f, lab); bad += 1; continue
        if old == '*':
            pre = re.match(r'^\[[^\]]+\]:? ?', lines[i]).group(0)
            log.append([lab, ps, rule, lines[i][len(pre):], new]); lines[i] = pre + new; continue
        n = lines[i].count(old)
        if n != 1:
            print(f'COUNT {n}', f, lab, repr(old[:60])); bad += 1; continue
        lines[i] = lines[i].replace(old, new); log.append([lab, ps, rule, old, new])
    gz = os.path.join(a.edits, 'globals_Z.py')
    if os.path.exists(gz):
        g = load(gz, 'globals_Z')
        if a.global_end:
            end = next((i for i, l in enumerate(lines) if l.startswith(f'[{a.global_end}]')), None)
            if end is None:
                sys.exit(f'--global-end {a.global_end}: label not found')
        else:
            end = next((i for i, l in enumerate(lines)
                        if re.match(r'^\[[^\]\s]+\]:? ?#+\s*(\d+(\.\d+)*\.?\s*)?(References|Bibliography)\s*$', l, re.I)), len(lines))
        print(f'global stage: lines before {lines[end][:40]!r}' if end < len(lines) else 'global stage: whole file (no References heading)')
        for i in range(end):
            m = re.match(r'^\[([^\]\s]+)\]', lines[i])
            if not m or lines[i].startswith('<!--'):
                continue
            for rx, rep, rule, excl in g.G:
                if m.group(1) in excl:
                    continue
                for mm in list(re.finditer(rx, lines[i])):
                    log.append([m.group(1), 'global', rule, mm.group(0), re.sub(rx, rep, mm.group(0))])
                lines[i] = re.sub(rx, rep, lines[i])
    open(a.out, 'wb').write(nl.join(lines).encode('utf-8'))
    logp = a.log or os.path.join(os.path.dirname(os.path.abspath(a.out)), 'edit_log.csv')
    with open(logp, 'w', encoding='utf-8-sig', newline='') as fh:
        w = csv.writer(fh, quoting=csv.QUOTE_ALL); w.writerow(['Label', 'Pass', 'Rule', 'Original', 'Replacement']); w.writerows(log)
    wc = lambda s: len(re.findall(r"[\w’'-]+", s))
    w0, w1 = wc(raw), wc('\n'.join(lines))
    print(f'edit files {len(files)}, edits {len(log)}, failed {bad}, words {w0} -> {w1} ({(w1 - w0) / max(w0, 1):+.2%})')
    print(f'Written: {a.out}\nLog: {logp}')
    sys.exit(1 if bad else 0)


if __name__ == '__main__':
    main()
