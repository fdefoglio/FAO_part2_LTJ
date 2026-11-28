"""fao_v0_formatting.py: the text-unchanged formatting fixes for version 0 (28 Nov 2026, from VGGT decisions 59-62, 75).

Runs, in order, on a copy: bold_cleanup.py (S14: no bold in running text), run_format_normalise.py (stray run
size, colour, spacing), footnote_format.py (note text in the original's dominant size; Calibri unless --font).
Dry run prints what each would change. --apply writes the output and VERIFIES that every paragraph of the body,
tables, text boxes and footnotes reads exactly as before; any difference deletes the output and exits 1.

  python -I -X utf8 fao_v0_formatting.py IN.docx --original AUTHOR.docx            (dry run)
  python -I -X utf8 fao_v0_formatting.py IN.docx --original AUTHOR.docx --apply OUT.docx [--font Calibri] [--skip bold,run,footnote]

Not included on purpose: spacing_normalise.py (its 12/4/12 pt values and its start heading are VGGT's; the thesis
preflight A7 already moves empty-paragraph spacing into Space Before/After); heading and box-title uniformity
(docx_audit DLV-titleformat reports them; they need a decision on the size)."""
import argparse, collections, os, re, shutil, subprocess, sys, tempfile, zipfile
from lxml import etree

TOOLS = r'C:\Temp\Research-LE\_tools'
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'


def run(script, *args):
    p = subprocess.run([sys.executable, '-X', 'utf8', os.path.join(TOOLS, script), *args], capture_output=True,
                       text=True, encoding='utf-8', errors='replace', env=dict(os.environ, PYTHONIOENCODING='utf-8'))
    return p.returncode, (p.stdout + p.stderr).strip()


def paragraph_texts(path):
    z = zipfile.ZipFile(path); out = []
    for part in ('word/document.xml', 'word/footnotes.xml', 'word/endnotes.xml'):
        if part in z.namelist():
            root = etree.fromstring(z.read(part))
            out += [''.join(t.text or '' for t in p.iter(W + 't')) for p in root.iter(W + 'p')]
    return out


def footnote_size(original):
    """Dominant text-run size (half-points) of the original's footnotes: direct sz, else the FootnoteText style."""
    z = zipfile.ZipFile(original)
    if 'word/footnotes.xml' not in z.namelist():
        return '16'
    fn = etree.fromstring(z.read('word/footnotes.xml')); c = collections.Counter()
    for f in fn.iter(W + 'footnote'):
        if f.get(W + 'type') in ('separator', 'continuationSeparator'):
            continue
        for r in f.iter(W + 'r'):
            if r.find(W + 'footnoteRef') is not None or not ''.join(t.text or '' for t in r.iter(W + 't')).strip():
                continue
            sz = r.find(W + 'rPr/' + W + 'sz')
            c[sz.get(W + 'val') if sz is not None else None] += 1
    direct = [(n, k) for k, n in c.items() if k]
    if direct:
        return max(direct)[1]
    st = etree.fromstring(z.read('word/styles.xml'))
    for s in st.iter(W + 'style'):
        if s.get(W + 'styleId') in ('FootnoteText', 'footnotetext'):
            sz = s.find(W + 'rPr/' + W + 'sz')
            if sz is not None:
                return sz.get(W + 'val')
    return '16'


def main():
    a = argparse.ArgumentParser()
    a.add_argument('docx'); a.add_argument('--original'); a.add_argument('--apply'); a.add_argument('--font', default='Calibri')
    a.add_argument('--skip', default='')
    a = a.parse_args()
    skip = set(a.skip.split(','))
    size = footnote_size(a.original or a.docx)
    steps = [('bold', 'bold_cleanup.py', []), ('run', 'run_format_normalise.py', []),
             ('footnote', 'footnote_format.py', ['--size', size, '--font', a.font])]
    steps = [s for s in steps if s[0] not in skip]
    tmp = tempfile.mkdtemp(prefix='fao_v0_')
    cur = a.docx
    for i, (name, script, extra) in enumerate(steps):
        out = os.path.join(tmp, f'{i}_{name}.docx')
        rc, t = run(script, cur, out, *extra, *([] if a.apply else ['--dry']))
        print(f'[{name}] exit {rc}: ' + ' '.join(t.split())[:300])
        if rc != 0:
            sys.exit(1)
        if a.apply:
            cur = out
    if not a.apply:
        print(f'Dry run. Footnote size would be {int(size) / 2:g} pt, font {a.font}. Add --apply OUT.docx to write.')
        return
    before, after = paragraph_texts(a.docx), paragraph_texts(cur)
    if before != after:
        bad = next((i for i, (x, y) in enumerate(zip(before, after)) if x != y), min(len(before), len(after)))
        print(f'FAILED: text changed (first difference at paragraph {bad}); nothing written.')
        sys.exit(1)
    shutil.copy(cur, a.apply)
    print(f'Written {a.apply}; {len(before)} paragraphs, text unchanged.')


if __name__ == '__main__':
    main()
