"""csv_to_ops.py: turn the final check's *_editor_changes.csv into para_ops `replace` ops (30 Nov 2026, FAO27112026 retro row 12).

The CSV has a header row and the columns current, replacement (any header names; a third column, if present, is the
count the checker found). Each `current` is counted in the DOCX the round starts from, and the op's `expect` is set to
the number of body paragraphs (text boxes included) that contain it, so a wrong count shows as MISMATCH in the dry run.

A row is held back for Word (listed, not turned into an op) when:
  - `current` is not found in the body, or is found in a footnote or endnote (para_ops does not edit notes);
  - a paragraph holds `current` more than once and the replacement contains `current` (repeating the op would loop);
  - the CSV's own count differs from the count in the DOCX.
A paragraph that holds `current` k times gets the op k times (each pass replaces the next occurrence).

Usage:
  python -I -X utf8 csv_to_ops.py <parent.docx> <editor_changes.csv> <ops_out.json>
Then: word_round.py round --note "final-check CSV" --ops <ops_out.json> --dry, then the same without --dry.
word_round.py round --csv <editor_changes.csv> does both steps in one command.
"""
import csv, io, json, os, re, sys, zipfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'


def read_csv(path):
    raw = open(path, encoding='utf-8-sig').read()
    rows = list(csv.reader(io.StringIO(raw)))
    out = []
    for r in rows[1:]:
        if not r or not (r[0] or '').strip():
            continue
        cnt = None
        if len(r) > 2 and (r[2] or '').strip().isdigit():
            cnt = int(r[2])
        out.append((r[0], r[1] if len(r) > 1 else '', cnt))
    return out


def note_texts(path):
    from lxml import etree
    out = []
    with zipfile.ZipFile(path) as z:
        for name in ('word/footnotes.xml', 'word/endnotes.xml'):
            try:
                root = etree.fromstring(z.read(name))
            except KeyError:
                continue
            for p in root.iter(W + 'p'):
                out.append(''.join(t.text or '' for t in p.iter(W + 't')))
    return out


def build(docx_path, csv_path):
    """Returns (ops, held) where held is a list of (current, replacement, reason)."""
    import docx, para_ops
    d = docx.Document(docx_path)
    body = [para_ops.text(p) for p in para_ops.paras(d)]
    notes = note_texts(docx_path)
    ops, held = [], []
    for cur, rep, cnt in read_csv(csv_path):
        per = [t.count(cur) for t in body]
        n_body = sum(per); n_notes = sum(t.count(cur) for t in notes)
        if n_notes:
            held.append((cur, rep, f'{n_notes} in notes (para_ops does not edit notes)')); continue
        if not n_body:
            held.append((cur, rep, 'not found in the body')); continue
        if cnt is not None and cnt != n_body:
            held.append((cur, rep, f'CSV count {cnt}, DOCX count {n_body}')); continue
        k = max(per)
        if k > 1 and cur in rep:
            held.append((cur, rep, f'{k} times in one paragraph and the replacement contains the text')); continue
        for i in range(1, k + 1):
            ops.append({'op': 'replace', 'find': re.escape(cur), 'old': cur, 'new': rep,
                        'expect': sum(1 for x in per if x >= i)})
    return ops, held


def report(held):
    if held:
        print(f'{len(held)} row(s) held back for Word:')
        for cur, rep, why in held:
            print(f'  HOLD  {cur[:60]!r} -> {rep[:60]!r}: {why}')


if __name__ == '__main__':
    if len(sys.argv) != 4:
        sys.exit(__doc__)
    ops, held = build(sys.argv[1], sys.argv[2])
    json.dump(ops, open(sys.argv[3], 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    print(f'{len(ops)} replace op(s) written to {sys.argv[3]}')
    report(held)
