r"""sheet_renumber.py: renumber boxes, tables and figures in the comment-sheet rows after the text was renumbered (28 Nov 2026).

VGGT decision 115: renumbering a box or table must also update the live sheet's issue titles, positions and comments, or the
rows point at numbers that no longer exist. This does it in one pass, with all changes applied at the same time (no chains:
"Box 6 -> Box 5" and "Box 7 -> Box 6" never turn Box 7 into Box 5), and never touches "Box 6.1" or "Box 60".

  python -I -X utf8 sheet_renumber.py ROWS --map "Box 6=Box 5" --map "Box 7=Box 6" [--map-file map.tsv] [--apply OUT] [--report changes.tsv]
  ROWS: the sheet's TSV/CSV export (columns "" / Position / Issue / Comment) or a JSON list of {id, position, issue, comment}
        (or {collection: [..]}). map.tsv: old<TAB>new per line.
Without --apply nothing is written: the report lists every change. With --apply OUT the renumbered rows are written in the
same format. The report keeps the row id (JSON) or row number (TSV) so the same changes can be written back to the live
sheet. Then run sheet_quote_check.py on the delivered DOCX: every quoted position must be found.
Cells that mention several numbers ("Boxes 6 and 7") are listed as CHECK, not changed."""
import argparse, csv, json, re, sys

a = argparse.ArgumentParser()
a.add_argument('rows'); a.add_argument('--map', action='append', default=[]); a.add_argument('--map-file')
a.add_argument('--apply'); a.add_argument('--report')
a = a.parse_args()

pairs = {}
for m in a.map:
    old, new = m.split('=', 1); pairs[old.strip()] = new.strip()
if a.map_file:
    for line in open(a.map_file, encoding='utf-8-sig'):
        if '\t' in line:
            old, new = line.rstrip('\n').split('\t')[:2]; pairs[old.strip()] = new.strip()
if not pairs:
    sys.exit('No mapping: give --map "Box 6=Box 5" or --map-file.')
keys = sorted(pairs, key=len, reverse=True)
rx = re.compile(r'(?<![\w.])(' + '|'.join(re.escape(k) for k in keys) + r')(?![\w])(?!\.\d)')
multi = re.compile(r'\b(Boxes|Tables|Figures|Case examples)\s+[A-Z]?\d')
FIELDS = ('position', 'issue', 'comment')
changes, checks = [], []


def fix(rid, field, text):
    new = rx.sub(lambda m: pairs[m.group(1)], text)
    if new != text:
        changes.append((rid, field, text, new))
    if multi.search(text):
        checks.append((rid, field, text))
    return new


src = a.rows
if src.lower().endswith('.json'):
    data = json.load(open(src, encoding='utf-8-sig'))
    groups = data if isinstance(data, dict) else {'': data}
    for coll, rows in groups.items():
        for i, r in enumerate(rows):
            rid = (coll + ':' if coll else '') + str(r.get('id', i + 1))
            for f in FIELDS:
                if isinstance(r.get(f), str):
                    r[f] = fix(rid, f, r[f])
    if a.apply:
        json.dump(data, open(a.apply, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
else:
    delim = '\t' if src.lower().endswith('.tsv') else ','
    with open(src, encoding='utf-8-sig', newline='') as fh:
        rows = list(csv.reader(fh, delimiter=delim))
    head = rows[0]
    cols = {name.strip().lower(): i for i, name in enumerate(head)}
    idx = [cols[f] for f in FIELDS if f in cols]
    for n, r in enumerate(rows[1:], 1):
        for f in FIELDS:
            if f in cols and cols[f] < len(r):
                r[cols[f]] = fix(f'row{n}', f, r[cols[f]])
    if a.apply:
        with open(a.apply, 'w', encoding='utf-8-sig', newline='') as fh:
            csv.writer(fh, delimiter=delim, quoting=csv.QUOTE_ALL).writerows(rows)

lines = ['id\tfield\tstatus\tbefore\tafter'] + [f'{i}\t{f}\tCHANGED\t{b}\t{n}' for i, f, b, n in changes] \
        + [f'{i}\t{f}\tCHECK (several numbers)\t{t}\t' for i, f, t in checks]
if a.report:
    open(a.report, 'w', encoding='utf-8-sig').write('\n'.join(lines) + '\n')
print(f'{len(changes)} cell(s) changed, {len(checks)} to check by hand' + ('; written to ' + a.apply if a.apply else '; dry run (nothing written)'))
for l in lines[1:13]:
    print('  ' + l.replace('\t', ' | ')[:170])
