r"""final_check_receipt.py: the receipt that proves the final check (JWGD, Phase 10) ran on the exact delivered file (28 Nov 2026, decision 29).

  write:  python -I -X utf8 final_check_receipt.py write --docx DELIVERED.docx --doc MAIN --editor-tsv WORK\<job>_CommentSheet_EDITOR.tsv
                [--author 3] [--editor-fixed 12] --out WORK\delivery_build\FINAL_CHECK_RECEIPT.md
  verify: python -I -X utf8 final_check_receipt.py verify --docx DELIVERED.docx --receipt DELIVERY\MAIN\FINAL_CHECK_RECEIPT.md

The receipt stores the sha256 of the DOCX. `verify` exits 0 only when the checksum matches the file now on disk and the result is PASS
(no open Editor item); editing the file afterwards voids the receipt, so the final check is rerun. package_delivery.py calls verify.

House rule H7 (30 Nov 2026, FAO27112026 D54, retro row 22): every Editor row on the live sheet is actioned and archived with its
resolution before delivery, so the Editor tab is 0. `write` reads the Editor tab exported from the live sheet (--editor-tsv) and
refuses, writing nothing, while it has any row. --open is taken from that count; --no-editor-sheet REASON (a job with no live
sheet) is recorded in the receipt."""
import argparse, csv, hashlib, io, re, sys, time


def sha(path):
    return hashlib.sha256(open(path, 'rb').read()).hexdigest()


def editor_rows(tsv):
    """Data rows on an exported Editor tab (header row skipped, empty rows ignored)."""
    rows = list(csv.reader(io.StringIO(open(tsv, encoding='utf-8-sig').read()), dialect='excel-tab'))
    return [r for r in rows[1:] if any((c or '').strip() for c in r)]


def verify(docx, receipt):
    t = open(receipt, encoding='utf-8').read()
    m = re.search(r'Delivered file sha256: ([0-9a-f]{64})', t)
    res = re.search(r'Result: (PASS|OPEN)', t)
    if not m or not res:
        return False, 'receipt unreadable'
    if m.group(1) != sha(docx):
        return False, 'the file changed after the final check (checksum differs): run the final check again'
    if res.group(1) != 'PASS':
        return False, 'the receipt records open Editor items'
    return True, 'final-check receipt matches the file'


if __name__ == '__main__':
    ap = argparse.ArgumentParser(); ap.add_argument('mode', choices=['write', 'verify']); ap.add_argument('--docx', required=True)
    ap.add_argument('--doc'); ap.add_argument('--open', type=int, default=None); ap.add_argument('--author', type=int, default=0)
    ap.add_argument('--editor-fixed', type=int, default=0); ap.add_argument('--out'); ap.add_argument('--receipt')
    ap.add_argument('--editor-tsv', help='Editor tab exported from the live comment sheet (must have no rows)')
    ap.add_argument('--no-editor-sheet', metavar='REASON', help='only for a job with no live comment sheet')
    a = ap.parse_args()
    if a.mode == 'write':
        if not a.out or not a.doc:
            sys.exit('write needs --doc, --editor-tsv and --out')
        if a.editor_tsv:
            ed = editor_rows(a.editor_tsv)
            if ed:
                print(f'STOP: the Editor tab still has {len(ed)} row(s) (house rule H7: action each one in a Word round or rule it, '
                      'archive it with its resolution, export the tab again). No receipt written.')
                for r in ed[:20]:
                    print('  ' + ' | '.join(' '.join((c or '').split())[:60] for c in r[:3]))
                sys.exit(2)
            a.open = 0
        elif a.no_editor_sheet:
            a.open = a.open or 0
        else:
            sys.exit('write needs --editor-tsv (the Editor tab exported from the live sheet), or --no-editor-sheet REASON')
        L = ['# Final check receipt (JWGD procedure, Phase 10)', '', f'Document: {a.doc}', f'Date: {time.strftime("%Y-%m-%d %H:%M")}',
             f'Delivered file: {a.docx}', f'Delivered file sha256: {sha(a.docx)}',
             f'Editor items fixed: {a.editor_fixed}', f'Editor items open: {a.open}', f'Author items on the live sheet: {a.author}',
             f'Editor tab checked: {a.editor_tsv if a.editor_tsv else "no live sheet: " + a.no_editor_sheet}',
             f'Result: {"PASS" if a.open == 0 else "OPEN"}']
        open(a.out, 'w', encoding='utf-8').write('\n'.join(L) + '\n'); print('\n'.join(L[-3:]))
        sys.exit(0 if a.open == 0 else 1)
    ok, msg = verify(a.docx, a.receipt)
    print(('OK: ' if ok else 'STOP: ') + msg); sys.exit(0 if ok else 1)
