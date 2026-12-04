"""finalize_sheet.py: the author comment sheet as it goes back at finalization (retro row 3, VGGT D116, 4 Dec 2026).

Replaces the job-local ROUNDS\\build_sheets.py of the VGGT job, which had every note hard-coded. The returned workbook
is copied unchanged; on every theme sheet two columns are added after Remarks: Status and Editor note. The Overview
sheet gets the Status counts. The notes come from a TSV the job session writes while it applies the answers:

  ID <TAB> Status <TAB> Editor note          (one row per question; a header row "ID Status Editor note" is allowed)

Status is one of: Implemented · Partly implemented · Not implemented (references/comment-sheet.md, "Build, return and
finalisation"). The Editor note says in plain English what was done and where, or why not. A row the author's answer
made unnecessary is Implemented, note "No longer needed" (D121.4).

Usage (from the job folder):
  python -I -X utf8 ..\\_tools\\finalize_sheet.py --returned WORK\\AUTHOR_RESPONSES_<date>\\<sheet>.xlsx
         --sent DELIVERY\\<doc>\\REF<epoch>_<name>_CommentSheet.xlsx (the sheet as it was sent; from backup\\ once replaced)
         --notes WORK\\<doc>_status.tsv --out WORK\\delivery_build\\REF<epoch>_<name>_CommentSheet.xlsx
  --no-answer   the sheet came back blank (D116a): every row "Not implemented", note "Not implemented: no answer
                received"; refused if any Remarks cell has text. --notes is then not needed.
Refuses, writing nothing, when a row has no Status, a Status is outside the vocabulary, an ID in the notes is not on
the sheet (or twice in the notes), the first four columns (ID, Position, Issue, Comment) differ from the sheet that was
sent, or the workbook already has a Status column."""
import argparse, collections, copy, csv, os, sys

import openpyxl
from openpyxl.styles import Alignment, Font

STATUSES = ('Implemented', 'Partly implemented', 'Not implemented')
NO_ANSWER = 'Not implemented: no answer received'


def v(x):
    return '' if x is None else ' '.join(str(x).split())


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('--returned', required=True); ap.add_argument('--sent', required=True); ap.add_argument('--out', required=True)
    ap.add_argument('--notes'); ap.add_argument('--no-answer', action='store_true')
    a = ap.parse_args()
    if not a.notes and not a.no_answer:
        sys.exit('Give --notes <doc>_status.tsv (ID, Status, Editor note), or --no-answer for a sheet returned blank.')
    if os.path.exists(a.out):
        sys.exit(f'Refused: {a.out} exists. Move it to backup\\ first.')
    err = []
    notes = {}
    if a.notes:
        for i, r in enumerate(csv.reader(open(a.notes, encoding='utf-8-sig', newline=''), delimiter='\t'), 1):
            if not r or not ''.join(r).strip() or (i == 1 and r[0].strip().lower() == 'id'):
                continue
            r = (r + ['', '', ''])[:3]
            rid, st, nt = (x.strip() for x in r)
            if rid in notes:
                err.append(f'notes line {i}: ID {rid} given twice')
            if st not in STATUSES:
                err.append(f'notes line {i}: ID {rid}: Status "{st}" is not one of {", ".join(STATUSES)}')
            if not nt:
                err.append(f'notes line {i}: ID {rid}: no Editor note')
            notes[rid] = (st, nt)
    wb = openpyxl.load_workbook(a.returned)
    sent = openpyxl.load_workbook(a.sent, data_only=True)
    seen = set(); count = collections.Counter(); plan = []
    for ws in wb.worksheets:
        if ws.title == 'Overview':
            continue
        hdr = [c.value for c in ws[1]]
        if any(v(h).lower() == 'status' for h in hdr):
            err.append(f'{ws.title}: already has a Status column (give the workbook as the author returned it)'); continue
        if ws.title not in sent.sheetnames:
            err.append(f'{ws.title}: not in the sheet that was sent'); continue
        ss = sent[ws.title]
        n = max(i for i, h in enumerate(hdr, 1) if h)  # last used header column (Remarks)
        rem = next((i for i, h in enumerate(hdr, 1) if v(h).lower() == 'remarks'), n)
        for r in range(1, max(ws.max_row, ss.max_row) + 1):
            mine = [v(ws.cell(r, c).value) for c in range(1, 5)]; theirs = [v(ss.cell(r, c).value) for c in range(1, 5)]
            if mine != theirs:
                err.append(f'{ws.title} row {r}: first four columns differ from the sheet that was sent ({mine[0] or "-"}: {[m for m, t in zip(mine, theirs) if m != t][:1]})')
        for r in range(2, ws.max_row + 1):
            rid = v(ws.cell(r, 1).value)
            if not rid:
                continue
            seen.add(rid)
            if a.no_answer:
                if v(ws.cell(r, rem).value):
                    err.append(f'{ws.title} {rid}: --no-answer, but Remarks has text'); continue
                st, nt = 'Not implemented', NO_ANSWER
            elif rid not in notes:
                err.append(f'{ws.title} {rid}: no Status in the notes'); continue
            else:
                st, nt = notes[rid]
            plan.append((ws, n, r, st, nt)); count[st] += 1
    for rid in sorted(set(notes) - seen):
        err.append(f'notes: ID {rid} is not on the sheet')
    if err:
        print('Refused, nothing written:'); print('\n'.join('  ' + e for e in err)); sys.exit(1)
    done = set()
    for ws, n, r, st, nt in plan:
        if ws.title not in done:
            done.add(ws.title)
            h = ws.cell(1, n)
            for j, title, w in ((n + 1, 'Status', 18), (n + 2, 'Editor note', 70)):
                c = ws.cell(1, j, title)
                c.font = copy.copy(h.font); c.fill = copy.copy(h.fill); c.alignment = copy.copy(h.alignment); c.border = copy.copy(h.border)
                ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width = w
        for j, val in ((n + 1, st), (n + 2, nt)):
            ws.cell(r, j, val).alignment = Alignment(wrap_text=True, vertical='top')
    if 'Overview' in wb.sheetnames:
        ov = wb['Overview']; r = ov.max_row + 2
        ov.cell(r, 1, 'Status').font = Font(bold=True); ov.cell(r, 2, 'Rows').font = Font(bold=True)
        for st in STATUSES:
            r += 1; ov.cell(r, 1, st); ov.cell(r, 2, count[st])
        r += 1; ov.cell(r, 1, 'Total').font = Font(bold=True); ov.cell(r, 2, sum(count.values())).font = Font(bold=True)
    os.makedirs(os.path.dirname(os.path.abspath(a.out)), exist_ok=True)
    wb.save(a.out)
    print(f'{a.out}: {len(plan)} rows; ' + ', '.join(f'{st} {count[st]}' for st in STATUSES))


if __name__ == '__main__':
    main()
