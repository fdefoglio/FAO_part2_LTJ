"""package_delivery.py: put one finished document into DELIVERY with the FAO delivery names (28 Nov 2026, VGGT item 48).

  DELIVERY\\<doc>\\REF<epoch>_<original name>_Edited.docx
  DELIVERY\\<doc>\\REF<epoch>_<original name>_CommentSheet.xlsx     (one epoch per document, shared by both files)
  DELIVERY\\<doc>\\<stem>_nocs_receipt.md, GATE_REPORT.md            (copied when given)

Usage (from the job folder):
  python -I -X utf8 ..\\_tools\\package_delivery.py --doc MAIN --original original_from_author\\x.docx
         --edited WORK\\final.docx [--sheet WORK\\sheet.xlsx] [--receipt X_nocs_receipt.md] [--gate DELIVERY\\GATE_REPORT.md] [--epoch N]
Refuses to overwrite an existing delivery file (move the old one to backup\\ first). Run run_gates.py on --edited first:
the packager stops when --gate is given and its result line is not "ALL CHECKED GATES PASS"."""
import argparse, os, re, shutil, sys, time

a = argparse.ArgumentParser()
a.add_argument('--doc', required=True); a.add_argument('--original', required=True); a.add_argument('--edited', required=True)
a.add_argument('--sheet'); a.add_argument('--receipt'); a.add_argument('--gate'); a.add_argument('--epoch', type=int)
a.add_argument('--out', default='DELIVERY')
a = a.parse_args()

if a.gate:
    ok = 'ALL CHECKED GATES PASS' in open(a.gate, encoding='utf-8').read()
    if not ok:
        sys.exit(f'Stopped: {a.gate} is not clean. Fix the gates (or log the exceptions and rerun) before packaging.')
stem = re.sub(r'^REF\d+_', '', os.path.splitext(os.path.basename(a.original))[0])
epoch = a.epoch or int(time.time())
dest = os.path.join(a.out, a.doc); os.makedirs(dest, exist_ok=True)
pairs = [(a.edited, f'REF{epoch}_{stem}_Edited.docx')]
if a.sheet:
    pairs.append((a.sheet, f'REF{epoch}_{stem}_CommentSheet.xlsx'))
if a.receipt:
    pairs.append((a.receipt, os.path.basename(a.receipt)))
if a.gate:
    pairs.append((a.gate, 'GATE_REPORT.md'))
for src, name in pairs:
    d = os.path.join(dest, name)
    if os.path.exists(d):
        sys.exit(f'Stopped: {d} exists; move it to backup\\ first.')
for src, name in pairs:
    shutil.copy2(src, os.path.join(dest, name)); print('->', os.path.join(dest, name))
