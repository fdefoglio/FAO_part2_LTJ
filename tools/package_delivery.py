"""package_delivery.py: put one finished document into DELIVERY with the FAO delivery names (28 Nov 2026, VGGT item 48).

  DELIVERY\\<doc>\\REF<epoch>_<original name>_Edited.docx
  DELIVERY\\<doc>\\REF<epoch>_<original name>_CommentSheet.xlsx     (one epoch per document, shared by both files)
  DELIVERY\\<doc>\\<stem>_nocs_receipt.md, GATE_REPORT.md            (copied when given)

Usage (from the job folder):
  python -I -X utf8 ..\\_tools\\package_delivery.py --doc MAIN --original original_from_author\\x.docx
         --edited WORK\\final.docx [--sheet WORK\\sheet.xlsx] [--receipt X_nocs_receipt.md] [--gate DELIVERY\\GATE_REPORT.md] [--epoch N]
Refuses to overwrite an existing delivery file (move the old one to backup\\ first); a source that already is the
target file (e.g. --final-check DELIVERY\\<doc>\\FINAL_CHECK_RECEIPT.md) is left in place, not copied. Best practice: write the
receipt to WORK\\delivery_build\\ and let the packager copy it in. Run run_gates.py on --edited first:
the packager stops when --gate is given and its result line is not "ALL CHECKED GATES PASS"."""
import argparse, os, re, shutil, sys, time

a = argparse.ArgumentParser()
a.add_argument('--doc', required=True); a.add_argument('--original', required=True); a.add_argument('--edited', required=True)
a.add_argument('--sheet'); a.add_argument('--receipt'); a.add_argument('--gate'); a.add_argument('--epoch', type=int)
a.add_argument('--final-check', help='FINAL_CHECK_RECEIPT.md written by final_check_receipt.py for exactly this --edited file (required)')
a.add_argument('--skip-final-check', metavar='REASON', help='only for a document with no labelled export; recorded in the delivery folder')
a.add_argument('--out', default='DELIVERY')
a = a.parse_args()

# decision 29 (28 Nov 2026): no delivery without the final check (JWGD procedure, Phase 10) on this exact file
if not a.final_check and not a.skip_final_check:
    sys.exit('Stopped: no final-check receipt. Run the final check (Phase 10) and pass --final-check FINAL_CHECK_RECEIPT.md.')
if a.final_check:
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    from final_check_receipt import verify
    ok, msg = verify(a.edited, a.final_check)
    if not ok:
        sys.exit(f'Stopped: {msg}.')
    print(msg)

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
if a.final_check:
    pairs.append((a.final_check, 'FINAL_CHECK_RECEIPT.md'))
in_place = set()
for src, name in pairs:
    d = os.path.join(dest, name)
    if os.path.exists(d):
        if os.path.samefile(src, d):  # retro row 11 (FAO27112026 D56): the source already is the delivery file
            in_place.add(name); continue
        sys.exit(f'Stopped: {d} exists; move it to backup\\ first.')
for src, name in pairs:
    if name in in_place:
        print('=', os.path.join(dest, name), '(already in place)'); continue
    shutil.copy2(src, os.path.join(dest, name)); print('->', os.path.join(dest, name))
if a.skip_final_check:
    note = os.path.join(dest, 'FINAL_CHECK_SKIPPED.md')
    open(note, 'w', encoding='utf-8').write(f'# Final check skipped\n\nReason: {a.skip_final_check}\n\nLog it in DECISIONS.md and tell Frans before sending.\n')
    print('-> FINAL CHECK SKIPPED:', a.skip_final_check, '(logged in', note + ')')
