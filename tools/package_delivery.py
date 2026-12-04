"""package_delivery.py: put one finished document into DELIVERY with the FAO delivery names (28 Nov 2026, VGGT item 48).

  DELIVERY\\<doc>\\REF<epoch>_<original name>_Edited.docx
  DELIVERY\\<doc>\\REF<epoch>_<original name>_CommentSheet.xlsx     (one epoch per document, shared by both files)
  DELIVERY\\<doc>\\REF<epoch>_<original name>_Tracked.docx          (only with --tracked, on Frans's request)
  DELIVERY\\<doc>\\<stem>_nocs_receipt.md, GATE_REPORT.md            (copied when given)

Usage (from the job folder):
  python -I -X utf8 ..\\_tools\\package_delivery.py --doc MAIN --original original_from_author\\x.docx
         --edited WORK\\final.docx [--sheet WORK\\sheet.xlsx] [--receipt X_nocs_receipt.md] [--gate DELIVERY\\GATE_REPORT.md] [--epoch N]
         [--tracked DELIVERY\\REVIEW_TRACKED\\x_TRACKED_v0_vs_vNN.docx]
Refuses to overwrite an existing delivery file (move the old one to backup\\ first); a source that already is the
target file (e.g. --final-check DELIVERY\\<doc>\\FINAL_CHECK_RECEIPT.md) is left in place, not copied. Best practice: write the
receipt to WORK\\delivery_build\\ and let the packager copy it in. Run run_gates.py on --edited first:
the packager stops when --gate is given and its result line is not "ALL CHECKED GATES PASS".

--tracked (retro row 17, VGGT D35/D118, FAO27112026 D60): the Word-compare copy goes to the client only when Frans asks
(log it in DECISIONS.md). It needs the <file>.json sidecar that word_compare.ps1 writes; the sidecar's Revised sha256
must equal the --edited file's. Older *_Tracked.docx / *_track_changes.docx in DELIVERY\\<doc>\\ move to backup\\.

--finalization "<reason>" (retro row 16, VGGT D118/D120): a round limited to the author's answers after delivery.
  python -I -X utf8 ..\\_tools\\package_delivery.py --doc GUIDE --original <x>.docx --edited ROUNDS\\GUIDE\\WORK\\WORD\\v06.docx
         --sheet <finalized sheet>.xlsx --gate ROUNDS\\GUIDE\\WORK\\WORD\\v06_GATE_REPORT.md --finalization "author answers 3 Dec"
         [--v0 ROUNDS\\GUIDE\\WORK\\WORD\\v00.docx] [--zip <name>.zip] [--tracked ...]
  It needs (a) --gate for exactly this file, CLEAN through the logged exceptions, and (b) the diff v00 -> --edited
  (word_round.py diff), written into FINALIZATION_RECEIPT.md in place of a full Phase 10 run. It moves the previous
  delivery files of the document to backup\\<date>_before_final_delivery\\<doc>\\, keeps their REF epoch, and adds the
  client files to DELIVERY\\SEND_<date>\\<zip> (default REF<epoch>_<stem>_FINALIZED_<date>.zip; give the same --zip for
  every document of one delivery). A round that changes anything else runs Phase 10 again."""
import argparse, datetime, glob, hashlib, json, os, re, shutil, sys, time, zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)


def sha(p):
    return hashlib.sha256(open(p, 'rb').read()).hexdigest()


a = argparse.ArgumentParser()
a.add_argument('--doc', required=True); a.add_argument('--original', required=True); a.add_argument('--edited', required=True)
a.add_argument('--sheet'); a.add_argument('--receipt'); a.add_argument('--gate'); a.add_argument('--epoch', type=int)
a.add_argument('--final-check', help='FINAL_CHECK_RECEIPT.md written by final_check_receipt.py for exactly this --edited file (required)')
a.add_argument('--skip-final-check', metavar='REASON', help='only for a document with no labelled export; recorded in the delivery folder')
a.add_argument('--finalization', metavar='REASON', help='author-answer round after delivery: diff receipt instead of Phase 10 (retro row 16)')
a.add_argument('--v0', help='with --finalization: the delivered file the rounds started from (default: v00.docx beside --edited)')
a.add_argument('--zip', help='with --finalization: zip name in DELIVERY\\SEND_<date>\\ (shared by the documents of one delivery)')
a.add_argument('--tracked', help='Word-compare copy for the client, on request (needs the word_compare.ps1 <file>.json sidecar)')
a.add_argument('--out', default='DELIVERY')
a = a.parse_args()
today = datetime.date.today().isoformat()
missing = [f for f in (a.edited, a.sheet, a.receipt, a.gate, a.final_check, a.tracked, a.v0) if f and not os.path.exists(f)]
if missing:  # before anything is moved
    sys.exit('Stopped: not found: ' + ', '.join(missing))

# decision 29 (28 Nov 2026): no delivery without the final check (JWGD procedure, Phase 10) on this exact file
if a.finalization:
    if a.final_check or a.skip_final_check:
        sys.exit('Stopped: --finalization replaces the final-check receipt; do not combine it with --final-check/--skip-final-check.')
    if not a.gate:
        sys.exit('Stopped: --finalization needs --gate, the gate report of exactly this --edited file (CLEAN through the logged exceptions).')
elif not a.final_check and not a.skip_final_check:
    sys.exit('Stopped: no final-check receipt. Run the final check (Phase 10) and pass --final-check FINAL_CHECK_RECEIPT.md.')
if a.final_check:
    from final_check_receipt import verify
    ok, msg = verify(a.edited, a.final_check)
    if not ok:
        sys.exit(f'Stopped: {msg}.')
    print(msg)

if a.gate:
    gtxt = open(a.gate, encoding='utf-8').read()
    if 'ALL CHECKED GATES PASS' not in gtxt:
        sys.exit(f'Stopped: {a.gate} is not clean. Fix the gates (or log the exceptions and rerun) before packaging.')
    m = re.search(r'^# Gate report: (.+)$', gtxt, re.M)
    if a.finalization and (not m or m.group(1).strip() != os.path.basename(a.edited)):
        sys.exit(f'Stopped: {a.gate} is the report of {m.group(1).strip() if m else "an unnamed file"}, not of {os.path.basename(a.edited)}.')

if a.tracked:  # retro row 17
    side = a.tracked + '.json'
    if not os.path.exists(side):
        sys.exit(f'Stopped: no {side}. Make the tracked copy with word_compare.ps1 (it writes the sidecar) against exactly --edited.')
    sc = json.load(open(side, encoding='utf-8'))
    if sc.get('revised_sha256') != sha(a.edited):
        sys.exit(f'Stopped: {os.path.basename(a.tracked)} compares {sc.get("revised", "another file")}, not --edited ({os.path.basename(a.edited)}). Redo the compare.')

stem = re.sub(r'^REF\d+_', '', os.path.splitext(os.path.basename(a.original))[0])
dest = os.path.join(a.out, a.doc); os.makedirs(dest, exist_ok=True)
moved = []
if a.finalization:
    v0 = a.v0 or os.path.join(os.path.dirname(os.path.abspath(a.edited)), 'v00.docx')
    if not os.path.exists(v0):
        sys.exit(f'Stopped: no {v0} for the receipt diff (give --v0, the delivered file the rounds started from).')
    old = sorted(f for f in glob.glob(os.path.join(dest, '*')) if os.path.isfile(f))
    if not a.epoch:  # keep the delivery name the client already has
        ep = [re.match(r'REF(\d+)_', os.path.basename(f)) for f in old]
        ep = [int(x.group(1)) for x in ep if x]
        a.epoch = ep[0] if ep else None
    bk = os.path.join('backup', f'{today}_before_final_delivery', a.doc)
    for f in old:
        os.makedirs(bk, exist_ok=True)
        t = os.path.join(bk, os.path.basename(f))
        if os.path.exists(t):
            sys.exit(f'Stopped: {t} exists already (a second finalization today?). Move it aside first.')
        shutil.move(f, t); moved.append(t)
elif a.tracked:
    for f in glob.glob(os.path.join(dest, '*_Tracked.docx')) + glob.glob(os.path.join(dest, '*_track_changes.docx')):
        bk = os.path.join('backup', f'{today}_stale_tracked', a.doc); os.makedirs(bk, exist_ok=True)
        shutil.move(f, os.path.join(bk, os.path.basename(f))); moved.append(os.path.join(bk, os.path.basename(f)))
for t in moved:
    print('moved to backup:', t)

epoch = a.epoch or int(time.time())
pairs = [(a.edited, f'REF{epoch}_{stem}_Edited.docx')]
if a.sheet:
    pairs.append((a.sheet, f'REF{epoch}_{stem}_CommentSheet.xlsx'))
if a.tracked:
    pairs.append((a.tracked, f'REF{epoch}_{stem}_Tracked.docx'))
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

if a.finalization:
    from word_round import diff_text
    ch = diff_text(v0, a.edited)
    cut = lambda s: ' '.join(s.split())[:300].replace('|', '/')
    L = [f'# Finalization receipt: {a.doc}', '',
         f'- Reason: {a.finalization}', f'- Delivered file: `{os.path.basename(pairs[0][1])}` sha256 `{sha(a.edited)}`',
         f'- Rounds from: `{v0}` sha256 `{sha(v0)}`', f'- Gate report: `{a.gate}` (ALL CHECKED GATES PASS)',
         f'- Previous delivery files: `backup\\{today}_before_final_delivery\\{a.doc}\\` ({len(moved)} file(s))', '',
         f'{len(ch)} change block(s) from v00 (word_round.py diff). A change outside the author\'s answers means Phase 10 runs again.', '',
         '| # | Kind | Before | After |', '|---|---|---|---|']
    L += [f'| {i} | {tag} | {" ¶ ".join(cut(t) for t in x) or "(none)"} | {" ¶ ".join(cut(t) for t in y) or "(removed)"} |'
          for i, (tag, x, y) in enumerate(ch, 1)]
    rp = os.path.join(dest, 'FINALIZATION_RECEIPT.md')
    open(rp, 'w', encoding='utf-8', newline='\n').write('\n'.join(L) + '\n'); print('->', rp)
    sd = os.path.join(a.out, f'SEND_{today}'); os.makedirs(sd, exist_ok=True)
    zp = os.path.join(sd, a.zip or f'REF{epoch}_{stem}_FINALIZED_{today}.zip')
    with zipfile.ZipFile(zp, 'a', zipfile.ZIP_DEFLATED) as z:
        have = set(z.namelist())
        for src, name in pairs:
            if name.endswith(('_Edited.docx', '_CommentSheet.xlsx', '_Tracked.docx')):
                arc = f'{a.doc}/{name}'
                if arc in have:
                    sys.exit(f'Stopped: {arc} is already in {zp}.')
                z.write(os.path.join(dest, name), arc)
    print('-> zip:', zp, '(add the other documents with the same --zip; Frans attaches it to the Gmail draft, house rule H9)')
