---
name: fao-pre-export-cleanup
description: Clean an FAO (or FAO-style research) author's DOCX before the first editor_tool export, so the [n] labels, the quote's LANG-EVAL and preflight, and the edit all start from one clean version 0. Use when a new FAO report arrives in original_from_author\, when Frans asks for the pre-export clean-up, version 0, or says the file must be cleaned before export or before the quote. Runs before fao-manuscript-editing Phase 0a.
---

# FAO pre-export clean-up (version 0)

Built 27 Nov 2026 on job `C:\Temp\Research-LE\FAO27112026` (planned at the end of the VGGT job, PLAN.md "At job close").

## Why it runs before the export

The export fixes the `[n]` labels, and every later file (preflight, LANG-EVAL, passes, comment sheets) refers to them. Removing an empty paragraph after the export shifts every label below it. So the mechanical clean-up runs once, on a copy, and produces **version 0**. The quote's preflight and LANG-EVAL and the whole edit then use the export of version 0. This also stops empty paragraphs and blank headings from inflating the quote counts.

Clean-up is mechanical only. Wording, heading case, acronym definitions, NOCS names and splits are edits: they belong to `fao-manuscript-editing` (Phases 0a–4), where they are logged with rule IDs.

## What it reuses

| From | What | How |
|---|---|---|
| `new-thesis-setup` / thesis `docs\preflight.md` | `D:\Git\conling-thesis-tools\thesis\preflight_docx.py`: dry run → approvals CSV (Frans approves) → `--apply` → re-read and verify every paragraph → `REF<epoch>_<name>.docx` | run with this skill's `assets\fao_profile.json` |
| `dissertation-standardisation` | three tiers (styles, paragraph overrides, run formatting); direct formatting on headings leaks into ToC entries; empty paragraphs with an outline level make blank ToC lines; a cached ToC survives every edit until refreshed; LibreOffice renders do not show ToC bold leaks | the FAO checks E2, E5 and the verification steps |
| VGGT job `_tools` | `units.py`, `csv_to_docx_all.py`, `para_ops.py`, `bold_cleanup.py`, `run_format_normalise.py`, `spacing_normalise.py` (copies in `C:\Temp\Research-LE\_tools`) | text boxes now; bold and layout at Phase 9 |

**Not reused** (thesis or UKZN conventions, wrong for FAO): CAPS chapter titles, Title Case level 1, section numbers flattened to literal text, list removal, porting styles from a donor exemplar, the thesis protected blocks (title page, Declaration), vague-signpost flags.

## FAO settings and overrides of the thesis preflight

| Thesis preflight item | FAO handling (source) |
|---|---|
| A1 trailing spaces, A2 double spaces / space before punctuation | apply |
| A3 "et al." italic | apply (FAOSTYLE Appendix 2: "et al. italicized") |
| A4 Prof./Dr | apply ("Dr" is a contraction, "Prof." a shortened form, FAOSTYLE §7; §7 also says use titles only when relevant, which is an edit question) |
| A5 thousands separator | no-break space (FAOSTYLE: "10 000"); 1000–9999 may stay unspaced, so held cases stay held |
| A6 curly quotes | apply; held cases are checked in Word |
| A7 empty paragraphs → spacing after; A8 page-break paragraphs → page break before | apply; this includes empty heading-styled paragraphs (blank ToC lines) |
| A9 proofing language en-GB | apply (FAOSTYLE Word settings: English (United Kingdom)); foreign names will show as spelling flags, ignore them |
| B1 bold or numbered short paragraph → Heading n | proposals: Frans approves each one (Phase 0a rules for what counts as a heading) |
| C1–C3 acronym proposals | **never approve**: FAO acronym scope (parts, boxes, annexes, FAO never expanded) is applied in Phase 2 / 001NM1. The thesis tool also misreads "ABBR – Full name" lists (the dash ends up in the expansion) |
| C4 vague signposts | ignore (not an FAO rule) |
| D "Text boxes: FIX in Word" | **override**: FAO keeps text boxes; list them (E4) and edit each as its own small text, written back to both copies |
| D STOP (tracked changes, comments, no reference list) | as thesis: clear first |

## Steps

Work in the job folder; the author's file in `original_from_author\` is never changed.

1. **Copy** the author's DOCX to `WORK\<short name>.docx`, and copy `assets\fao_profile.json` to `WORK\`. Adjust the profile only for this job's facts (abbreviations heading, part/chapter pattern) and log any change in `DECISIONS.md`.
2. **Dry runs** (change nothing), from `WORK\`:
   ```
   python -X utf8 D:\Git\conling-thesis-tools\thesis\preflight_docx.py <short>.docx --profile fao_profile.json --report preflight_report.md --approvals preflight_approvals.csv
   python -I -X utf8 <skill>\scripts\fao_extra_checks.py <short>.docx --out fao_extra_report.md --approvals fao_extra_approvals.csv
   ```
   `fao_extra_checks.py` also reports **E8** (a paragraph with text but no letter or digit: a stray ".", "–" or "*") and **E11** (zero-width characters U+200B, U+200C, U+200D, U+FEFF). Remove both in version 0 unless one is deliberate; FAO27112026's three U+200B reached the final check (E07).
3. **Put the results to Frans** in one decision table (CLAUDE.md reply rules), with the heading and pronoun findings of step 2 as one row each by rule (see "Heading and pronoun report" below): STOP rows; B1 heading proposals (one row each, with the text); E1 caption restyles; the A counts in one row ("apply all A fixes"). C rows are left blank in the CSV and the table says why. E3 numbering gaps, E6 bold and E7 list problems go into `DECISIONS.md` for the edit or the author sheet, not into the clean-up.
4. **Approvals**: Frans puts `y` in the `approve` column, or answers in chat and Claude fills the column with his answer quoted in `DECISIONS.md`. Never approve a row he did not answer.
5. **Apply**:
   ```
   python -X utf8 ...\preflight_docx.py <short>.docx --profile fao_profile.json --apply --approved preflight_approvals.csv
   python -I -X utf8 <skill>\scripts\fao_extra_checks.py REF<epoch>_<short>.docx --apply --approved fao_extra_approvals.csv --output REF<epoch>_<short>.docx
   ```
   The thesis tool must end with "Verified"; the FAO apply must report the text unchanged. Either failing stops the run.
   Then the text-unchanged formatting fixes (series defaults S12 footnotes, S14 bold, stray run formatting; VGGT decisions 59–62, 75), on the same file: dry run first, then apply on approval. It measures the footnote size from the original and verifies every paragraph of body, tables, text boxes and notes reads the same, or writes nothing:
   ```
   python -I -X utf8 <skill>\scripts\fao_v0_formatting.py REF<epoch>_<short>.docx --original <author file> --apply REF<epoch+1>_<short>.docx
   ```
   (Tested on this job's version 0: 56 bold paragraphs, 99 note runs and 6 stray-colour runs fixed, text unchanged; docx_audit Apply fell from 84 to 26.) `spacing_normalise.py` is VGGT-only and is not part of this step.
6. **Verify version 0**:
   - run the gates for the baseline: `python -X utf8 ..\_tools\run_gates.py <v0>.docx --original <author file> --top "Heading 1" --out PREFLIGHT\_pre-export\GATE_REPORT_v0.md`. Before the edit the remaining FAIL rows are the author's own text (weak openers, NOCS names, note indicators before punctuation); they go to the edit, not to the clean-up;
   - run `..\_tools\series_defaults_check.py <v0>.docx` and put its one-line "series defaults: confirm" row (counts) in the decision table, with `..\FAO_series_defaults.md` (S1–S24) as the default;
   - rerun both dry runs on `REF<epoch>_<short>.docx`: the A counts are 0 (held cases excepted) and the approved B1/E1 rows are gone;
   - refresh the ToC (`update_lists.py --check` from the thesis tools, or F9 on the ToC only, never Ctrl+A F9) and check no blank or bold ToC lines;
   - Frans opens it in Word and does any Word-only item.
7. **Export** with editor_tool v3.4: `python -X utf8 D:\Git\conling-thesis-tools\thesis\editor_tool.py --export REF<epoch>_<short>.docx`. That `_for_ai.md` is the one source for the quote (preflight, LANG-EVAL) and for `fao-manuscript-editing` Phase 0a onwards.
8. **Log** in `DECISIONS.md` and `PLAN.md` §7: version 0 file name, A counts, approved rows, what went to the edit or author, the reports kept in `PREFLIGHT\_pre-export\`.

## Heading and pronoun report (G5 and G6 of the JWGD final check, decision 28)

The final-check prompt (`FAO_single_run_manuscript_procedure_JWGD.md`, Phase 10, commit af314d9) runs at the end. Its two detection scans also run here, once, before the export, so heading problems are known when the headings are resolved. `fao_extra_checks.py` (E9, E10; `hp_checks.py`) does them on the DOCX, read-only, and writes `<report>_heading_pronoun.csv` (ID, Check, Para, Text, Finding, Route, Decision) for Frans:

- **E9 pronouns (G5):** I, we, us, our, my outside quotations, the reference list, Roman numerals and initials. Route: editor row, naming the actor the text already names (001NM1); author row if the actor is unclear.
- **E10 headings (G6):** question forms, final full stops, long or sentence-like headings, abbreviations other than FAO and COVID-19, subtitle separators (spaced en dash), orphan headings (no paragraph, table or picture before the next heading), unnumbered headings among numbered siblings, numbering gaps and jumps, and level jumps (H1 to H3, H3 to H5).
- **Never changed in version 0.** Wording and structure decisions go to the editor sheet (`STRUCTURE` rows) and the author sheet (missing sections). Version 0 only carries the structural fixes already approved (promotion, caption). Phase 10 runs G5 and G6 again on the delivered file.
- **Not duplicated in Phase 0a:** the bold-line promotions are done here; Phase 0a only checks them. Series default S7 and `references/heading-form.md` of `fao-manuscript-editing` say how each heading finding is resolved.

## Known traps (from FAO27112026, 27 Nov 2026)

- **Thousands fix (A5) across runs:** fixed in conling-thesis-tools PR 12 (merge `eabd789`, 30 Nov 2026): a number split across runs ("2" | "," | "000 individuals…") now keeps its text and each run's formatting. Use a `preflight_docx.py` from `eabd789` or later (pull the clone); A5 can stay on. Always read the verify line: exit 1 / "VERIFY FAILED" means never use that output. With an older copy, run `--apply` with `house.thousands_separator_char` set to `""` (A5 off) and fix the numbers with `para_ops.py` (run-aware, `expect` counts).
- **B1 promotions from List Paragraph keep the bullet and the direct bold.** After apply, `fao_extra_checks.py` E2 lists them; remove the list numbering and the direct bold (text unchanged) before the export, or the ToC shows bold and the heading shows a bullet.
- **Approval rows by paragraph number break after A7** (empty paragraphs removed shift indexes). `fao_extra_checks.py --apply` matches E1 rows by heading text.

## Live comment sheet

**Always build it in the same step as version 0, before the export and the quote, whether or not the quote is accepted.** An unused private page costs nothing and is deleted if the job does not happen.

**Row labels for chat.** Every row shows its row ID under Position (`au001`, `au002` for the Author sheet, `ed001`, `ed002` for the Editor sheet, as in the Tau sheet), so Frans and Claude can name a row ("ed014"). New rows get the next number, and IDs are never reused: the Archive is counted too. Seed the first rows with these IDs and use the same code for `newId` and the `.rid` line as in the Tau sheet.

At setup, after version 0, create the job's **live comment sheet**: a private claude.ai artifact with Author, Editor and Archive tabs, following the CONLING comment-sheet standard (`C:\Temp\Research-LE\_tools\CONLING_CommentSheet_STANDARD.md`, or the live copy fetched in Phase 8). Copy the structure of the last FAO job's sheet (VGGT: https://claude.ai/artifact/MeERkAJsKGKTAVQXCFn831; read it first, copy structure only, never its rows). Seed it with the clean-up's author and editor items (numbering gaps, abbreviations list, held cases). Put its link in the job's `HANDOVER.md` and `PLAN.md` §1. From then on every author or editor row goes to the live sheet first; the TSV/XLSX files are exported from it at delivery.

## Shared pieces this skill relies on (all in `C:\Temp\Research-LE\`, and in the GitHub repo `fdefoglio/FAO_part2_LTJ`, branch `fao-pre-export-cleanup`)

- `FAO_series_defaults.md`: 22 rulings from the VGGT job (S1–S24), read at Phase 0b of `fao-manuscript-editing`.
- `_tools\series_defaults_check.py`: counts the detectable defaults in a DOCX.
- `_tools\run_gates.py`: runs docx_audit, thv_scan, nocs_check, notes_scan, footnote gates, label check, sheet-quote check, acronym audit and heading map; writes `GATE_REPORT.md`.
- `_tools\package_delivery.py`: `DELIVERY\<doc>\REF<epoch>_<name>_Edited.docx` and `_CommentSheet.xlsx`; refuses if the gate report is not clean.
- `_tools\apply_phase9.py`: Phase 9 for one document, ported to editor_tool v3.4 (28 Nov 2026): imports the edited v3.4 markdown, then applies the DOCX action sheet (INSERT, REORDER, DELETE, STYLE, NUMOFF, FOOTNOTE_SET, FOOTNOTE, TEXTBOX) by script. Tested on this job's version 0: every action landed; `[N]` labels now include content-control paragraphs. Footnote mapping was tested where the Word number equals the id: test it again on a file where they differ.
- `_tools\sheet_renumber.py`: renumbers boxes, tables and figures in the comment-sheet rows after a renumbering (no chained replacements; "Box 6.1" untouched; "Boxes 6 and 7" listed for a manual check). Run it, then `sheet_quote_check.py`.

## Files kept

`PREFLIGHT\_pre-export\`: `preflight_report.md`, `preflight_approvals.csv`, `fao_extra_report.md`, `fao_extra_approvals.csv`, the after-apply reruns. `WORK\REF<epoch>_<short>.docx` is version 0; it becomes the base for Phase 0a.

## When something is missed

If Frans finds a mechanical defect the clean-up should have caught, add the check to `fao_extra_checks.py` in the same session (E-number, report line, test on the job's file) and add a line to this file. Thesis-tool changes go to `D:\Git\conling-thesis-tools` with Frans's commit line, never here.
