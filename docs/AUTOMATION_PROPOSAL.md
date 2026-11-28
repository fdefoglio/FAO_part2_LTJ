# Automating the FAO guide edit: proposal from the VGGT log (28 Nov 2026)

Source: VGGT `DECISIONS.md` (129 items, 3–11 Nov 2026), `PLAN.md`, `_tools\`. The VGGT job is the only FAO job in `P:\Conling Admin management\Editing\Completed`; Part 1, Part 2 and JWGD ran in the Cowork project and are not readable here. Skills used for these jobs: `fao-pre-export-cleanup` (version 0) and `fao-manuscript-editing` (Phases 0a–10).

## What cost the time in VGGT

| Pattern | Evidence in the log | Fix |
|---|---|---|
| Same style rulings asked again | 4 Nov table, items 1–28: about half are generic (apostrophe, serial comma, hyphenation, box numbering, annex numbering, annex reference lists, heading levels, et al., sentences opening with an abbreviation, Short Name in tables) | A. Series defaults |
| Mechanical Word-layer defects found one by one after the edit | Items 50–51 spacing, 59–62 bold, 75 footnote format, 83–94 final check (71 findings, then 47 of 50 fixes passed), 105 box titles, 93 invisible headings | B. Move to version 0 and one gate runner |
| A new script per job for the Word stage | `apply_phase9.py` (loads editor_tool v3.2), `heading_map.py`, `notes_scan.py` kept in `WORK\`, never in `_tools\` | C. Port and keep in `_tools\` |
| Packaging and comment-sheet mechanics by hand | Item 48 delivery names, item 115 stale issue titles after renumbering, quote checks | D. Packaging script, renumber helper |
| Tool version drift | editor_tool v3.2 / v3.3 / v3.4, deleted "at job close" | Already settled: v3.4 only |

## A. Series defaults (largest saving)

One file, `C:\Temp\Research-LE\FAO_series_defaults.md`, read by `fao-manuscript-editing` Phase 0b. Each default has a detector, so the skill counts deviations in the new manuscript and raises **one** row "series defaults: confirm" plus only what is new or different. Candidates (VGGT item in brackets):

- Curly apostrophe; add missing possessive where the text needs it (1)
- No serial comma in short lists, FAOSTYLE §5.4 (6)
- Hyphenation: open noun, hyphenated modifier; attributive compounds follow the document's majority (7, 92)
- Boxes: consecutive "Box n. Title", sentence case, not "Box X.Y"; case examples their own series; titles uniform, bold 11 pt (8, 32, 99, 105)
- Annex tables, boxes, figures: A prefix, title above, e.g. "Table A2.1" (20)
- One reference list per annex, "References", unnumbered; "Bibliography" with "References" and "Further reading" where uncited entries exist; a work named in the text counts as cited (9, 21, 25)
- Heading levels: four at most (§2.2.3); unnumbered body headings = Heading 5; question and "How…" headings reworded to noun phrases with an author row (11, 31, 118)
- "et al." italic (Appendix 2) (18, 95)
- Sentences opening with an abbreviation: write the name out where the fix is light, log otherwise (26)
- Abbreviation scope: first mention per chapter or box carries "(ABBR)" if used later; one definition per scope (107)
- Short Name in tables and lists, NOCS exception logged (17)
- Footnotes: indicator after terminal punctuation; text size and font as in the original (75, 103)
- No empty paragraphs for spacing except page breaks (50)
- Callout for every table and figure; one consolidated source-line author row (64, 66)
- Bare footnote URLs: web search, full reference only on an exact match, else an author row (33)
- The editor's own credit is never an author question (101)
- Judgement calls: decide by FAOSTYLE, the skill and the defaults, log as editor rows, no stops (34)
- Comment sheet: positions are section + quote, no page numbers (30)

Topic words go in each job's `job_config.json`, not in the defaults: VGGT's FPIC long form, "states", "Indigenous", "Afro-descendant Peoples", boxes and annex counts.

## B. Move text-unchanged fixes into version 0, then gate

Add to `fao-pre-export-cleanup` (all keep the text; each gets a dry run, an approvals row and a verify, like the existing A and E checks):
- footnote text set to the original's dominant format (`footnote_format.py`) and indicator-after-punctuation check (`notes_scan.py`)
- bold removed from running text, kept in boxes, tables, captions, title blocks, reference author names and quotations (`bold_cleanup.py`; now only reported as E6)
- stray run formatting and uniform body spacing, measured from the original rather than VGGT's 12/4/12 pt values (`run_format_normalise.py`, `spacing_normalise.py`)
- heading direct formatting, and visibility (colour against bar; the Annex 4 "Step" headings)
- box and case-example title uniformity; callout list for tables and figures (DLV-titleformat, callout checks)
- E8 (body paragraphs holding only punctuation), already open in this job's decisions

Add to `fao-manuscript-editing`: `run_gates.py`, one command that runs `docx_audit`, `thv_scan`, `nocs_check` (body, footnotes, headers, text boxes), `acr_firstmention`, `footnote_check`, `notes_scan`, `heading_map`, `check_labels`, `sheet_quote_check` and writes `DELIVERY\GATE_REPORT.md` (Apply 0, weak openers 0, NOCS 0, quotes 0 not found). This replaces the mechanical half of the independent final-check agent.

## Status 28 Nov 2026: A, B, C and D are built, tested and merged (series defaults, run_gates, version 0 formatting, package_delivery, apply_phase9 ported to v3.4, sheet_renumber). Still to test: FOOTNOTE_SET on a file where Word's footnote number differs from the id.

## C. Missing from `Research-LE\_tools`

Not copied at setup because they sat in VGGT `WORK\`: `heading_map.py`, `notes_scan.py`, `apply_phase9.py` (loads editor_tool v3.2: needs porting to v3.4, then it applies DOCX action rows by script, VGGT item 29). `create_faoquote.py` (this job, decision 19) is also not in `_tools\`.

## D. Packaging and comment sheet

- `package_delivery.py`: `DELIVERY\<doc>\REF<epoch>_<original name>_Edited.docx` and `_CommentSheet.xlsx`, one epoch per document, NOCS receipt, audit report (item 48).
- Renumber helper for the live sheet that rewrites issue titles with the box and table numbers (item 115), then runs `sheet_quote_check.py`.
- Post-mortem rules written into the skill text: split for length (item 110), placeholder lookup before an author row (97, 105), Appendix 2 before changing italics (95), renumbering updates live titles (115).

## Stays manual

New style questions, author rows, the Word F9 and Word Compare, sending to the client.

## Suggested order

1. A series defaults file, wired into Phase 0b (small).
2. C copy the three scripts; B `run_gates.py` (medium).
3. B version 0 additions (medium).
4. C port `apply_phase9.py` to v3.4 (medium; needs tests on a real file).
5. D packaging and renumber helper (small).

## Decision 29 (28 Nov 2026): the final check cannot be forgotten

The JWGD procedure (commit af314d9 and later) is Phase 10 and is now required before delivery. Claude runs it as an independent subagent per document, `fill_final_check.py` fills its placeholders, `final_check_receipt.py` writes a receipt bound to the sha256 of the delivered DOCX, and `package_delivery.py` refuses to package without it. The procedure stays one master file in the repository root; `sync_from_github.py` keeps a local copy in `references/final-check-jwgd.md`.
