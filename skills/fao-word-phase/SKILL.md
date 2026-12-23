---
name: fao-word-phase
description: "Runs the Word phase of an FAO edit (Phase 9 onwards, after the edited text is imported into the DOCX): every fix Frans asks for becomes one numbered round (v01, v02 ...) made by word_round.py, with the old version kept, a text and structure check against the parent, the delivery gates, and a record in WORD_VERSIONS.md. Use whenever an FAO DOCX exists after the import and Frans reports something to fix in Word (bold, boxes, table or figure titles, cross-references, acronyms, headings, spacing, footnotes, formatting), asks for a new version, or a delivery file must change. Applied automatically by fao-manuscript-editing at Phase 9; Frans does not need to ask for it. Runs in the job's one Opus session, with no subagents."
---

# FAO Word phase: numbered rounds

The markdown master is only for editing. After the Phase 9 import, the DOCX is what leaves the editor, and Frans finds things in Word that need fixing, often many times. The VGGT job did this as about 15 dated folders (`BOLD_`, `BOX6_`, `TITLES_` …), each made by hand. This skill makes it one routine. **Never edit a delivered DOCX in place and never make an ad hoc copy.**

## Rules

0. **One Opus session, no subagents** (decisions 41, 42, 57a). Every round is made in the job session. The Phase 10 final check of the last version runs in a fresh Opus session that Frans starts; it writes findings only, and the fixes come back here as rounds.

1. **One request = one round.** Several requests Frans makes together go into one round, in one ops file. Never edit `vNN.docx`; the next version is always `vNN+1`.
2. **Start once.** After the Phase 9 import is checked, run `word_round.py start WORK\<imported>.docx`. That is `v00`.
3. **Dry run first.** `word_round.py round --note "<what Frans asked>" --step … --ops … --dry` shows the matches, the text changes and the structure guard. Show the result to Frans in the decision table, apply on his yes.
4. **The tool refuses**, and writes nothing, when an op matches a different number of paragraphs than expected, when footnote references, tables, drawings, text boxes, section breaks or comments change, or when a text-preserving step changes any text. Only override with `--allow-structure` or `--allow-mismatch` when Frans has agreed to that change, and log it.
5. **Every round runs the gates** (`run_gates.py`) on the new version and logs one row in `WORD_VERSIONS.md` (parent, what, text changes, structure, gate result, hash). A round that leaves a gate open is reported as open, not as done. The gate inputs come from `job_config.json` `"gates"` (`original`, `master`, `source_md`, `sheet`, `top`, optional `series_verified`). `start` refuses unless `original`, `sheet` and `top` are given (as arguments, which it writes into `job_config.json`, or already there), or `--no-gates "<reason>"` is passed, which is logged in `WORD_VERSIONS.md` (VGGT: 13 of 13 finalization rounds ran with four gates skipped). `master` and `source_md` may be `"n/a: <reason>"` (for example "Word edits after delivery"); the report then shows "SKIPPED (n/a: <reason>)", never a silent skip. In a finalization round, `sheet` is the returned sheet's TSV export. The gates include `sentence_cap` (VGGT D110): a sentence over 34 words that the edit wrote or lengthened fails; a long one carried over from the original is listed as Verify.
5a. **Logged exceptions.** A finding Frans has ruled (a proper name such as "advisor/center", NOCS N001 in a quoted title, a decided S2 or S9 hit) goes into `job_config.json` `"gates"` `"exceptions"` when it is ruled, with its decision number: `{"gate":"nocs_check","rule":"Apply","match":"<regex on the finding>","decision":"D17"}` (gate `docx_audit`, `nocs_check` or `series_defaults`). `run_gates.py` subtracts the matching findings and prints "Apply 0 (+3 logged: D17, N001, N002)"; an exception without a decision number is an ERROR. Decided S2 and S9 hits can also go into the `series_verified` file. A gate report is CLEAN only through these; otherwise `package_delivery.py --gate` refuses (VGGT D118, D120). Headings that may open with an abbreviation (VGGT D10) go into `"heading_abbr_exceptions"`.
6. **The delivered file is the last version whose gates are clean and whose Phase 10 final check passed.** Call `package_delivery.py` on that version only. Any later round makes a new version, and Phase 10 runs again on it (the receipt is bound to the file's hash).
6a. **Before Phase 10 (house rule H7, D54):** every Editor row on the live sheet is actioned in a round (or ruled) and archived with its resolution, so the Editor tab is 0. ToC, headings and credits are Editor rows too, not left to Frans after packaging. `final_check_receipt.py write` refuses while the exported Editor tab has a row.
6b. **The ToC round runs last** (`--step toc`, through Word itself), after every other round and before Phase 10, so the checker has real page numbers. Frans does not press F9. This applies to finalization rounds too: each delivery ends with a toc round (VGGT: the 3 Dec delivery went out with a stale ToC). A round with text changes after the last toc round marks the version "ToC stale" in `WORD_VERSIONS.md`, and the gate `toc_fresh` fails. In a toc round only the ToC entries (TOC1–TOC9 or the ToC content control) may change text; the round reports "ToC entries updated: N" and refuses any other text change, so `--allow-structure` is not needed.
7. **Ruling sheet.** After a round, `word_round.py ruling vNN-1 vNN` writes one numbered table (`WORK\WORD\vNN_RULING.md`): every change block and every open gate item, each with a proposed decision. Show it to Frans; he answers by number; the next round is made once.
7a. **Headings reworded.** A round that changes a heading's text prints the old and new heading and logs "headings reworded N". In the same round, update the author row "Headings reworded (for information)" (series default S7) with every one of them.
8. **Feed the retro.** When a round makes a kind of fix that an earlier round already made (the third time at the latest), add a line to `SKILL_CANDIDATES.md` in the job folder: the fix type, the version numbers, and whether it should become a catalogue row or a new step. `word_round.py` counts three kinds itself across all round folders of the job (an Appendix 2 term set italic, `move_after` in a reference list, a new entry formatted by `set_run b` after `insert_after`): at the third round it prints "Rule B: <kind> in v02, v03, v05" and appends a draft line; check and complete it. Also add a line whenever a trap not listed below cost an extra round. The Phase 11 retro in `fao-manuscript-editing` reads this file; do not leave it for the end.

## Commands (from the job folder)

```
python -I -X utf8 C:\Temp\Research-LE\_tools\word_round.py start WORK\<imported>.docx --original WORK\REF<epoch>_x.docx --sheet WORK\<sheet>.tsv --top "Heading 1" --master WORK\x_final.md --source-md WORK\x_for_ai.md
python -I -X utf8 C:\Temp\Research-LE\_tools\word_round.py round --note "…" --step bold --step footnotes --ops ops.json [--dry]
python -I -X utf8 C:\Temp\Research-LE\_tools\word_round.py status
python -I -X utf8 C:\Temp\Research-LE\_tools\word_round.py diff v01 v02
python -I -X utf8 C:\Temp\Research-LE\_tools\word_round.py ruling v01 v02
python -I -X utf8 C:\Temp\Research-LE\_tools\word_round.py round --note "final-check CSV" --csv <doc>_editor_changes.csv [--dry]
python -I -X utf8 C:\Temp\Research-LE\_tools\word_round.py round --note "ToC updated" --step toc
```

Steps: `bold` (bold out of running text, FAOSTYLE 9.2), `format` (stray colour and highlight anywhere in the body, tables included; character spacing), `footnotes` (note size and font; every note paragraph in Footnote Text) are text-preserving; `toc` (updates every ToC field through Word COM) may change only the ToC entries (rule 6b).

Ops (`para_ops.py`, run-aware, body and both copies of text boxes), each with `"expect": n`:
`replace` (`find`, `old`, `new`), `insert_after` (`text` or `text_md`, `template`), `move_after` (`dest`, `pPr_from`), `set_after` (`after`), `delete` (whole paragraphs), `set_run` (`old`, `prop`: set b, i … on exactly that text; `nth`: the k-th occurrence), `set_style` (`pPr_from`, optional `pPr_style`, `clear`: copy another paragraph's properties), `clear_run_prop` (`props`), `join_next` (remove page breaks in the paragraph and join the next one to it), `note_prefix` (`id`, `text`: prefix a footnote), `note_replace` (`find` on note text, `old`, `new`), `note_set_run` (`old`, `prop`, `nth`), `note_delete` (`find` on note text: remove a footnote and its mark; needs `--allow-structure`, so Frans's yes first), `insert_after_table` (`text` or `text_md`, `template`: a source line under a table), `insert_ref` (`list`: regex on the list heading, `text_md`: a new reference entry put at its sorted place; "n.d." sorts after the author's dated works), `drop_orphan_media` (after deleting a figure). Filters on any op: `in_table` (true/false), `style` (paragraph style id), `txbx` (regex on a text box's text), `drawing` (true/false: the paragraph holds an image). Example: `{"op":"replace","find":"<regex on paragraph text>","old":"…","new":"…","expect":1}`.
- `text_md` uses the editor_tool markdown: `**…**` is a bold run, `*…*` an italic run, so one op writes a reference entry fully formatted.
- `replace` and `note_replace` write only the part of `old`/`new` that differs; the shared start and end stay in their runs (italic *et al.* was lost three times when the whole span was rewritten).
- After the ops, every paragraph a `replace`, `note_replace` or `insert_*` wrote is checked for the Appendix 2 "italicized" terms (*et al.*, *inter alia* …). A roman one is REFUSED: "et al. would be roman: add set_run i" (a `set_run` later in the same ops file counts; `"roman_ok": true` on the op accepts it, for example inside a quotation).
- `find`, `template`, `dest` and `pPr_from` match across a non-breaking space: `Figure A1.1` finds `Figure<NBSP>A1.1`.
- A round that deletes a drawing and leaves its image in the package is refused until the ops include `drop_orphan_media`.
- `--dry` prints any reference entry the ops leave out of order (docx_audit REF-12_5_1-001) and every sentence over 34 words the edit introduced (`sentence_cap`). Split those sentences before the round is written (FAO27112026 D72: they cost two extra rounds).

## Catalogue of the fixes the VGGT job needed

Each is a recurring request. Build it as a step or an ops pattern; do not invent a new folder.

| Request | How |
|---|---|
| Bold in running text | `--step bold` |
| Stray colour, highlight, spacing | `--step format` |
| Note text size or font | `--step footnotes` |
| Renumber boxes, tables, figures (and the sheet rows that name them) | `replace` ops in descending order to avoid collisions (Box 8→11 first); `sheet_renumber.py` for the comment-sheet rows |
| Table and figure titles as Caption | `replace` / `insert_after` with a Caption template paragraph |
| Placeholder text (`[EXPANSION NEEDED]`, REDD+) | `replace` with `expect` equal to the number of placeholders |
| Cross-references that no longer match | `replace`, then `check_labels.py` and `heading_map.py` through the gates |
| Acronym paragraphs, first mentions | `replace`; `acr_audit_postedit.py` runs in the gates |
| Heading level or numbering | editor_tool style rows (`apply_phase9.py` STYLE), then a round to re-check the ToC |
| Spacing after paragraphs | `set_after` |
| Wording found at the Word stage | `replace`, and add the same wording to the editor sheet so the record agrees |
| Unused abbreviation-list entries, list out of order | the `acr_gate` gate writes `GATE_RAW\acr_gate_ops.json` (`delete` and `move_after` ops); dry-run them as a round |
| A sentence split by a manual page break | `join_next` on the first part (`docx_audit` BRK-page-sentence finds them) |
| Headings to a set style (level, numbering, spacing) | `set_style` with `pPr_from` a correct heading of that level, `clear` for direct bold or size |
| The final check's `*_editor_changes.csv` | `round --csv <file>` (`csv_to_ops.py`): one replace op per row, `expect` = the count in the file; rows it cannot apply safely are listed for Word |
| ToC out of date | `--step toc`, the last round before Phase 10 and before every delivery, finalization included |
| Author answer in the text | `replace` on the changed words only, then the sheet's Status and Editor note (`finalize_sheet.py`) |
| Author answer in a footnote | `note_replace` (changed words only) + `note_set_run` where a term must be italic |
| Source line under a table or box | `insert_after_table` with a source-line template |
| New reference entry | `insert_ref` with `text_md` `'**Author, A.** Year. *Title*. …'`; *et al.* italic; it goes to its sorted place ("de Oliveira" under O, S25) |
| Reference entry in the wrong list or place | `move_after` (`dest` = the entry it must follow), or `delete` and `insert_ref` with the right `list`; then read the `--dry` order check |
| Delete a figure | `delete` the caption, the image (filter `drawing`) and the callout paragraph; `--allow-structure`; `drop_orphan_media` |

## Traps from the VGGT recheck

- **A fix can break another thing.** The recheck of the VGGT fixes found fix-caused faults (a footnote reference lost, a count in the text left stale). The structure guard exists for this; read its line in every round.
- **Counts in running text.** After a box or table renumber, search for words such as "seven references" or "Boxes 6 and 7" (`sheet_renumber.py` flags them).
- **Run order.** Steps run in the order given, before the ops. Put `bold` before ops that quote bold text.
- **Never skip the dry run** on the first round of a new kind of fix.
- **Labels after Box/Table/Figure use a non-breaking space** (VGGT D83–92). `find` matches across it; `old` in a `replace` does not, so copy the label with its NBSP or replace only the words after it.
- **Table cells: read the effective formatting first** (FAO27112026 E30). Before adding direct bold, italic or size to a table cell, check what the table style already gives it, including the conditional formats (`firstRow`, `firstCol`, banding) in `w:tblLook` and the style's `w:tblStylePr`. In v05 direct bold was added to header cells that TableGrid already set bold, and Word dropped it in v08. Set the property only where the effective value differs.
- **After a reworded sentence, read the next one:** its They, It or This must still point to the right noun (FAO27112026 F2: "They" pointed to the indicators after v09).

## Hand-over

At the end of a session, `WORD_VERSIONS.md` is the record. The handover names the current version, its gate state and which fixes Frans still wants.
