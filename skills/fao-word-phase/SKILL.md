---
name: fao-word-phase
description: "Runs the Word phase of an FAO edit (Phase 9 onwards, after the edited text is imported into the DOCX): every fix Frans asks for becomes one numbered round (v01, v02 ...) made by word_round.py, with the old version kept, a text and structure check against the parent, the delivery gates, and a record in WORD_VERSIONS.md. Use whenever an FAO DOCX exists after the import and Frans reports something to fix in Word (bold, boxes, table or figure titles, cross-references, acronyms, headings, spacing, footnotes, formatting), asks for a new version, or a delivery file must change. Applied automatically by fao-manuscript-editing at Phase 9; Frans does not need to ask for it."
---

# FAO Word phase: numbered rounds

The markdown master is only for editing. After the Phase 9 import, the DOCX is what leaves the editor, and Frans finds things in Word that need fixing, often many times. The VGGT job did this as about 15 dated folders (`BOLD_`, `BOX6_`, `TITLES_` …), each made by hand. This skill makes it one routine. **Never edit a delivered DOCX in place and never make an ad hoc copy.**

## Rules

1. **One request = one round.** Several requests Frans makes together go into one round, in one ops file. Never edit `vNN.docx`; the next version is always `vNN+1`.
2. **Start once.** After the Phase 9 import is checked, run `word_round.py start WORK\<imported>.docx`. That is `v00`.
3. **Dry run first.** `word_round.py round --note "<what Frans asked>" --step … --ops … --dry` shows the matches, the text changes and the structure guard. Show the result to Frans in the decision table, apply on his yes.
4. **The tool refuses**, and writes nothing, when an op matches a different number of paragraphs than expected, when footnote references, tables, drawings, text boxes, section breaks or comments change, or when a text-preserving step changes any text. Only override with `--allow-structure` or `--allow-mismatch` when Frans has agreed to that change, and log it.
5. **Every round runs the gates** (`run_gates.py`) on the new version and logs one row in `WORD_VERSIONS.md` (parent, what, text changes, structure, gate result, hash). A round that leaves a gate open is reported as open, not as done.
6. **The delivered file is the last version whose gates are clean and whose Phase 10 final check passed.** Call `package_delivery.py` on that version only. Any later round makes a new version, and Phase 10 runs again on it (the receipt is bound to the file's hash).
7. **Ruling sheet.** After a round, put what changed (`word_round.py diff vNN-1 vNN`) and what is still open in one numbered table. Frans answers by number; the next round is made once.
8. **Feed the retro.** When a round makes a kind of fix that an earlier round already made (the third time at the latest), add a line to `SKILL_CANDIDATES.md` in the job folder: the fix type, the version numbers, and whether it should become a catalogue row or a new step. Also add a line whenever a trap not listed below cost an extra round. The Phase 11 retro in `fao-manuscript-editing` reads this file; do not leave it for the end.

## Commands (from the job folder)

```
python -I -X utf8 C:\Temp\Research-LE\_tools\word_round.py start WORK\<imported>.docx
python -I -X utf8 C:\Temp\Research-LE\_tools\word_round.py round --note "…" --step bold --step footnotes --ops ops.json [--dry]
python -I -X utf8 C:\Temp\Research-LE\_tools\word_round.py status
python -I -X utf8 C:\Temp\Research-LE\_tools\word_round.py diff v01 v02
```

Steps (text-preserving): `bold` (bold out of running text, FAOSTYLE 9.2), `format` (stray colour, highlight, character spacing), `footnotes` (note size and font). Ops (`para_ops.py`, run-aware, body and both copies of text boxes): `replace`, `insert_after`, `move_after`, `set_after`, written as `{"op":"replace","find":"<regex on paragraph text>","old":"…","new":"…","expect":1}`.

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

## Traps from the VGGT recheck

- **A fix can break another thing.** The recheck of the VGGT fixes found fix-caused faults (a footnote reference lost, a count in the text left stale). The structure guard exists for this; read its line in every round.
- **Counts in running text.** After a box or table renumber, search for words such as "seven references" or "Boxes 6 and 7" (`sheet_renumber.py` flags them).
- **Run order.** Steps run in the order given, before the ops. Put `bold` before ops that quote bold text.
- **Never skip the dry run** on the first round of a new kind of fix.

## Hand-over

At the end of a session, `WORD_VERSIONS.md` is the record. The handover names the current version, its gate state and which fixes Frans still wants.
