# tools

Scripts for the FAO guide edit (from the VGGT job, Nov 2026, made job-neutral on 27–28 Nov 2026). Run from a job folder, for example `python -X utf8 ..\_tools\run_gates.py ...`.

- `run_gates.py`: one command for every delivery gate; writes `GATE_REPORT.md`.
- `series_defaults_check.py`: counts the series defaults in `docs/FAO_series_defaults.md`.
- `package_delivery.py`: `DELIVERY\<doc>\REF<epoch>_<name>_Edited.docx` and `_CommentSheet.xlsx`. Refuses without a clean `GATE_REPORT.md` and a final-check receipt for the exact file (`--skip-final-check REASON` for a document with no labelled export). `--finalization REASON` (Phase 12, author answers): a diff receipt instead of Phase 10, previous files to `backup\`, the SEND zip. `--tracked FILE`: the Word-compare copy for the client, only with its `word_compare.ps1` sidecar for the exact file.
- `finalize_sheet.py`: the returned author sheet with Status and Editor note from a notes TSV, plus Overview counts (Phase 12; `--no-answer` for a blank sheet).
- `sentence_cap.py`: sentences over 34 words introduced by the edit (FAIL) or carried over from the original (Verify). Run by `run_gates.py`, and by `word_round.py round --dry` before a version is written.
- `word_compare.ps1`: Word Compare of version 0 against the delivered version (`-Unwrap` for text boxes); writes a sha256 sidecar `<Out>.json`.
- `final_check_receipt.py`: writes and verifies `FINAL_CHECK_RECEIPT.md` (sha256 of the delivered DOCX, open Editor items; PASS only with 0 open).
- `fill_final_check.py`: fills the placeholders of the JWGD final-check procedure from the job, for the fresh Opus session Frans starts for Phase 10.
- `apply_edits.py`: the label-keyed edit applier for Phases 3–4 (`edits_*.py` lists, optional `globals_Z.py`); writes the master and `edit_log.csv`.
- `acr_gate.py`: the abbreviation gate (unused list entries and list order fail, with fix ops; scope and expansion checks are Verify). Run by `run_gates.py`.
- `csv_to_ops.py`: the final check's `*_editor_changes.csv` as `replace` ops (used by `word_round.py round --csv`).
- `toc_update.py`: updates every ToC field through Word COM (the `toc` step of `word_round.py`; needs Word and pywin32).
- `docx_audit.py`, `thv_scan.py`, `nocs_check.py`, `notes_scan.py`, `footnote_check.py`, `footnote_format.py`, `check_labels.py`, `sheet_quote_check.py`, `acr_*.py`, `heading_map.py`: the gates.
- `docx_audit.py` also reports, as Verify, letters after the year that do not follow the order of first citation (REF-12_5_1-letters) and full references in notes that differ from, or are missing in, the reference list (REF-note-list).
- `apply_phase9.py`: Phase 9 for one document; ported to editor_tool v3.4 (imports a v3.4 export, applies the DOCX action sheet by script).
- `sheet_renumber.py`: renumbers box, table and figure numbers in the comment-sheet rows after the text was renumbered.

Not in this repository (fetch them, do not copy them here): the FAO style register and recommended-words JSON (`FAO-prompts`, `register/`), the NOCS export (`FAO-prompts`, `nocs/`; `run_gates.py` expects it at `tools\data\nocs_export_20261030.csv`), and `editor_tool.py` v3.4 (`conling-thesis-tools`, `thesis/`). `fao_styleguide.md` is in the root of this repository.

## Keeping this PC up to date

GitHub is the source of truth for the skills and scripts; a plugin copy goes stale. `python -I -X utf8 tools\sync_from_github.py` shows what differs (dry run); add `--apply` to update `C:\Users\User\.claude\skills\` (`fao-manuscript-editing`, `fao-pre-export-cleanup`) and `C:\Temp\Research-LE\_tools\`. Old copies go to `C:\Temp\Research-LE\_sync_backup\`. Remove any plugin copy of the same skills afterwards.

The heading and pronoun scans (G5, G6) live in `skills/fao-pre-export-cleanup/scripts/hp_checks.py` and run from `fao_extra_checks.py`.

`word_round.py` (numbered Word-phase rounds) is used through `skills/fao-word-phase`. Its gate inputs come from the job's `job_config.json` `"gates"` block (`original`, `master`, `source_md`, `sheet`, `top`, optional `series_verified`; `master`/`source_md` may be `"n/a: <reason>"`), plus `"exceptions"` (ruled findings with their decision numbers) and `"heading_abbr_exceptions"`. `start` refuses without `original`, `sheet` and `top` unless `--no-gates "<reason>"` is given.

`docs/job_template/` holds files for a new job folder; `sync_from_github.py` copies them to `C:\Temp\Research-LE\_template\`.

`docx_audit.py` reads `fao_recommended_words.json` from its own folder when it is there (the local `_tools` copy; it is not in this repository) for the Appendix 2 wrong-form check; without it that check is skipped.
