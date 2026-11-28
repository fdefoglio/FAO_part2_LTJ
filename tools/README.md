# tools

Scripts for the FAO guide edit (from the VGGT job, Nov 2026, made job-neutral on 27–28 Nov 2026). Run from a job folder, for example `python -X utf8 ..\_tools\run_gates.py ...`.

- `run_gates.py`: one command for every delivery gate; writes `GATE_REPORT.md`.
- `series_defaults_check.py`: counts the series defaults in `docs/FAO_series_defaults.md`.
- `package_delivery.py`: `DELIVERY\<doc>\REF<epoch>_<name>_Edited.docx` and `_CommentSheet.xlsx`.
- `docx_audit.py`, `thv_scan.py`, `nocs_check.py`, `notes_scan.py`, `footnote_check.py`, `footnote_format.py`, `check_labels.py`, `sheet_quote_check.py`, `acr_*.py`, `heading_map.py`: the gates.
- `apply_phase9.py`: copied unchanged; it still loads editor_tool v3.2 and needs porting to v3.4.

Not in this repository (fetch them, do not copy them here): the FAO style register and recommended-words JSON (`FAO-prompts`, `register/`), the NOCS export (`FAO-prompts`, `nocs/`; `run_gates.py` expects it at `tools\data\nocs_export_20261030.csv`), and `editor_tool.py` v3.4 (`conling-thesis-tools`, `thesis/`). `fao_styleguide.md` is in the root of this repository.
