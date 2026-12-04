# FAO series defaults (guides and annexes)

Rulings Frans has already made on the VGGT job (28 Nov 2026), kept as defaults for every FAO guide. At Phase 0b `series_defaults_check.py` counts each detectable default in the new manuscript, and Claude raises **one** decision row "series defaults: confirm" with the counts, plus only what is new or different. A default Frans overrides for one job is logged in that job's `DECISIONS.md` and in `job_config.json`; it is not changed here. Change this file only when Frans promotes a new ruling (add a row, never edit a row: supersede it).

| ID | Default | Basis | Detector |
|---|---|---|---|
| S1 | Curly apostrophes and quotes (’ ‘ “ ”). Add a missing possessive where the text needs one ("Indigenous Peoples’ lands") | VGGT 1; FAOSTYLE | `series_defaults_check.py` D1; thesis preflight A6 |
| S2 | No serial comma in short lists | VGGT 6; FAOSTYLE §5.4 | D2 (heuristic) |
| S3 | Hyphenation: open noun, hyphenated attributive modifier ("benefit sharing" / "benefit-sharing arrangements"); compounds with no Appendix 2 entry follow the document's majority; Appendix 2 entries as listed | VGGT 7, 92 | preflight consistency rows |
| S4 | Boxes: consecutive "Box n. Title", sentence case, not "Box X.Y". Case examples are their own series ("Case example n"). Box and case-example titles share one size and weight (bold 11 pt in VGGT: measure the original) | VGGT 8, 32, 99, 105; FAOSTYLE §2.2.5 | D3; `docx_audit` DLV-boxnumber, DLV-titleformat |
| S5 | Annex tables, boxes and figures: A prefix, title above ("Table A2.1"); a table without a title gets an author row asking for a short one | VGGT 20 | D4 |
| S6 | One reference list per annex, titled "References", unnumbered. Where uncited entries exist: "Bibliography" with "References" and "Further reading". A work named in the text counts as cited | VGGT 9, 21, 25; FAOSTYLE §2.1.5.1 | D5 |
| S7 | Headings: four levels at most (§2.2.3); unnumbered body headings = the next level down; question or "How…" headings reworded to noun phrases, with an author row informing the author. VGGT and similar topic terms in headings are a logged exception to §3.5 | VGGT 10, 11, 31, 118 | D6; preflight heading rules |
| S8 | "et al." italic in every file (Appendix 2: "et al. italicized") | VGGT 18, 95 | D7; `docx_audit` DLV-appendix2 |
| S9 | A sentence must not open with an abbreviation: write the name out where that is a light fix, log it where only a recast works | VGGT 26 | D8 |
| S10 | Abbreviations: in each chapter or box the first mention carries "(ABBR)" if the abbreviation is used later; one definition per chapter or box; a later name-only form stays unbracketed. FAO and COVID-19 never expanded | VGGT 107; FAOSTYLE §7, ABB-7-010 | `acr_firstmention.py`, `acr_audit_postedit.py` |
| S11 | Short Name in tables and lists (NOCS §6.3.1.2): the one Apply row this causes is a logged exception | VGGT 17 | `nocs_check.py` |
| S12 | Footnotes: indicator after terminal punctuation, no space before it; note text in the original's dominant size and font (8 pt Calibri in VGGT: measure the original) | VGGT 75, 103; FAOSTYLE §11 | `notes_scan.py`, `footnote_format.py` |
| S13 | No empty paragraphs for spacing except page-break paragraphs; the spacing moves to Space Before/After. Body spacing is measured from the original, not copied from VGGT (12 pt after, lead-in 4 pt) | VGGT 50 | thesis preflight A7; `spacing_normalise.py` |
| S14 | Bold only in boxes, tables, captions, title blocks, reference-list author names and quotations; none in running text (§9.2) | VGGT 59–62 | `bold_cleanup.py`; `docx_audit` ITA-9_2-002 |
| S15 | Every table and figure has a callout in the text; one consolidated source-line author row per document for elements without a source line | VGGT 64, 66 | `docx_audit` |
| S16 | Bare footnote URLs: identify by web search, full reference only on an exact match, otherwise an author row | VGGT 33 | manual, logged |
| S17 | The editor's own credit line is never an author query. An `[EXPANSION NEEDED]` placeholder is looked up (issuing body) before it becomes an author row | VGGT 97, 101, 105 | `docx_audit` DLV-placeholder |
| S18 | Sentences over 34 words are split. A split needing a new subject must not repeat the previous sentence's head noun and must not open This/These/Those/There + verb; pick the noun up with a qualifier ("Suitable forms include") and check both halves against the cap | VGGT 53–57, 110 | `thv_scan.py` |
| S19 | Judgement calls are decided by FAOSTYLE, the skill and this file, logged as editor rows, no stops. Notify only when a document is ready or for something irreversible | VGGT 34, 36 | process |
| S20 | Comment sheet: Author / Editor / Archive tabs; positions are section + quote, no page numbers; renumbering a box or table updates the live issue titles too; every quoted passage is checked against the delivered file | VGGT 30, 115 | `sheet_quote_check.py`, `sheet_renumber.py` |
| S21 | Delivery: `DELIVERY\<doc>\REF<epoch>_<original name>_Edited.docx` and `_CommentSheet.xlsx`, one epoch per document shared by its two files | VGGT 48 | `package_delivery.py` |
| S22 | Word stage: Claude applies the DOCX action rows by script and verifies; Frans updates the ToC (F9 on the ToC only) and runs Word Compare | VGGT 29 | `apply_phase9.py` (v3.4) |
| S23 | Titles of CFS policy products in running text are roman, consistently (VGGT, RAI, the Action Plan and the like), not italic | FAO27112026 D49, E25 (Frans chose roman over italic) | `docx_audit` (italic titles), manual |
| S24 | Supersedes the ToC part of S22: the ToC is updated by the `toc` round (`word_round.py round --step toc --allow-structure`, Word COM), not by Frans pressing F9. That round runs last, before the Phase 10 final check, so the checker has real page numbers. Word Compare stays with Frans | FAO27112026 D49, D54, E32 (v03 rendered 19 pages against ToC page 50) | `toc_update.py`, `word_round.py` |
| S25 | Reference order: surnames with a lower-case particle (de, van, von) are sorted under the main name ("de Oliveira" under O), as docx_audit REF-12_5_1-001 checks | VGGT 121.2 | `docx_audit`, `para_ops.py` `insert_ref` |

Topic rulings are not defaults. VGGT's FPIC long form, "states" lower case, "Indigenous" capitalised and "Afro-descendant Peoples" belong to that job. The mechanism is the default: a defined long form is used everywhere, and the job's terms go in `job_config.json` and `DECISIONS.md`.
