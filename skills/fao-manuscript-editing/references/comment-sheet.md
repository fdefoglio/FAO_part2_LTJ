# Comment sheet & author-query round (Phase 8)

The comment sheet is the single document the author receives. It consolidates
everything that needs the author — nothing editorial (already fixed) is in it, and
nothing blocking is left out. It is built from the parked actions accumulated in
Phases 1–7: `[Author to provide]` blockers, `[Author to confirm]` queries, struck
reference entries earmarked for "Further reading", the rectification report's
parked author actions, a missing or misplaced Keywords block under the abstract
(see the SKILL's locked keywords procedure) — **plus every issue only the author
can resolve that the editing passes surfaced** (the locked pipeline must not fix
these editorially; they are judgement calls about the author's meaning, facts, or
intent).

## Governing standard — CONLING, fetched live at Phase 8 start

The sheet follows the CONLING comment-sheet standard
(`CONLING_CommentSheet_STANDARD.md` + `CONLING_CommentSheet_TEMPLATE.tsv` in
`github.com/fdefoglio/language-analysis-presets`). The repo is the single master
and is revised between jobs — fetch it at the start of Phase 8 and follow the
fetched text as written:

```
curl -sSL -o /tmp/CONLING_CommentSheet_STANDARD.md https://raw.githubusercontent.com/fdefoglio/language-analysis-presets/main/CONLING_CommentSheet_STANDARD.md
curl -sSL -o /tmp/CONLING_CommentSheet_TEMPLATE.tsv https://raw.githubusercontent.com/fdefoglio/language-analysis-presets/main/CONLING_CommentSheet_TEMPLATE.tsv
```

The format sections below are a fallback memory aid — where they disagree with
the fetched standard, the standard wins. If the fetch fails, ask the user to
paste the standard — never work from memory. **Never invent issue categories
per job**: new categories are added to the standard first, and only the
standard's categories may appear in an `Issue` cell.

Fixed invariants, so a run cannot drift between fetches:

- Quoted TSV (every field in double quotes, inner quotes doubled), UTF-8 **with
  BOM**, `.tsv` — never `.csv`, never unquoted.
- Header row exactly `""  "Position"  "Issue"  "Comment"` (first cell empty);
  rows numbered 1, 2, 3 … in the first column.
- `Issue` is `[CATEGORY] short label` from the standard's fixed category list.
- While editing, every `Comment` ends with `[ref n]` — the paragraph label(s) of
  the working labeled markdown. If labels shift, remap them.
- At delivery, the AUTHOR sheet is converted per the standard: page numbers
  (from a PDF of the final document exported from Word) go into `Position`,
  and the `[ref n]` tags are removed. The first four columns are never edited
  or reordered after the sheet is sent.
- Two sheets per job: the AUTHOR sheet (this Phase 8 sheet,
  `<Client>_CommentSheet_AUTHOR.tsv`) and an internal EDITOR sheet. The
  pipeline's DOCX action sheet (`references/docx-action-sheet.md`) is the
  DOCX-mechanics subset of the EDITOR sheet and keeps its own task-specific
  columns; other editor-internal notes follow the CONLING EDITOR-sheet naming
  and categories. Never merge material between the two directions.

## The routing test (mandatory, row by row)

Before a candidate comment enters the sheet, classify it: **who must act?**

- **AUTHOR** — resolving it needs the author to *supply* (a source, a locator, a
  translation, the missing keywords under the abstract), *decide* (preferred
  wording, whether a repetition is intentional) or *confirm* (a fact, a year, a
  deletion, the placement of a keywords block found outside the abstract). →
  AUTHOR comment sheet.
- **EDITOR** — resolving it is a mechanical task the editor performs, typically
  in Word at the DOCX stage: applying `[SPECIAL]`-skipped edits, correcting the
  content behind a `⟦N|…⟧` token (field citation, cross-reference), re-sorting
  the reference list, inserting author-supplied content, deleting author-confirmed
  struck entries, anything phrased "apply manually in Word", "at the DOCX stage",
  "the importer skips", "move/re-sort …". → DOCX action sheet
  (`references/docx-action-sheet.md`), never the author sheet.
- **MIXED** — split it: the author-side kernel (supply/confirm/decide) stays as an
  author-sheet row; the editor-side application step becomes an action-sheet row
  that references the same label(s). Example: "supply the missing URL (author);
  the entry is [SPECIAL], so the rectified text is applied in Word (editor)" is
  two rows, one in each sheet — never one row asking the author to do Word work,
  and never one row telling the editor to chase the author.

A comment addressed to the editor contaminates the author sheet (the author
cannot act on it, and it leaks process internals); a comment addressed to the
author contaminates the action sheet (the editor cannot resolve it and delivery
stalls). When in doubt, ask: *could this be closed without writing to the
author?* If yes, it is editor-side.

Heading phrasing is always editor-side in this pipeline: headings that do not
look like headings (question form, first/second person, rhetorical colon
subtitle — e.g. "How do we apply FPIC under LMPL?") are detected by
`scripts/flag_headings.py` in Phase 3 and parked as `STRUCTURE` rows in the
EDITOR sheet. They never enter this author sheet, and the author is never
asked to reword a heading.

## Sheet structure (CONLING format)

Tab-separated values, one row per comment, exactly these columns (header from
the template):

| Column | Content |
|---|---|
| `""` (no name) | Running row number. |
| `Position` | Where it is, in a form the reader can find: the section number plus a short verbatim quote, e.g. `§2.7.2, para 3: "…Dolatabad et al., 2022…"`. For documents without section numbers (e.g. reports), use page and paragraph: `p. 11, para 2`. Several places are separated by ` \| `. During editing the labeled markdown is the position source (quote + heading/section); in the version sent to the author the page number comes first: `p. 54, §2.7.2, para 3: "…"`. |
| `Issue` | `[CATEGORY] short label` — a short neutral label naming the problem, not a full sentence, e.g. `[REF-MISSING] McKinney (2017)`. |
| `Comment` | The full comment: what was found (with a short quotation where it carries weight), why it matters, and the concrete request — ending in the decision the author must make. While editing, end with `[ref n]`, the paragraph label(s) of the working markdown. |

The author reads this sheet without the manuscript beside them: every row is
self-contained. Labels are stable across the whole pipeline (the import key for
the client's DOCX round-trip), so a label reference stays valid from first sheet
to final DOCX — page numbers can shift during layout.

## Issue categories (CONLING fixed vocabulary)

AUTHOR-sheet categories — from the standard, never invented per job:

| Category | Use for |
|---|---|
| `REF-MISSING` | A source cited in text has no reference-list entry; incomplete reference details only the author can supply (e.g. the full author list where `et al.` was used, rule 65). |
| `REF-YEAR` | Year, author or spelling conflict between in-text citation and list entry; duplicate entries with different years. |
| `SOURCE-NEEDED` | A claim left without support: legal/statistical/scientific/event claims, undocumented decrees or international-organization decisions, unattributed stakeholder claims. |
| `DATA` | Text contradicts tables or data; word-vs-numeral inconsistencies ("seven (8) trustees"). |
| `QUOTE` | A quotation to verify against its source (e.g. a verbatim legal/policy quotation checked against the official text). |
| `CONTENT` | Placement, structure, chronology or logic only the author can settle; unclear actors and antecedents; duplication and near-verbatim repetition across sections (offer consolidation vs retention); parallel subsections repeating an identical formula; citation-practice queries (shorten the second full citation to "the Act"?). |
| `TERM` | Terminology or wording the author must choose ("rigidified"; duplicated words "sectors of sectors" — suggest the probable intended form, ask for confirmation). |
| `ADMIN` | Front matter and administrative items: missing abstract; missing or misplaced Keywords block under the abstract (see the locked keywords procedure); annexures, receipts. |

EDITOR-sheet categories (internal notes; the DOCX action sheet carries the
Word-stage mechanics): `PIPELINE`, `REMAP`, `REF-CLEANUP`, `ACR-DEF`, `TERM`,
`STRUCTURE` (heading-form flags from `scripts/flag_headings.py` —
question-form, first/second-person, meta-discourse, rhetorical-subtitle,
acronym-expansion, caption-like or empty headings, parked here — and only
here — for the editor, each with its resolution suggestion from the
`{'current','to_replace'}` CSV; taxonomy and worked resolutions in
`references/heading-form.md`),
`CHECK`, `LOCKED`
(non-negotiable house rule), `PENDING-AUTHOR` (editor action waiting on an
author reply).

Reference-list queries route by kind: uncited or duplicate entries (cite /
delete / move to further reading) are AUTHOR rows (`REF-MISSING` / `REF-YEAR`);
`[SPECIAL]`-tagged entries whose rectification did not reach the DOCX are NOT
author rows — they are editor-side manual actions and go into the DOCX action
sheet, which stays with the editor.

## Writing rules

- **Neutral, diagnostic, not accusatory.** Describe what the text does, not what
  the author did wrong. Quote the manuscript briefly where it carries weight.
- **End every comment with a concrete, answerable request** — the decision or the
  fact the author must supply. Where a choice exists, offer the options explicitly
  ("shorten to a cross-reference, or confirm the repetition is intentional";
  "consolidate into one paragraph with a table, or retain standalone subsections").
- **Say when no action may be needed.** If an apparent issue is plausibly
  intentional (a conclusion that opens with "To summarise"), say so — the author
  confirms rather than being ordered to change.
- **Do not convert what you cannot settle.** If the text itself does not resolve a
  query (a process flow that names no actor for a step), say so explicitly ("I have
  not converted this one because the process flow does not settle it") rather than
  guessing.
- **Suggest the probable fix, ask for confirmation.** For wording errors propose
  the likely intended form ("possibly intended as 'sectors of society'"); for
  missing actors name the candidates ("the NAMC, the Minister, or the
  transformation guidelines?").
- **Cross-reference related comments** by number when they interact (a duplicate
  entry under one number, the in-text citation that must follow the retained entry
  under another).
- **Blockers first**, then confirmations, then cosmetic queries.
- **No invented content.** The sheet asks; it never supplies facts.

## Build, return and finalisation

1. **Build** the sheet per the CONLING standard and template (fetched live — see
   above); save as `<Client>_CommentSheet_AUTHOR.tsv`.
2. **Send.** The first four columns are never edited or reordered after sending.
3. **Return.** The author adds a fifth column, `Remarks`, with an answer per row.
   The remark is the instruction.
4. **Finalise.** Add `Status` (`Implemented` · `Partly implemented` · `Not
   implemented`) and `Editor note`. The Editor note says, in plain English, what was
   done and where, or why not. Authors' Remarks stay unchanged. A row the author's
   answer made unnecessary: `Implemented`, note "No longer needed" (D121.4). A sheet
   returned blank: every row "Not implemented: no answer received", and the document
   goes out as edited (D116a). `tools/finalize_sheet.py` adds both columns and the
   Overview counts from a notes TSV, and refuses on a missing or unknown ID, a Status
   outside this list, or changed question columns (`--no-answer` for a blank sheet).
5. **Verify** each row against the delivered file (`sheet_quote_check.py` in the gates).
6. **No second question round:** open points stay on the returned sheet (memory
   `fao-finalization-delivery`; the whole round is Phase 12 in SKILL.md). Exception:
   the client answered only in part (Phase 12).

## After the round

Update the author action checklist (progress tracking per item), then proceed to
Phase 9 (DOCX handoff + post-edit audit). The final DOCX incorporates all
implemented responses; the status-appended TSV is the audit record.
