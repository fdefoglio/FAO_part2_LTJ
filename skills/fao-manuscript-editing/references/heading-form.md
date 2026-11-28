# Heading form — malformation taxonomy and resolutions (FAOSTYLE §8.1)

FAO headings are noun phrases in sentence case. `scripts/flag_headings.py`
detects the malformation patterns below at the end of 001NM1 (after the
heading-case step) and routes each flag; this file is the taxonomy and the
worked resolutions from real runs. The locked passes may not paraphrase, so
detection is scripted but **rewording is the editor's decision** — the script
never rewrites a heading itself.

## Routing — locked

Every flag goes **only** to the editor comments sheet (CONLING EDITOR sheet,
`STRUCTURE` rows). Two destinations are explicitly forbidden: the author
comment sheet, and separate flag rows in the DOCX action sheet.

The editor works each flag with a suggestions CSV of exactly
`{'current','to_replace'}` (`flag_headings.py -s <MS>_heading_suggestions.csv`):

- Quoted CSV; one row per flagged heading (several triggers on one heading =
  one row); `current` = the flagged heading text; `to_replace` = the proposed
  resolution, drafted after detection.
- `to_replace` may carry a style directive where the fix is a style change,
  e.g. `Normal, centred (caption): Poster for awareness-raising among
  villagers showing the FPIC procedure under the LMPL` or `Normal (paragraph
  holding the process diagram)`.
- Re-running the script preserves `to_replace` values already filled in.

Adopted rewords are applied as text edits **under the same label** (label
integrity untouched). When an adopted suggestion includes a style/level
change, that change is applied and tracked at the DOCX stage through the
normal DOCX-action-sheet flow — as an application row, not as an additional
flag.

Nothing in this file ever routes to the author comment sheet: heading
phrasing is editor-side in this pipeline.

## Detection triggers (script)

- `question-form` — heading ends with `?`.
- `interrogative-opener` — starts with How/What/Why/When/Where/Who/Which/
  Can/Could/Should/Would/Do/Does/Is/Are/… (checked after stripping the
  section number, so "7. How …" fires).
- `first/second-person` — we/our/us/you/your/I/me inside the heading.
- `meta-discourse` — "this section/chapter…", "let's", "we outline/describe/
  present/examine/discuss/review/explore/explain/show".
- `rhetorical-subtitle` — a colon followed by an interrogative or a
  rhetorical clause ("what it is", "why it matters", "how it works", …).
- `acronym-expansion` — a parenthesized acronym `(FPIC)` in a heading of
  eight or more words: take the short form once the acronym is defined in
  the text.
- `caption-like` — heading-styled line (markdown `#` marks or numbered)
  whose lead word is Figure/Table/Poster/Screenshot/Map/… or which runs
  past ~14 words: it is really a figure caption wearing a heading style.
- `empty-heading` — heading-styled line holding only an image token
  (figure/diagram holder): no heading text at all.

## Worked resolutions (proven runs)

| Original | Resolution |
|---|---|
| `7. How do we apply FPIC under LMPL?` | `7. Applying FPIC under LMPL` — question to noun phrase; first person out |
| `9. Next, we outline the LMPL methodology: Systematic Land Registration (SLR)` | `9. The LMPL methodology: Systematic land registration` — meta-discourse and "Next," out; gloss sentence-cased; unused acronym out |
| `Heading 1 (paragraph holding the process diagram, no text)` | `Normal (paragraph holding the process diagram)` — style demoted at DOCX stage; paragraph kept |
| `10. Free, Prior and Informed Consent (FPIC) – Procedure under Land Management Project Laos (LMPL)` | `10. FPIC procedure under the LMPL` — short acronym form; en-dash title splices restructured with a colon or merged |
| `10.1 But what does FPIC actually mean?` | `10.1 The meaning of FPIC` — conversational softeners ("But…actually") out |
| `11. Poster for awareness raising among villagers showing the FPIC procedure under the Land Management Project Laos (LMPL)` | `Normal, centred (caption): Poster for awareness-raising among villagers showing the FPIC procedure under the LMPL` — style demoted, caption text reworded, "awareness raising" hyphenated; section number dropped with the heading style |
| `11.1 How can FPIC be translated from theory into practice?` | `Heading 2: 11. Translating FPIC from theory into practice` — question to noun phrase; level and numbering settled with the parent section |
| `12. Identifying initial land-use zones and drafting base map` | `Normal, centred (caption of the screenshots above it): Identifying initial land-use zones and drafting a base map` — screenshot captioning, plus article fix |
| `12.1 Navigating challenges` | `Heading 2: 12. Navigating challenges` — level promoted to match the parent section |

## Manual checks the script cannot make (name them in the EDITOR sheet)

- **Level promotions/demotions and renumbering** — e.g. `11.1` becoming
  `Heading 2: 11.` alongside its parent: a style/numbering decision made with
  the section structure in view, applied at the DOCX stage.
- **Renumbering cascades** — when a numbered heading converts to a caption,
  later manual section numbers may need resequencing; the editor checks the
  surrounding numbering and logs the resequence in the DOCX action sheet.
- **Figure-adjacent headings** — a short noun-phrase heading directly above
  screenshots, maps or posters may be captioning them (see rows 12/12.1
  above); the Phase 8 sweep checks every heading against its neighbours.
- **Proper-noun headings** — a heading that is a published programme,
  conference or instrument name keeps its capitalization and is never
  flagged (FAOSTYLE §8.1 exception, already in 001NM1).

## Boundaries

- The script flags; it never rewrites. Every reword is a logged edit under
  the same label.
- Acronym-shortening assumes the acronym is defined in the running text
  (ACR-DEF-001); if the heading is the first mention in the chapter, keep
  the expansion and note the conflict in the EDITOR sheet instead.
- Question-form headings in quoted material, interviews or workshop-agenda
  reproductions are content, not headings — exclude by context, not by rule.
