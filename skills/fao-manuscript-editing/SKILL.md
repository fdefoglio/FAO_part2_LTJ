---
name: "fao-manuscript-editing"
description: "The single FAO editing skill — complete house-style pipeline: FAOSTYLE rule-register preflight, LANG-EVAL, locked passes (001NM1, 001NM2, 001NM2B, 001NM3, 001WRR, 002ThV), author–date citation validation and gap analysis, references rectification, CONLING comment sheets, editor_tool DOCX round-trip, and the NOCS gate at edit and delivery. Use whenever the user loads any fao_* preset (fao_editor1, fao_editor2, fao_citation_agent, fao_project_manager_v2), mentions a pass code, hands over or starts an FAO manuscript edit, or asks for FAOSTYLE checking, acronym or abbreviation definition, a preflight, heading structure or hierarchy, bold text that should be headings, NOCS country names, sentence-length or repetition scanning, weak openers (This/These/There + verb), citation validation, gaps or density, LANG-EVAL, references rectification, comment sheets (including tidying the author comment sheet), the author action checklist or editor_tool export/import. From Phase 9 onwards every fix in the Word file is a numbered round made by the fao-word-phase skill (applied automatically, never by hand). The whole job runs in one straight Opus session through this skill, with no subagents."
---

# FAO manuscript editing — master pipeline

**Source of truth (28 Nov 2026).** This skill, `fao-pre-export-cleanup` and the scripts live in GitHub, `fdefoglio/FAO_part2_LTJ` (`skills/`, `tools/`, `docs/`). A plugin copy goes stale. At the start of a job run `python tools/sync_from_github.py` (from the repository, or fetched with curl from raw.githubusercontent.com) to bring `C:\Users\User\.claude\skills\` and `C:\Temp\Research-LE\_tools\` up to date, and use the user-level skills, not a plugin copy. Fix a skill or script in the repository, never in a plugin cache.

**Word phase (Phase 9 onwards): `fao-word-phase`, always.** Once the edited text is imported into the DOCX, every fix Frans asks for in Word is one numbered round made with `word_round.py` (`WORK\WORD\v01`, `v02` …, record in `WORD_VERSIONS.md`). Load the `fao-word-phase` skill at Phase 9 without being asked. Never edit a delivered DOCX in place and never make a dated ad hoc copy.

**One straight Opus session, no subagents (decisions 41, 42, 47, 57, 57a; FAO27112026).** The whole job runs in one Opus session at High effort, through this skill, phase by phase. Do not hand passes, checks or reads to subagents: on this machine agents asked for Opus ran on Sonnet or Haiku, and two edit runs had to be voided. The independent checks (the Phase 10 final check and the Phase 11 retro) run in a **fresh Opus session that Frans starts** and that did not do the edit; it writes findings only, and the job session fixes them and writes the receipt.

**Retro (Phase 11, always): tag every ruling in `DECISIONS.md` as `job`, `house` or `skill` when it is made, and log each `skill` row in `SKILL_CANDIDATES.md` at once; after the Phase 10 receipt a fresh Opus session started by Frans proposes the skill patches, Frans answers by number, and they ship in one pull request. See "Phase 11".

Before Phase 0: version 0.** An author's DOCX is first cleaned with `fao-pre-export-cleanup` (empty paragraphs, spaces, quotes, heading promotions, bold, footnote format, run formatting), and only that version 0 is exported. Labels, the quote's preflight and LANG-EVAL, and every pass then refer to one export. Do not export the author's raw file.

A locked, multi-phase editorial pipeline for FAO information products. The output is a
publication-ready manuscript plus an auditable trail separating what was fixed
editorially from what the author still has to supply.

The pipeline is deliberately conservative. Its value is predictability: the same
manuscript run twice produces the same edits, and every edit traces to a rule ID.
Locked mode forbids creative rewriting, which would destroy that property.

This is the only FAO editing skill and the only FAO editing process. It is the
result of the Part 1 and Part 2 iterations of the land governance series. The
older fao-editorial-workflow and fao-heading-preflight skills were folded into
it on 31 October 2026 and retired. The project instructions' presets map onto
the phases here:
- `fao_editor1` is Phase 3;
- `fao_editor2` is Phase 4;
- `fao_citation_agent` is Phase 5;
- `fao_project_manager_v2` is the checkpoints, locked mode and the Phase 6
  validation summary.

Loading a preset means running this pipeline, or the phases the user names.

## Sequential passes, parallel documents

Within one manuscript the phases run strictly in order: editor1, then editor2,
then citations, with a checkpoint between each. Every pass works on the
previous pass's output. 001NM2B splits are validated by 002ThV, and each
logged edit refers to the text it was applied to. Running two passes over the
same text at once would produce competing edits on the same sentences and
break the audit trail. Do not parallelize passes.

Documents of one job (a main text and its annexes, or several papers) run one
after another in the same session, each through the whole sequence, after the
series-wide decisions are settled (Phase 0b), so every document applies the same
choices. If Frans wants them faster, he starts a separate Opus session per document;
Claude does not start subagents for it.

The independent checks (the Phase 10 final check and the Phase 11 retro) need a
reader that did not do the edit: a fresh Opus session that Frans starts, given the
filled prompt. It writes findings only; the job session fixes them.

**Safety net if an Agent call is made anyway** (for example a read-only scan Frans
asks for in so many words): set `model: "opus"`, then check the model it actually
ran on in `subagents\*.meta.json` of the session. If it differs, void the output,
redo the work in the main session and tell Frans (decisions 41, 42: two edit runs
voided because "Opus" agents ran on Sonnet).

## Operating defaults

- **Base model:** Opus, High effort; check the model at the start of each session
  (the status line or `/model`). If it is not Opus, say so to Frans before any pass
  runs. Judgement-heavy phases (001NM2B split accept/reject, citation gap analysis,
  editor discussion notes) that fail a checkpoint twice are rerun by Frans in a new
  Opus session, not handed to an agent.
- **Locked mode binds every phase:** `forbid_paraphrasing`, `forbid_rephrasing`,
  `forbid_synonym_substitution`; word-count drift ≤ 8 percent; content outside a
  logged edit stays byte-identical; every change carries an ID and a rule reference;
  20-line processing window (citation phase and the standalone audits excepted —
  they need full-text context).
- In practice: fix what is *wrong*, leave what is merely *not how you would have
  written it*. Phrase-level repair is permitted where the phrase is genuinely awkward
  or incorrect; sentence-level rewriting is not. A clumsy but correct sentence
  stays. If a preferred term looks wrong for the context, log it rather than
  swapping it.

## Label integrity (import contract) — hard rule

Manuscripts carry stable paragraph labels `[n]` (including `[Empty Paragraph]`
placeholders and reference-list entries). They are the import key for the client's
DOCX pipeline and override every other consideration, including reference-list rules.

- The edited manuscript must contain **exactly the same label set as the source, in
  the same order**. Never add, renumber, reorder or delete a label — this binds
  headings and reference entries too.
- Text under a label may change freely; the label itself is untouchable.
- Protected tokens `⟦N|…⟧` (editor_tool v3 exports) stand for live Word content:
  reference-manager citations, cross-references, SEQ numbers, images, equations.
  Keep every token exactly once, unchanged, in its own paragraph; it may move
  within that paragraph. The importer refuses a paragraph whose tokens were
  dropped, duplicated or copied from another paragraph, and that paragraph's edits
  are then lost. The text after `|` is display-only — Word regenerates it, so edits
  there are ignored — and a label ending in `…` is truncated, not wrong. If the
  content behind a token needs correcting (a field citation with the wrong year, a
  cross-reference to the wrong table), keep the token and log the correction as an
  EDITOR TASK row in the DOCX action sheet.
- Deletions: never remove a labelled paragraph — strike it through instead
  (`[83] ~~entry text~~`). Uncited reference entries are struck in place, not removed.
- Uncited reference entries (author–date system, rules 52 and 60) stay under
  their original labels, struck through. Park the entry texts in the author
  action checklist under `## For editor's action in DOCX`, with two
  instructions:
  - add a "Further reading" subheading at the DOCX stage. Rule 60 gives the
    overall title "Bibliography" with the subsections "References" and
    "Further reading"; retitle to "References" alone only if the uncited
    entries are dropped entirely;
  - delete the struck lines once the import has succeeded.
- Insertions: never invent a label. Park new content (reference entries, headings)
  in the author action checklist — the author supplies or approves it; once
  supplied, the editor-side application at the DOCX stage is tracked as an INSERT
  row in the DOCX action sheet (`references/docx-action-sheet.md`).
- Verify before every delivery: extract `^\[(\d+)\]` from source and edited files;
  the sequences must be identical. Use `scripts/check_labels.py`.
- Binds every phase; the highest-risk spot is reference-list work — re-ordering,
  splitting or pruning happens only via labels, never by restructuring the list.

## Keywords under the abstract — locked procedure (FAOSTYLE)

FAO layout places the keywords directly under the abstract — in their own
labeled paragraph, or at the end of the abstract paragraph itself. The
official markdown styleguide (which replaces the PDF guide) requires them
rendered **alphabetical, lower case except proper nouns**. Authors reliably
get this wrong, so it is a scripted step wired into the chain — not a
reminder.

- **Where it runs:** Phase 3, at the end of 001NM1, *after* the heading-case
  normalization (headings must already be sentence case, or their capitalized
  words pollute the proper-noun evidence), on the 001NM1 output file:
  `python3 scripts/normalize_keywords.py <edited>.md --write`. A project-supplied
  copy of the script in the upload/mount folder wins over the bundled one.
- **What it does:** locates the abstract first and treats only the keywords
  block directly under it (its own paragraph within ~12 lines after the
  abstract and before the next heading, or at the end of the abstract
  paragraph itself); a keywords-looking string anywhere else is never edited
  silently. The block's list is sorted alphabetically (case-insensitive) and
  items with no proper-noun evidence anywhere in the manuscript are
  lowercased. Capitals are kept for words capitalized mid-sentence elsewhere,
  for all-caps tokens (FAO, GIS, COVID-19), and for `--proper` whitelisted
  names; words with no evidence are kept as written and flagged UNCERTAIN for
  the editor — never silently lowercased (locked mode). The label, the
  `Keywords:` lead-in (including any markdown bold), the rest of the abstract
  paragraph and every other byte of the file stay untouched; duplicates are
  flagged, not removed.
- **Review trail:** the script's report is the 001NM1 log entry for keywords.
  After `--write`, re-run to confirm no sort/case issues remain; DUPLICATE and
  UNCERTAIN rows are resolved by the editor (duplicate removed, uncertain word
  confirmed against the manuscript) and the resolutions noted in the technical
  review report.
- **Nothing under the abstract (exit 3):** raise one row in the Phase 8
  comment sheet — if keywords exist elsewhere, ask the author to confirm
  placement; if none exist, ask the author to supply them. **Never** add,
  relocate or invent keywords in the labelled markdown — a new paragraph is a
  new label, and the import contract (above) forbids it.

## NOCS country names — scripted gate (FAOSTYLE §6.3.1)

Country names are the easiest FAOSTYLE rule to check and the one the client
noticed first when it slipped (P4 "Tanzania", P6 "Laos", October 2026). A
reminder in a "fix editorially" list was not enough, so this check is a
scripted gate with a receipt, like the keywords step.

- **Tool and data.** `nocs_check.py` with the official NOCS export
  (`nocsDataExport_*.csv`, from https://www.fao.org/nocs/en). GitHub is the
  single master copy. Fetch both at Phase 0:

  `FAO-prompts` is a **private** repository, so raw.githubusercontent.com URLs return 404.
  Use the copies in `C:\Temp\Research-LE\_tools\` (`nocs_check.py`, `data\nocs_export_20261030.csv`;
  byte-identical, kept by `sync_from_github.py`), or fetch with the signed-in `gh`:

  ```
  gh api repos/fdefoglio/FAO-prompts/contents/nocs/nocs_check.py -H "Accept: application/vnd.github.raw" > /tmp/nocs_check.py
  gh api repos/fdefoglio/FAO-prompts/contents/nocs/nocsDataExport_20261030.csv -H "Accept: application/vnd.github.raw" > /tmp/nocs_export.csv
  ```

  `nocs/README.md` in that repository names the current export file. If the
  fetch fails, use the project docs `claude/scripts/nocs_check.py` and
  `claude/data/nocsDataExport_20261030.csv`. Use `nocs_lookup.json`
  (`--lookup`) only when no export is available, and say so: it maps full
  names only and lacks recent changes such as Naoero. **If neither the script
  nor the NOCS data can be found, stop and ask the user.** Do not skip the
  step and do not check by eye instead.
- **Where it runs:**
  1. Phase 3, at the end of 001NM1, after the keywords and heading steps:
     `python3 nocs_check.py <edited>.md --nocs <export>.csv --out-dir <run>`.
     Fix every **Apply** row in the markdown as a logged 001NM1 edit.
  2. Phase 9, on the imported DOCX:
     `python3 nocs_check.py <MS>_v1.docx --nocs <export>.csv --gate`. The
     gate passes only with Apply 0.
  3. Any later round (Phase 10 or a comment-sheet finalisation) before a
     file is called final:
     `nocs_check.py <final>.docx --nocs <export>.csv --apply <out>.docx --gate`.
     `--apply` replaces and yellow-highlights Apply rows only. Re-run until
     the gate passes. Text added in that round is checked too.
- **What the actions mean.**
  - **Apply:** fix editorially. Typical cases are Tanzania → the United
    Republic of Tanzania, Laos/Lao PDR → the Lao People's Democratic
    Republic, Vietnam → Viet Nam, Niger → the Niger, and full names →
    Short Name. The tool handles the article rules: none at the start of a
    heading, after a colon, comma or en dash in a heading, in keywords, or
    in a place of publication.
  - **Verify:** an editor decision, recorded in the editor sheet. It covers
    possible proper names (Tanzania Land Alliance, High Court of Tanzania,
    Belgian Congo), in-text citation keys that must change with their
    reference entry, defined abbreviations such as "(Lao PDR)" to delete,
    "northern Laos" (the article moves before the modifier), and US/UK used
    as a noun.
  - **Protected:** left alone. Quotations, published titles and publishers
    in references, UK and USA in references, and US/UK used as adjectives.
- **Receipt.** `<stem>_nocs_receipt.md` (data file and checksum, counts,
  gate result) is part of the 001NM1 receipt and of the Phase 9
  verification. A zero-findings receipt is still delivered: it is the
  evidence that the check ran. Exit code 2 means a setup error and the
  checkpoint fails.
- **Never an author choice.** NOCS is mandatory for FAO content. Never put
  it to the author as a question ("Laos or Lao People's Democratic
  Republic?"). An author reply such as "Laos is fine" does not override it:
  keep the NOCS form and record `[Implemented editorially]` with the rule.
  The same applies to every other mandatory FAOSTYLE rule.

## Weak openers — scripted gate (002ThV)

A sentence must not open with a pronoun subject that only points back:
**This + verb**, **These + verb**, **Those + verb** or **There + verb**
("These include…", "This requires…", "There are…"). Fix it by naming what the
pronoun stands for, taken from the sentence before ("These **barriers**
include…", "This **right** includes…"). That is a phrase-level repair at the
opener, allowed in locked mode. "This" or "These" as a determiner before a
noun ("This approach requires…") is fine.

**It + verb** is allowed only when its subject is unmistakable from the
sentence before ("The guide… It also highlights…"). It is borderline weak, so
every "It" opener is reviewed:
- referent unclear or two sentences back → name it ("Such grouping may…");
- expletive "it" with no referent ("It is relevant to reaffirm that…", "It is
  equally useful to clarify…", "It can also be said that…") → recast at the
  opener, usually by deleting the frame ("FPIC is…");
- inside a quotation → leave it (rule 42).

Splitting long sentences is where these openers are created, so the gate runs
on every split and again on the delivered file:

1. **001NM2B validation.** A split whose second sentence opens with a blocked
   opener fails 002ThV. Rephrase at the split point (name the referent), or try
   another split, or fall back to no split. When a split needs a new subject, do
   not repeat the previous sentence's head noun and do not open with
   This/These/There + verb. Pick up the noun with a qualifier ("Suitable forms
   include…", "Options include…") and check both halves against the 34-word cap
   (VGGT D110; series default S18). The `sentence_cap` gate checks the cap on the DOCX.
2. **002ThV pass.** Scan the whole text, not only the splits: the author's own
   "This includes…" and "These may include…" are fixed the same way.
3. **Delivery check (Phase 9, and every later round).** Run the scan on the
   exact delivered DOCX against the client original. It reads body, tables at
   any depth, text boxes and footnotes, and marks each hit as introduced by the
   edit or already in the original. Blocked openers must be 0. Every "It"
   opener is listed for review.

This section replaces the narrower `opener_block_regex` in the project preset
and in `references/passes.md` (This/There and a closed verb list). That regex
missed "These include", "This includes" and any verb outside its list: in the
VGGT guide (Nov 2026) 13 split-made and 11 author-made openers passed it.

**Tool.** The check needs part-of-speech tagging (a regex cannot tell "This
requires" from "This approach requires"). Install spaCy once
(`pip install spacy && python -m spacy download en_core_web_sm`), write the
script below to `/tmp/thv_scan.py`, then run:

```
python3 /tmp/thv_scan.py <delivered>.docx --original <client original>.docx --out <stem>_THV_hits.tsv
```

Exit 1 means a blocked opener introduced by the edit. Fix it, rerun and keep
the TSV with the phase receipts.

```python
"""Weak-opener scan (002ThV gate), 10 Nov 2026.
Flags every sentence that opens with This / These / Those / That / There used as the subject
(a pronoun, not a determiner: "This approach requires" is fine, "This requires" is not), followed by
a verb, with at most one adverb between ("These also include"). Sentences opening with "It" + verb
are listed separately for review: allowed only when the subject is unmistakable from the sentence
before. With an original DOCX, each hit is marked as introduced by the edit or already in the original.
Reads body, tables (any depth), text boxes, footnotes and endnotes.
Usage: python3 thv_scan.py <edited.docx> [--original <original.docx>] [--out hits.tsv]
Exit 1 if a blocked opener was introduced by the edit (or, without --original, if any is found).
Needs spaCy with en_core_web_sm."""
import sys,re,csv,argparse,zipfile
from lxml import etree
import spacy
W='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
MC='{http://schemas.openxmlformats.org/markup-compatibility/2006}'
BLOCK={'this','these','those','that','there'}
def texts(path):
    z=zipfile.ZipFile(path); out=[]
    for name,kind in (('word/document.xml','body'),('word/footnotes.xml','footnote'),('word/endnotes.xml','endnote')):
        if name not in z.namelist(): continue
        root=etree.fromstring(z.read(name))
        for p in root.iter(W+'p'):
            e=p; skip=False; where=kind
            while e is not None:
                if e.tag==MC+'Fallback': skip=True; break
                if e.tag==W+'txbxContent': where=kind+'/text box'
                elif e.tag==W+'tc' and where==kind: where=kind+'/table'
                e=e.getparent()
            if skip: continue
            # only this paragraph's own text: skip text of a text box anchored in it
            def own(x):
                a=x.getparent()
                while a is not None and a is not p:
                    if a.tag==W+'txbxContent': return False
                    a=a.getparent()
                return True
            t=''.join((x.text or '') if x.tag==W+'t' else ' ' for x in p.iter(W+'t',W+'tab',W+'br') if own(x))
            t=re.sub(r'\s+',' ',t).strip()
            if t: out.append((where,t))
    return out
def norm(s): return re.sub(r'\W+',' ',s.lower()).strip()[:60]
def scan(nlp,path):
    hits=[]; starts=set()
    for where,t in texts(path):
        doc=nlp(t)
        for s in doc.sents:
            starts.add(norm(s.text))
            toks=[x for x in s if not (x.is_punct or x.is_space)]
            if not toks: continue
            t0=toks[0]; w=t0.lower_
            if w in BLOCK and w!='there' and t0.pos_!='PRON': continue
            if w=='it' and t0.pos_!='PRON': continue
            if w not in BLOCK and w!='it': continue
            for x in toks[1:3]:
                if x.pos_ in ('VERB','AUX'):
                    hits.append(dict(where=where,opener=f'{t0.text} + {x.text}',kind='review (It)' if w=='it' else 'BLOCKED',sentence=s.text,before=t[:s.start_char][-160:])); break
                if x.pos_!='ADV': break
    return hits,starts
if __name__=='__main__':
    a=argparse.ArgumentParser(); a.add_argument('edited'); a.add_argument('--original'); a.add_argument('--out')
    a=a.parse_args(); nlp=spacy.load('en_core_web_sm')
    hits,_=scan(nlp,a.edited)
    ostarts=scan(nlp,a.original)[1] if a.original else None
    for h in hits: h['origin']='' if ostarts is None else ('original' if norm(h['sentence']) in ostarts else 'INTRODUCED')
    bad=[h for h in hits if h['kind']=='BLOCKED' and (ostarts is None or h['origin']=='INTRODUCED')]
    if a.out:
        with open(a.out,'w',encoding='utf-8-sig',newline='') as f:
            w=csv.writer(f,delimiter='\t',quoting=csv.QUOTE_ALL); w.writerow(['kind','origin','where','opener','sentence','before'])
            for h in hits: w.writerow([h['kind'],h['origin'],h['where'],h['opener'],h['sentence'],h['before']])
    print(f"{a.edited}: blocked {sum(h['kind']=='BLOCKED' for h in hits)} (introduced {len(bad) if ostarts is not None else 'n/a'}), It-openers for review {sum(h['kind']!='BLOCKED' for h in hits)}")
    for h in hits:
        if h['kind']=='BLOCKED': print(f"  BLOCKED [{h['origin'] or '-'}] {h['where']}: {h['sentence'][:100]}")
    sys.exit(1 if bad else 0)
```

## Word-file delivery audit — scripted gate (Phase 9)

**One command (28 Nov 2026).** `python -X utf8 ..\_tools\run_gates.py <delivered>.docx --original <author file> --master <edited>.md --source-md <export>.md --sheet <rows.tsv> --top "Heading 1"` runs `docx_audit`, `thv_scan`, `nocs_check` (body, tables, text boxes, footnotes, headers), `notes_scan`, `footnote_format`, `footnote_check`, `check_labels`, `sheet_quote_check`, `acr_audit_postedit` and `heading_map`, and writes `DELIVERY\GATE_REPORT.md`. Delivery needs "ALL CHECKED GATES PASS"; `tools/package_delivery.py` refuses otherwise and writes `DELIVERY\<doc>\REF<epoch>_<name>_Edited.docx` and `_CommentSheet.xlsx`. The individual steps below remain the reference for what each gate does.

The markdown passes never see part of what the client sees: text boxes,
footnote content after import, run formatting, empty paragraphs, colours,
callouts to tables and figures, source lines, list structure. These slipped
through in the VGGT job (Nov 2026) although every pass had run. So the
delivered Word file gets its own audit, with tools, a report and a gate, like
NOCS.

**Tools.** Project docs under `claude/scripts/` (copy them into the job's
`_tools` folder at Phase 0): `docx_audit.py`, `units.py` + `compare.py`,
`footnote_check.py` (needs `editor_tool.py` one folder up), `thv_scan.py`,
`spacing_cleanup.py`, `spacing_normalise.py`, `bold_cleanup.py`,
`run_format_normalise.py`, `para_ops.py`, `csv_to_docx_all.py`. If they
cannot be found, stop and ask the user; do not check by eye instead.

**At intake (Phase 0), coverage check.** Run `units.py` on the client DOCX
and compare with the editor_tool export. Text boxes (exported as one token,
never edited by the passes), multi-paragraph footnotes (`[SPECIAL]`), SmartArt,
charts and alt text must be listed before editing starts, with the plan for
each. A text box is edited as its own small manuscript and written back to
**both** copies Word keeps (mc:Choice and the VML mc:Fallback) with
`csv_to_docx_all.py` or `para_ops.py`.

**On the imported DOCX (Phase 9), in this order:**
1. **Content.** `compare.py` (original, export, master, delivered): every
   text unit of the original is in the delivered file or a logged edit.
   `footnote_check.py`: every footnote matches the master. Map footnotes
   through editor_tool's own `[^N]` map (body first, then tables), never
   Word's order.
2. **Layout clean-up.** `spacing_cleanup.py`: no empty paragraphs for
   spacing (height moved into Space Before/After), inserted runs take the
   document's run format, headings follow their style (text colour kept on
   shaded headings). `spacing_normalise.py`: uniform body spacing.
   `bold_cleanup.py`: no bold in running text (FAOSTYLE §9.2; boxes, tables,
   captions and quotations kept). `run_format_normalise.py`: no stray size,
   colour or character spacing in running text. Run each with `--dry` first
   and read the counts.
3. **Audit.** `python3 docx_audit.py <delivered>.docx --name <doc> --out
   <doc>_audit.tsv` on every delivered file. It checks: callouts for every
   table and figure (plural and range callouts count), source lines, caption
   position and numbering, alt text on pictures, list lead-ins and list
   punctuation, heading case and levels, note indicators and long notes,
   citation two-way check, reference order, letters after the year in the
   order of first citation (notes included), full references in notes
   against their list entries, compound and capital
   consistency, text colour against its background, stray run formatting,
   ToC and settings, and Appendix 2 italics (DLV-appendix2: every entry
   marked "italicized", such as et al., inter alia, in situ, ex ante, must
   be italic; every entry marked "not italicized", such as ad hoc, de facto,
   etc., i.e., status quo, must be roman; body, tables, text boxes and notes). Actions: **Apply** = fix editorially (the gate needs
   Apply 0); **Verify** = editor decision, recorded in the report;
   **Author** = one consolidated author row per pattern (for example one
   `[SOURCE-NEEDED]` row listing every element without a source line);
   **Info** = report only.
4. **Fixes.** Apply them in the Word file with `para_ops.py` (run-aware
   replace, insert and move; text boxes and both copies included; each op
   states the expected hit count and the run fails on a mismatch). Back up
   the delivered files first; deletion is often not allowed in the job
   folder. A fix that settles an existing author row changes that row to
   "for information" or to a confirmation request; never leave a row asking
   for something already done.
5. **Re-gate.** Rerun the audit, `thv_scan.py`, the NOCS gate (refresh the
   receipt in the delivery folder) and the acronym check, and diff the
   paragraph texts against the previous delivery: only the logged fixes may
   differ. Render the changed pages (LibreOffice to PDF) and look at them.
6. **Report.** `DELIVERY/DOCX_AUDIT_REPORT.md`: the fixes, the author rows,
   the kept findings with their decision, and a table of every rule the
   preflight could not check with its status (scripted clean, scripted with
   findings, checked by hand, N/A with reason, open). Open must be 0.

Rebuild the comment-sheet workbooks after any author-row change, under the
same delivery names. If a delivery file is open in Word or Excel on the
user's computer, save the new copy in the work folder and tell the user.

When the audit misses something the user then finds, add the check to
`docx_audit.py` in the same session, rerun it on all files of the job, and
update the project copy.

**Italics of Latin and foreign terms: Appendix 2 decides.** §6.4 says only
that *adopted* foreign words are roman (ad hoc, de facto, per capita).
Whether a given term counts as adopted is settled by Appendix 2 (List of
recommended words), which marks each one "italicized" or "not italicized".
"et al." is listed as "et al. italicized" (p. 78). The §12.3.1 citation
examples cannot be used as evidence either way: the markdown and text
versions of the guide have lost their italics. Before changing the italics
of any such term, check its Appendix 2 entry and the job's DECISIONS.md.
In the VGGT job (Nov 2026) a style-guide chat prompt that read §6.4 alone
advised roman "et al.", against both Appendix 2 and the job's decision 18.

## Acronyms and abbreviations — chapter-scoped (FAOSTYLE §7, OVR-01)

Correct acronym definition is one of the client's most visible checks, so it is
handled in three layers, not left to the 20-line passes. A pass in a 20-line
window cannot tell whether an acronym was already defined earlier in the
chapter.

1. **Phase 0b preflight:** the `acronym_first_use` module and the ABB regex rules
   flag, with labels:
   - first use without a definition, per chapter and per box;
   - abbreviations in headings;
   - sentences that open with an abbreviation;
   - full stops in acronyms.
2. **Phase 2 audit:** this is mandatory, not optional. It reads whole chapters
   to find missing definitions and redundant re-expansions, checks the
   abbreviations list, and checks foreign terms. Follow
   `references/acronym-foreign-check.md`, with the scope rules below.
3. **Phase 9 delivery check:** the post-edit audit on the final DOCX.

**Scope.** This overrides `references/acronym-foreign-check.md` where the two
differ.
- A chapter is the document's top body heading level. That is `#` when the
  document has several `#` headings. Otherwise it is `##`, because a single `#`
  is the title. Lower levels never reset the scope. The preflight uses the
  same rule.
- Self-standing front-matter sections (abstract, executive summary, foreword)
  are each their own scope.
- Each box is its own scope (ABB-7-010).
- Annexes and appendices published with the main text need no redefinition
  (OVR-01). Run their preflight with `--context <main>_for_ai.md`. If an annex
  is delivered or published as a stand-alone document, ask the user whether
  to treat it as its own document.
- FAO and COVID-19 are never expanded and never flagged.

**Fixes.** Starting the full edit counts as the up-front authorization the
reference file asks for. The mechanical fixes are applied in 001NM1, each
logged; editor discussion notes are never auto-applied.
- **Missing definition:** insert the expansion at the true first use in the
  scope, verbatim from one of two sources. The first is the document itself,
  including its abbreviations list. The second is `fao_termlist.json`.
- **No source:** insert `[EXPANSION NEEDED] ACRONYM` and add an author row
  `[Author to provide]`. Never construct an expansion from general knowledge.
- **Redundant re-expansion** within a scope: prune the later one.
- **Editor decisions (Verify), not mechanical:** an abbreviation used three
  times or fewer, an abbreviated two-word phrase (ABB-7-004/005), and
  FAO-internal unit abbreviations (ABB-7-012).
- **Abbreviations list** (ABB-7-021/022):
  - every abbreviation used in the text is in the list, and every list entry
    is used;
  - the list is alphabetical;
  - expansions are worded and capitalized as in the text.

  An entry that is used but missing from the list is a new paragraph. Park it
  as an INSERT row in the DOCX action sheet; never invent a label. An unused
  entry goes to the editor sheet.

**Delivery check.** Edits in Phase 4 can move a first use, for example when a
sentence is split or a definition sits in text that moved. So the Phase 9
audit must show one of two things for every scope: no first use without a
definition, or each remaining one carrying `[EXPANSION NEEDED]` with its author
row. Fix anything else in the markdown and re-import before delivery, as with
the NOCS gate.

## Author comment sheet — kept tidy while working

Author queries accumulate from Phase 0b onwards. Left alone, the AUTHOR sheet grows to 50 rows or more, which discourages the author from answering in the finalisation round. So the sheet is kept tidy throughout the edit, following the CONLING standard (fetched live; see Phase 8):

- **Tool.** Fetch `CONLING_comment_sheet_tidy.py` together with the standard:
  `curl -sSLf -o /tmp/CONLING_comment_sheet_tidy.py https://raw.githubusercontent.com/fdefoglio/language-analysis-presets/main/CONLING_comment_sheet_tidy.py`
- **When it runs:**
  - at every checkpoint (after Phases 3, 4, 5 and 7);
  - whenever the user asks to tidy the comment sheet;
  - always before the Phase 8 build.
- **Steps:**
  1. Run `tidy`. It merges duplicates and rows about the same subject, logs every merge, and lists clusters of rows that ask for the same thing about different subjects.
  2. Consolidate every listed cluster with `merge --rows …`. Write one Issue that names the pattern and one request, and list every subject with its position.
  3. Never drop a subject.
- **Report** the result to the user in one line, for example "Author sheet: 34 → 12 rows, 3 clusters consolidated".
- **Same session.** The tidy step runs in the job session (no subagents); it changes only the AUTHOR TSV and its merge log.
- **Routing.** If the tidy step stops on an editor-only category, move that row to the EDITOR sheet; it never goes to the author.
- **The aim:** one row per decision the author has to make, not one row per place in the text.

## FAOSTYLE preflight — rule register (Phase 0b)

Every rule in FAOSTYLE (CB8081EN, November 2024) is held in a machine-readable
register: 790 rules from §1–§12 and 1,070 Appendix 2 entries, each with the
guide's wording, section, check method and action. `preflight.py` runs the
register over the labelled markdown before any editing. Rules that can be
scripted are checked by the script; rules that need judgement are listed in an
agent checklist for the passes. The preflight exists so the passes start from a
complete list instead of from memory. Elemental rules such as NOCS slipped
through when they were only a line in a list.

- **Tool and data.** GitHub is the single master copy. Fetch at Phase 0:

  `FAO-prompts` is private (raw URLs return 404). Use the byte-identical copies in
  `C:\Temp\Research-LE\_tools\` (`preflight.py`, `fao_style_register.json`,
  `fao_recommended_words.json`, `extract_headings.py`), or fetch with the signed-in `gh`:

  ```
  mkdir -p /tmp/fao_preflight
  for f in register/preflight/preflight.py register/fao_style_register.json register/fao_recommended_words.json headings/extract_headings.py; do
    gh api "repos/fdefoglio/FAO-prompts/contents/$f" -H "Accept: application/vnd.github.raw" > "/tmp/fao_preflight/$(basename $f)"
  done
  ```

  If the fetch fails, use the project docs under `claude/register/` (the
  first three files) and `claude/scripts/extract_headings.py`. If neither is available, stop and ask the user. Do not skip
  the step and do not check by eye instead.
- **Folder layout.** Results live in a `PREFLIGHT` folder beside the
  manuscripts, one subfolder per document named after the `_for_ai.md` stem
  without `_for_ai`. Each subfolder holds:
  - `PREFLIGHT_findings.csv`
  - `PREFLIGHT_receipt.md`
  - `PREFLIGHT_agent_checklist.md`

  A `PREFLIGHT_SUMMARY.md` at the folder root covers the whole job. The
  script writes `<stem>_preflight_*`; rename the files to this layout when
  saving.
- **Reuse or rerun.** The preflight may already have run, for example while
  quoting. For each document:
  1. Compute the sha256 of the current `_for_ai.md`.
  2. Compare it with the `Manuscript sha256` line in that document's
     `PREFLIGHT_receipt.md`.
  3. Reuse the folder only when the checksums match and the receipt's
     register version is not older than the fetched register. Say which
     documents were reused.
  4. Otherwise, rerun the preflight. This covers a changed file, a newer
     register, a receipt without a checksum, or no folder at all. A rerun
     takes seconds; never reuse findings from a different version of the file.
- **Command.**

  ```
  python3 /tmp/fao_preflight/preflight.py <MS>_for_ai.md \
      --register /tmp/fao_preflight/fao_style_register.json \
      --words /tmp/fao_preflight/fao_recommended_words.json \
      --nocs /tmp/nocs_export.csv --nocs-script /tmp/nocs_check.py \
      --out-dir <job>/PREFLIGHT/<stem>
  ```

  For a series (a main text with annexes, or several papers sharing
  definitions), run the main text first. Run each annex with
  `--context <main>_for_ai.md`, so that abbreviations defined in the main
  text are not reported again. Exit code 2 is a setup error and stops the
  run.
- **Calibration status.** While the register header's
  `execution.apply_policy` says calibration, every finding is reported as
  **Verify**. The editor decides each one; nothing is applied blind. The
  `Rule action` column keeps the register's own action. A Verify finding the
  editor confirms against a mandatory rule is fixed editorially, never put to
  the author (OVR-11).
- **Series-wide decisions.** `PREFLIGHT_SUMMARY.md` and the consistency rows
  list choices that must be made once for all files, such as:
  - apostrophe glyph;
  - capitalization of recurring terms;
  - hyphenation pairs;
  - serial comma.

  Raise these with the user (the editor) in one message before Phase 3 and
  apply the answers uniformly. They are editor decisions, not author queries,
  unless the user routes one to the author.
- **What the preflight does not cover.** The receipt lists modules not yet
  built (reference-entry format, citation cross-reference, captions and
  numbering, list punctuation, notes in tables and boxes) and rules that need
  the DOCX (italics, run formatting). Phases 5 and 7 cover the references;
  everything else is checked on the delivered Word file by the Word-file
  delivery audit (Phase 9). **Every one of these rules gets a recorded result
  before delivery**: scripted (clean or with decided findings), checked by
  hand, or not applicable with the reason. "Covered by a later phase" is not
  a result. In the VGGT job (Nov 2026) 199 such rules were left to "later
  phases" and the client-facing files still had missing callouts, list
  lead-ins, stray formatting and invisible headings.

## Project assets and encoding check

Resolve at intake: project-supplied copies (typically the project's upload/mount
folder) are the live versions; use them over any bundled fallback. Check every text
asset for double-encoded UTF-8 (mojibake) before trusting it — count matches of
`[ÃÂ][\x80-\xBF]|â€`; non-zero means repair with `scripts/fix_encoding.py` first.
Full asset inventory, paths, the styleguide-source rule (the official markdown
styleguide replaces the PDF guide) and the conflict-precedence decisions are in
`references/project-assets.md` — read it during Phase 0.

## Pipeline

Run the phases in order. Each phase emits named markers; a checkpoint that finds
markers or artifacts missing reruns **only the missing items**, then halts if they
are still absent. Never proceed past a failed checkpoint; never present a partial
run as complete.

```
Phase 0  intake & asset verification
Phase 0a heading cleanup in the DOCX (bold pseudo-headings → Word heading
         styles), then the working export
  ↓ HEADINGS_marker                [<MS>_heading_promotions.csv, cleaned DOCX,
                                    working export with the same labels]
Phase 0b FAOSTYLE preflight (reuse PREFLIGHT/ when checksums match; else run)
         + heading architecture check + series-wide decisions raised once
  ↓ PREFLIGHT_marker               [per document: findings, receipt with matching
                                    sha256, agent checklist, heading inventory]
Phase 1  LANG-EVAL pre-edit baseline (analysis only; reuse an existing
         LANG-EVAL/ for the same files)
Phase 2  acronym & foreign-language audit (whole-chapter view; fixes applied in 001NM1)
Phase 3  fao_editor1        001NM1 → 001NM3
  ↓ checkpoint_editor1_done        [001NM1_marker, 001NM3_marker,
                                    keywords report (re-run exit 0, or exit-3
                                    parked for Phase 8),
                                    <MS>_heading_flags.tsv,
                                    <MS>_heading_suggestions.csv,
                                    <MS>_nocs_receipt.md,
                                    PREFLIGHT_dispositions.csv (no row open)]
Phase 4  fao_editor2        001NM2 → 001NM2B → 001WRR → 002ThV
  ↓ checkpoint_editor2_done        [001NM2_marker, 001NM2B_marker, 001WRR_marker, 002ThV_marker]
Phase 5  fao_citation_agent validate_and_format_citations → identify_citation_gaps
  ↓ checkpoint_citation_agent_done [FAO_citation_marker, FAO_citation_gap_marker] + 4 artifacts
Phase 6  consolidation      final text + author checklist + technical review + executive summary
Phase 7  references rectification (FAOSTYLE author-date)
Phase 8  comment sheet & author-query round
Phase 9  DOCX handoff + NOCS delivery gate (Apply 0) + post-edit
         acronym/foreign-language audit (flag list only)
Phase 10 final check, REQUIRED before delivery — JWGD single-run procedure run in a fresh Opus
         session Frans starts (findings only); job session fixes, writes the receipt; package_delivery.py refuses without it
Phase 11 retro (fresh Opus session; patch table; one PR)
Phase 12 finalization round: author answers → numbered rounds → same sheet + Status and Editor note
         → package_delivery.py --finalization → SEND zip → Gmail draft without attachment
```

Pass parameters, decision sequences, exact regexes and phase receipts are in
`references/passes.md` — read it before running Phases 3–4 and when a checkpoint
fails.

### Phase 0 — Intake

- Obtain the labeled markdown (`*_final_for_ai.md`) and — whenever the client can
  supply it — the **unedited source DOCX**; keep the DOCX untouched for the Phase 9
  import (after Phase 0a, the base is `<MS>_headings.docx`, which differs from the
  client's file only in heading styles). If only the DOCX is supplied, export the markdown with
  `editor_tool.py --export <MS>.docx` (v3.4 only: `D:\Git\conling-thesis-tools\thesis\editor_tool.py`; this repository holds no copy, and the old `scripts/editor_tool.py` was removed on 28 Nov 2026) (preserves `[N]` paragraph-index
  labels, `⟦N|…⟧` protected tokens, `[SPECIAL]` tags, `[Empty Paragraph]` placeholders and footnotes; it is
  the only export whose labels are guaranteed to match paragraph indexes on
  re-import — do not substitute another converter).
- Check the first line of a supplied labeled markdown. `<!-- editor_tool v3 export -->`
  means it is current. An older header still imports, but its `[SPECIAL]` tags also
  freeze every heading with a bookmark and every hyperlinked reference entry; if the
  source DOCX is available and editing has not started, re-export with v3 (labels
  stay identical) so far fewer edits need manual Word work.
- Read `references/project-assets.md`; locate assets; run the mojibake check; state
  which asset set is in use.
- Locate `nocs_check.py` and the NOCS export (see "NOCS country names — scripted
  gate"). If either is missing, stop and ask the user before Phase 3.
- Fetch the preflight script, the register and `extract_headings.py` (see
  "FAOSTYLE preflight"). Look for `PREFLIGHT/`, `LANG-EVAL/` and a
  `HANDOVER.md` beside the manuscripts. If a handover exists, read it first:
  it records what was already done and what was agreed.
- Run the coverage check (`units.py`, see "Word-file delivery audit") on the
  client DOCX and list text boxes, multi-paragraph footnotes and other
  content the export does not carry as editable text, with the plan for each.
- Then run Phase 0a on the client DOCX before making the working export. The
  first export is only for the heading inventory.

### Phase 0a — Heading cleanup in the DOCX (before the working export)

Authors often type a heading as bold body text instead of applying a Word
heading style. The export then shows `[N] **Text**` where it should show
`[N] ## Text`. This happened repeatedly in Parts 1 and 2, and the VGGT
Technical Guide has 20 such lines. Such a line is missing from the ToC and
from the heading hierarchy, and every later step would work on a false
structure. So it is cleaned up in the DOCX first, and the export the edit
starts from is made from the cleaned DOCX.

1. **Inventory.** Export the client DOCX with `editor_tool.py --export` and
   run `python3 /tmp/fao_preflight/extract_headings.py <MS>_for_ai.md --body`.
   It lists every `#` heading and every bold-only paragraph (level `bold?`),
   with the number of paragraphs under each.
2. **Decide which bold lines are headings.** A bold line is a heading when
   all of these hold:
   - it is a paragraph of its own;
   - it is short and has no terminal full stop;
   - body text follows it;
   - it fits the numbering or the pattern of its siblings.

   It is not a heading when it is:
   - a bold label in a box or table (BOX or CASE titles, table headers);
   - a figure or table title, or a caption;
   - an emphasized sentence ending in a full stop;
   - a bold lead-in inside a paragraph.
3. **Assign the level.** Take it from the numbering (1 → the document's
   chapter level, 1.1 → one level down) or, without numbering, from its
   position:
   - a bold line under a real heading takes the next level down;
   - bold siblings under one parent share a level;
   - a document title set in bold becomes the top level.
4. **Record** every promotion in `<MS>_heading_promotions.csv`, with the
   columns `label,current,to_replace,level,basis`. For example, the `current`
   value `[227] **Rising demand for transition minerals…**` gets the
   `to_replace` value `[227] ##### Rising demand for transition minerals…`.
   Keep the text exactly; sentence case and wording come later, in Phase 3.
5. **Confirm.** Clear cases are editor-side and need no question. Ask the
   user about the unclear ones (heading or not, or which level) in one
   message before applying. They are never author queries: the author meant
   them as headings.
6. **Apply in the DOCX.** Make the confirmed changes in a copy of the
   export, changing only the promoted lines, and import that copy into the
   client DOCX:
   `editor_tool.py --import <copy>.md <MS>.docx`. editor_tool gives each
   promoted paragraph the Word style `Heading N` and drops the direct bold;
   nothing else changes. Rename the result `<MS>_headings.docx`.
   - If the document's existing headings use custom heading styles instead
     of the built-in `Heading N`, apply the custom style to the promoted
     paragraphs in Word now, before the export.
7. **Make the working export.** Export `<MS>_headings.docx` again. The labels
   are identical to the first export, because only styles changed; verify
   this with `scripts/check_labels.py`. This export is the `_for_ai.md` the
   edit starts from.
8. **Swap the base document.** `<MS>_headings.docx` becomes the unedited
   source DOCX for the Phase 9 import, so the heading styles survive. Keep the
   client's original DOCX unchanged as the archive copy.
9. **Log the ToC.** Add a DOCX action row to update the table of contents
   field, so the new headings appear in it.

If the client supplied only the labelled markdown and no DOCX, Phase 0a cannot
change the DOCX. In that case, apply the confirmed promotions as the first edit
of 001NM1. The Phase 9 import then sets the heading styles.

Emit `HEADINGS_marker` with:
- the promotions CSV, empty if nothing needed promoting;
- the cleaned DOCX;
- the working export.

A PREFLIGHT folder made from the export before the cleanup no longer matches
its checksum, so Phase 0b reruns the preflight; that takes seconds. The Phase
1 LANG-EVAL may still be reused, because a style change does not alter the
language metrics. State this when reusing it.

### Phase 0b — FAOSTYLE preflight and heading architecture

For every document, reuse or run the preflight as set out in "FAOSTYLE
preflight — rule register". State per document whether it was reused (with
the matching checksum) or rerun.

**Series defaults.** Read `docs/FAO_series_defaults.md` (S1–S25: rulings Frans made on earlier FAO guides) and run `tools/series_defaults_check.py` on the working DOCX. Raise **one** decision row, "series defaults: confirm", with the counts; the defaults stand unless Frans overrides one, and an override is logged in the job's `DECISIONS.md` and `job_config.json`, not in the defaults file. Put to Frans only what is new or different. Topic terms (a long form, "states", a capitalised group name) are job rulings, not defaults.

Then check the heading architecture before any editing. Heading defects are
cheap to fix now and expensive later: a level change after editing has
started invalidates the ToC, the running heads and every position already
written into a sheet. Rerun `extract_headings.py --body` on the working export and judge the set,
not single headings.

Bold pseudo-headings were already fixed in the DOCX in Phase 0a, so this
inventory shows the real hierarchy. Any `bold?` line still listed was judged
not to be a heading. Check:

- **Architecture:**
  - the title is a heading;
  - levels are contiguous, with no jump such as H2 to H4 and no flat run;
  - no more than four levels (FAOSTYLE §2.2.3);
  - end-matter headings such as *References* are unnumbered (§2.1.5.1);
  - numbering is consistent with the series (check a delivered paper first;
    series precedent outranks the §2.2.3 preference).
- **Wording:**
  - no vague quantifiers such as *some*, *several* or *a number of* (§3.1);
  - sibling headings have the same grammatical shape;
  - headings are concise (§2.2.2–2.2.3): flag anything over about a dozen
    words or with a subordinate clause;
  - subtitles take a spaced en dash in an FAO product (Box 2.1);
  - no duplicate or near-duplicate headings.
- **Balance:**
  - no section is much longer than its siblings (say where the subject
    shifts);
  - no orphan headings: a heading directly followed by another, or a lone
    sub-heading;
  - no missing elements the series uses elsewhere (abstract, keywords,
    references), reported as observations.

Sentence case and the not-heading-like forms are handled in Phase 3 (the
heading-case step and `flag_headings.py`), so do not duplicate them here.

Routing follows "Heading form" below. Every finding goes to the editor
comments sheet as a `STRUCTURE` row, with a `{'current','to_replace'}`
suggestion where the fix is mechanical. Level changes are written as markdown
markers (`# Heading` → `## Heading`) and applied as styles at the DOCX stage.
Some changes alter the paper's architecture rather than its wording:
collapsing levels, renumbering sections, or splitting a long section. List
those in the editor sheet too, and ask the user whether to put them to the
author. Never make them silently, and never change body text here; a
cross-reference affected by a renumbering is logged, not edited. Labels,
`[SPECIAL]` lines and `⟦N|…⟧` tokens stay untouched.

Then raise the series-wide decisions and any architecture questions with the
user in one message. Emit `PREFLIGHT_marker` when every document has:
- a findings file;
- a receipt with a checksum that matches the current file;
- an agent checklist;
- a heading inventory with its findings parked;
- the Phase 0a heading-cleanup record.

### Phase 1 — LANG-EVAL pre-edit baseline

Analysis only — no manuscript text changes. If a `LANG-EVAL/` folder for the
same files already exists (for example from the quote) and the text is
unchanged, reuse it as the baseline and say so. The text counts as unchanged
when Phase 0b reused the preflight for every document, or when the only
change is the Phase 0a heading cleanup. Rerun only when the files changed or the user asks. The
preset definition, settings,
detectors, scoring, output files and quality gates are in
`references/lang-eval-preset.md` — follow it to produce the five baseline artifacts
(`LANG-EVAL_report.md`, `LANG-EVAL_findings.csv`, `LANG-EVAL_compliance.tsv`,
`LANG-EVAL_metrics.json`, `LANG-EVAL_metrics.csv`). Save the metrics as the baseline
for the optional post-edit delta. Emit `LANGEVAL_marker`.

**Read the exact text, never a summary (FAO27112026 D18).** A file read that comes back
headed "[Input Router] Notes" is a helper model's summary, not the text. LANG-EVAL,
the Phase 10 checker and the Phase 11 retro read exact ranges of fewer than 100 lines
(and under about 2,000 tokens), and never score, check or quote from the notes.

### Phase 2 — Acronym & foreign-language audit (mandatory)

Run the whole-chapter audit on the working export: acronym definition
(ACR-DEF-001 / OVR-01, scope as in "Acronyms and abbreviations") and
foreign-language italics and translation compliance. Defaults and the
never-invent constraint are in `references/acronym-foreign-check.md` (pre-edit
mode). Merge its acronym flags with the preflight's ABB findings into one list
per document, so each acronym spot is handled once. 001NM1 applies the
mechanical fixes and records a disposition for each. When this audit runs on
its own, outside a full edit, it stays flag-list-only until the user
authorizes the fixes.

### Phase 3 — fao_editor1 (001NM1 → 001NM3)

**How edits are applied (Phases 3–4, D46).** Edits are written, window by window, as
Python lists in `WORK\edit\edits_<range>.py` (`E = [(label, old, new, pass, rule), ...]`;
`old` occurs exactly once in that label's line), plus an optional `globals_Z.py` for
document-wide regex fixes. `tools/apply_edits.py --source <export>_for_ai.md --edits WORK\edit
--out WORK\edit\<MS>_edited.md` applies them, writes `edit_log.csv` (the comment-sheet
source) and stops on any edit that does not match once. It keeps labels identical and the
log complete; FAO27112026 applied 546 edits this way with +0.75% drift.

- **001NM1** — phrase correction and close-range repetition. CSV `original,replacement`
  plus edited text. No sentence rewriting, no synonym swaps.
- **001NM3** — verification only: genuine errors, QA checklist. Not a second editing
  pass; emits findings, no text.
- **Keywords under the abstract (FAOSTYLE):** at the end of 001NM1, after the
  heading-case step, run the locked keywords procedure (see "Keywords under
  the abstract — locked procedure"): `scripts/normalize_keywords.py --write`
  on the 001NM1 output, report reviewed. Exit 3 (no keywords under the
  abstract, or only misplaced ones) is parked for Phase 8 — do not add or
  relocate keywords in the markdown.
- **Heading form (FAOSTYLE §8.1):** after the heading-case step and the keywords
  step, run `scripts/flag_headings.py <edited>.md -o <MS>_heading_flags.tsv -s
  <MS>_heading_suggestions.csv` on the 001NM1 output. Draft the `to_replace`
  proposals, then park every flag as a `STRUCTURE` row in the editor comments
  sheet with its suggestion — the editor comments sheet only, never the author
  sheet and no separate DOCX-action flags (see "Editor action vs author
  action" and `references/heading-form.md`).
- **Preflight findings:** in each 20-line window, work through the
  `PREFLIGHT_findings.csv` rows whose labels fall in that window, and read
  the `PREFLIGHT_agent_checklist.md` rules relevant to the text. Record a
  disposition for every row in `PREFLIGHT_dispositions.csv`: the findings
  columns plus `Disposition` and `Note`. The dispositions are:
  - `Applied`: logged as a 001NM1 edit with the rule ID;
  - `Rejected`: false positive, with the reason;
  - `Deferred`: handled in a later phase, such as references in Phase 7;
  - `Author`: parked for Phase 8, only for rules whose action is Author.

  001NM3 confirms that no row is left without a disposition. A finding never
  overrides locked mode: if a fix would need rewriting, defer or route it.
- **NOCS country names (FAOSTYLE §6.3.1):** after the heading step, run
  `nocs_check.py` on the 001NM1 output (see "NOCS country names — scripted
  gate"). Fix every Apply row as a logged 001NM1 edit, decide every Verify
  row in the editor comments sheet, and keep the receipt.
- Emit `001NM1_marker`, `001NM3_marker`, the NOCS receipt, the preflight dispositions, the keywords report (re-run at exit 0,
  or the exit-3 parking note for Phase 8) and both heading artifacts
  (`<MS>_heading_flags.tsv`, `<MS>_heading_suggestions.csv` with `to_replace`
  drafted). These three scripted add-ons (keywords, headings, NOCS) are **part of the 001NM1 receipt** — a
  first-phase run is incomplete without them; pass `checkpoint_editor1_done`;
  verify label sequences identical (`scripts/check_labels.py`).

### Phase 4 — fao_editor2 (001NM2 → 001NM2B → 001WRR → 002ThV)

- **001NM2** — list sentences over 34 words. Detection only; CSV `words,sentence`,
  all quoted.
- **001NM2B** — split them, rephrasing only at the split point; reject splits that
  worsen the sentence; validate every accepted split against 002ThV (the
  weak-opener gate: no This/These/Those/There + verb at the start of either
  sentence);
  `fallback_to_no_split` for verbatim legal/policy quotations (rule 42 forbids
  altering quoted law).
- **001WRR** — lemma-based repetition scan across sentences and consecutive bullets;
  CSV `ID,Page,Section,Description,Action,Completed revised`.
- **002ThV** — blocks This/These/Those/There + verb openers and reviews "It"
  openers across the whole text (see "Weak openers — scripted gate"); targets
  18–28 words, hard cap 34. Corrected text, no change log; the scan TSV is the
  receipt.
- Emit all four markers; pass `checkpoint_editor2_done`; verify labels.

### Phase 5 — fao_citation_agent

Runs with full document context (a 20-line window produces false gaps). Tasks:
`validate_and_format_citations` then `identify_citation_gaps`. Density target
2.0–5.0 with the denominator fixed as *in-text citations ÷ body-text sentences ×
100*; publish the raw counts and per-chapter distribution; above-band density on
legal-policy analysis manuscripts is reported as a note, not an error.
Checkpoints require both markers plus four artifacts under `reports/`:
`FAO_citation_report.tsv`, `intext_citation_map.tsv`, `FAO_citation_gap_analysis.txt`,
`FAO_citation_editorial_note.tsv`. Editorial notes use the labelled TSV trail
(`[Implemented editorially]`, `[Author to provide]`, `[Author to confirm]`,
`[Flagged — no change]`) — never merge the standalone audit's flag lists into it.

### Phase 6 — Consolidation

Produce: final consolidated edited text (whole manuscript, all accepted edits —
never close a run with reports only); author action checklist with progress
tracking; technical review report (phase receipts, word-count drift, checksum
statement, label-integrity verification, conflicts hit); short executive summary.

### Phase 7 — References rectification

Rectify the References/Bibliography section to FAOSTYLE author-date style on the
edited (not source) file. Rules, entry templates, APA-residue conversions, the
label-integrity contract and the escalation-to-author-action list are in
`references/references-rectification.md` with the full rule set in
`assets/references_formatting_rules.json`. Never invent URLs, DOIs, access dates;
use placeholders and log. Verify labels before and after.

### Phase 8 — Comment sheet & author-query round

Build the comment sheet for the author from the parked actions: every `[Author to
provide]` blocker, every struck reference entry earmarked for "Further reading",
every query needing author confirmation, a missing or misplaced Keywords block
under the abstract (none there: the author supplies the keywords; only
elsewhere: the author confirms placement — the editor never invents or
relocates them; see the locked keywords procedure) — plus every author-only issue the editing
passes surfaced (unclear actors, internal contradictions, chronology errors,
near-verbatim duplication, wording only the author can settle). **Apply the
routing test to every candidate row before it enters the sheet:** author must
supply/decide/confirm → comment sheet; editor must act (Word-stage mechanics,
`[SPECIAL]` application, corrections behind `⟦N|…⟧` tokens, re-sorts, importer
artifacts) → DOCX action sheet;
mixed → split into one author row and one editor row. A final sweep verifies no
editor-addressed row remains in the author sheet.

The sheet follows the **CONLING comment-sheet standard**, which fixes the format:
quoted TSV with UTF-8 BOM; header exactly `""  "Position"  "Issue"  "Comment"`;
`Issue` as `[CATEGORY] short label` from the standard's fixed category list
(categories are never invented per job); every row carries `[ref n]` paragraph
labels while editing; at delivery the AUTHOR sheet's `Position` takes the page
number and the `[ref n]` tags come out. The standard is the single master and is
revised between jobs — fetch it live at Phase 8 start and follow the fetched text
as written:

```
curl -sSL -o /tmp/CONLING_CommentSheet_STANDARD.md https://raw.githubusercontent.com/fdefoglio/language-analysis-presets/main/CONLING_CommentSheet_STANDARD.md
curl -sSL -o /tmp/CONLING_CommentSheet_TEMPLATE.tsv https://raw.githubusercontent.com/fdefoglio/language-analysis-presets/main/CONLING_CommentSheet_TEMPLATE.tsv
```

At delivery, tidy the sheet a last time, then build the grouped author workbook. The workbook has an Overview sheet and one sheet per theme (References; Sources and evidence; Data and content; Quotations; Terms and administration), each with a Remarks column for the author:

```
python3 /tmp/CONLING_comment_sheet_tidy.py build <MS>_CommentSheet_AUTHOR.tsv -o <MS>_CommentSheet_AUTHOR.xlsx --deliver --title "<document title>"
```

Deliver the workbook, not the TSV. `--deliver` stops if a Position still lacks a page number. When the author returns it, `remarks` turns it back into one TSV for finalisation (Phase 10 or the finalisation template). A remark on a merged row applies to every position it lists; the merge log shows the original rows.

If the fetch fails, ask the user to paste the standard — never work from memory;
the summary in `references/comment-sheet.md` is a fallback memory aid, never a
substitute. The routing test, the FAO issue-scanning checklist mapped to the
standard's categories, tone rules and the build/return/finalisation workflow are
in `references/comment-sheet.md`.

### Phase 9 — DOCX handoff (editor_tool round-trip) + post-edit audit

> **Required: `fao-word-phase`.** After the import below passes its checks, run `word_round.py start` on the imported DOCX and make every later change in Word a round (`word_round.py round`). Load `fao-word-phase` now. Phase 10 runs on the last clean version.
>
> **Before Phase 10 (house rule H7, D54):** every Editor row on the live sheet is actioned in a round (or ruled) and archived with its resolution, so the **Editor tab is 0**; Word-only items (ToC, headings, credits) are Editor rows too. The **ToC is updated by the `toc` round** (`word_round.py round --step toc --allow-structure`), not by Frans pressing F9, and that round runs **last**, so the checker sees real page numbers (FAO27112026: v03 rendered 19 pages against ToC page 50).

Deliver the near-final DOCX by importing the rectified labeled markdown into the
unedited source DOCX kept since Phase 0 (`<MS>_headings.docx` when Phase 0a promoted
any headings):

```
python -X utf8 D:\Git\conling-thesis-tools\thesis\editor_tool.py --import <MS>_final_FAO_edited_refs_rectified.md <MS>.docx
```

The tool maps `[N]` labels to paragraph indexes and patches only changed
paragraphs (unchanged paragraphs stay byte-for-byte; in changed ones, unchanged
words keep their run formatting; heading styles survive). It applies markdown
bold/italic/strikethrough, keeps fields, citations, links, bookmarks and images
live, round-trips footnotes, and writes `<MS>_v1.docx` — it never overwrites. Rules:

- The import source is the rectified **labeled** file. Never hand off a
  label-stripped or freshly generated (e.g. pandoc-converted) DOCX: the round-trip
  exists precisely to retain the client's original formatting.
- Import with editor_tool v3 or later. A v3 export imported by an older copy
  writes the `⟦N|…⟧` tokens into the DOCX as literal text.
- `[SPECIAL]` paragraphs are **skipped on import**: edits under a `[SPECIAL]`
  label do not reach the DOCX. In v3 exports the tag marks only entries of a field
  that spans several paragraphs — table of contents, lists of tables/figures, a
  bibliography generated by Zotero/EndNote/Mendeley — and multi-paragraph
  footnotes. Hyperlinked reference entries are not `[SPECIAL]` in v3 and import
  normally.
- Read the import report. Every line under "need attention in Word" is a
  paragraph or footnote the importer left unchanged. If the cause is a token lost
  or duplicated in the markdown, restore the token and re-import into the unedited
  source DOCX; if not (an edited TOC entry, a multi-paragraph footnote), it becomes
  a DOCX action sheet row. "link target updated" lines are informational.
- Skipped `[SPECIAL]` edits, reported paragraphs and any other content the
  round-trip cannot carry (parked insertions, confirmed deletions) go into the
  **DOCX action sheet**
  (`<MS>_docx_action_sheet.tsv`, the editor's own worklist, separate from the
  author comment sheet; spec in `references/docx-action-sheet.md`). Note the
  action count in the technical review report and surface the sheet in the
  executive summary.
- If the labeled markdown was not produced by `editor_tool.py --export`, do not
  import — labels would not match paragraph indexes.
- Verify after import: paragraph count matches the label count; spot-check one
  edited body paragraph, one edited paragraph containing a token (the citation or
  cross-reference is still a live field in Word), one rectified reference entry
  (bold authors, italic title; if it has a URL, the link opens the new URL) and,
  if the export had any, one `[SPECIAL]` paragraph (unchanged).

Then run the NOCS delivery gate on the imported DOCX (`nocs_check.py <MS>_v1.docx
--nocs <export>.csv --gate`). Apply rows that remain are importer losses or new
text: fix them in the markdown and re-import, or log them as DOCX action rows. Do
not deliver until the gate shows Apply 0.

This is the **NOCS delivery gate**. It is the last check before any file
leaves the editor, in Phase 9 and in every later round:
- run it on the exact file being delivered;
- settle every remaining Verify row, or list it in the editor sheet;
- save `<stem>_nocs_receipt.md` with the delivery files, as proof that the
  check ran on the delivered version.

Then run the weak-opener delivery check on the same file (`thv_scan.py
<delivered>.docx --original <client original>.docx`): blocked openers 0, "It"
openers reviewed. See "Weak openers — scripted gate".

Then run the Word-file delivery audit on the same file (content and
footnote check, layout clean-up, `docx_audit.py`, fixes, re-gate, report).
See "Word-file delivery audit — scripted gate". Do not deliver until it shows
Apply 0 and no open rule.

Optionally, re-export the imported DOCX with `editor_tool.py --export` and rerun
the preflight on it. Findings that were `Applied` earlier and reappear are
importer losses: fix them and re-import. Report the before and after counts in
the technical review report.

Then run the post-edit acronym/foreign-language audit on the imported DOCX (see
`references/acronym-foreign-check.md`, post-edit mode). It is also the acronym
delivery check described in "Acronyms and abbreviations". Every first use
without a definition must either carry `[EXPANSION NEEDED]` with its author
row, or be fixed in the markdown and re-imported before delivery. Report the
other findings as a flag list.

**Tracked-changes review copy (end of Phase 9; FAO27112026, 1 Dec 2026).** After the last Word round, make a Word compare of version 0 (`WORK\REF<epoch>_<short>.docx`) against the delivered version, so Frans can review every change in Word:
`powershell -NoProfile -File ..\_tools\word_compare.ps1 -Original WORK\REF<epoch>_<short>.docx -Revised WORK\WORD\vNN.docx -Out DELIVERY\REVIEW_TRACKED\<short>_TRACKED_v0_vs_vNN.docx`
- Word level, text only, author "Editor". It takes about a minute. Check the output: `testzip` clean, `w:ins`/`w:del` counts in `word/document.xml` and `footnotes.xml`, and the revision count the script prints. Report those to Frans; it is a review copy only, never the delivery file.
- The script sets Word to no repagination, Draft view and markup hidden before saving. Without these the save stalled for 2 hours on the FAO27112026 file (1,679 revisions, text boxes, 9 tables) although the compare itself took 17 s. Do not remove them. Run it with `run_in_background` and a 10-minute limit; if the file is not written by then, stop only the Word process the script started (never `Stop-Process` by name) and tell Frans.
- Redo it after any later Word round (Phase 10 fixes), so the copy always matches the delivered file.
- Use `-Unwrap` when the coverage check found text boxes: both inputs are unwrapped into ordinary paragraphs (`unwrap_textboxes.py`, temp copies) before the compare, or a guide with text boxes compares badly (VGGT D106).
- It is a review copy by default. When Frans asks, it also goes to the client, named `REF<epoch>_<original name>_Tracked.docx`, and the request is logged in `DECISIONS.md` (VGGT D35, FAO27112026 D60: two jobs out of two sent one). It must compare version 0 with the exact delivered file: `word_compare.ps1` writes `<Out>.json` with the sha256 of both inputs and the revision count, and `package_delivery.py --tracked <file>` refuses unless its Revised hash is the `--edited` file's. The packager also moves older `*_Tracked.docx` / `*_track_changes.docx` in `DELIVERY\<doc>\` to `backup\` (VGGT D118: the 11 Nov copies were left in DELIVERY, stale).

### Phase 10 — Final check (required before delivery; decision 29, 28 Nov 2026)

The JWGD single-run procedure is the last gate of every document: pronoun and heading
scan, two-direction citation cross-reference audit, foreign terms, abbreviations,
tables and figures, spelling, NOCS country names, comment-sheet triage and the
import-ready editor change lists. It was optional and depended on Frans remembering
to run it. It is now part of delivery: **no document is called ready, final or sent
until it has a final-check receipt for the exact delivered file.**

**It runs in a fresh Opus session that Frans starts, one per document** (a reader that
did not do the edit; the VGGT independent check found 71 findings, decisions 83–92). That
session writes findings only. The job session prepares the prompt, fixes what it reports
and writes the receipt. No subagents (decisions 42, 47, 57a).

1. Finish Phase 9 first: `run_gates.py` reports "ALL CHECKED GATES PASS", the `toc` round
   was the last round, and the live sheet's Editor tab is 0 (H7).
2. Fill the procedure's placeholders from the job (REF, document code, labelled
   markdown, the DOCX, the live comment-sheet rows, output folder):
   `python -X utf8 ..\_tools\fill_final_check.py --docx <delivered>.docx --md <export>.md --sheet <rows.tsv> --ref <REF> --code <doc> --out WORK\final_check_<doc>`.
   The procedure text is the single master `FAO_single_run_manuscript_procedure_JWGD.md`
   in the repository root; `sync_from_github.py` keeps a local copy in `references\final-check-jwgd.md`.
   Do not copy or reimplement its rules here, and never run it from memory.
3. Give Frans the filled prompt's path for the fresh session; it writes its deliverables to the output folder.
4. Fix what it reports as Editor (in the markdown, re-import, re-run the gates) and log
   Author items on the live sheet. Repeat from step 1 until no Editor item is open.
5. Export the Editor tab of the live sheet (it must be empty) and write the receipt to the
   build folder: `python -X utf8 ..\_tools\final_check_receipt.py write --docx <delivered>.docx --doc <doc> --editor-tsv WORK\<job>_CommentSheet_EDITOR.tsv --author <n> --out WORK\delivery_build\FINAL_CHECK_RECEIPT.md`.
   It refuses, writing nothing, while the Editor tab has a row (H7). It records the sha256 of
   the delivered file; changing the file afterwards voids it.
6. `package_delivery.py --final-check WORK\delivery_build\FINAL_CHECK_RECEIPT.md` verifies the
   receipt against the file, refuses to package without it, and copies it into `DELIVERY\<doc>\`
   (a receipt already in place is left as it is).

Whatever the procedure says, run the NOCS gate on the final DOCX (see "NOCS country
names — scripted gate"). If the procedure file is missing, run `sync_from_github.py`;
if that fails, ask the user to paste it. Never edit the manuscript outside the
procedure's own rules. `--skip-final-check "<reason>"` exists for a document that has no
labelled export (for example a translation); it is printed in the delivery folder and
logged in `DECISIONS.md`, and Frans is told.

A finalization round limited to author answers uses `package_delivery.py --finalization "<reason>"`
(Phase 12); a round that changes anything else runs Phase 10 again. `--finalization` needs the gate
report of exactly the delivered version, CLEAN through the logged exceptions, and writes
`FINALIZATION_RECEIPT.md` from `word_round.py diff v00 vNN` in place of a full JWGD run. It moves the
previous delivery files to `backup\<date>_before_final_delivery\<doc>\` itself, keeps their REF epoch,
and builds the SEND zip (VGGT D118, D120: DELIVERY was replaced by hand twice without a receipt).

### Phase 11 — Retro: carry what this job taught into the skills (decision 36, 28 Nov 2026)

Rulings that live only in `DECISIONS.md` are lost to the next job: the skill never sees them, and Frans then pays for the same fixes again. Nothing runs in the background; this phase and the two rules below are the whole mechanism.

**Rule A, tag every ruling when it is made.** Each row in `DECISIONS.md` carries a scope: `job` (this report only), `house` (all FAO reports; the client guide does not override it) or `skill` (a skill, tool, template or register must change). The model decides the tag when Frans rules, not at the end. Every `skill` row is also appended at once to `SKILL_CANDIDATES.md` in the job folder: date, decision number, what happened, the file to change (skill, tool or register) and the exact rule or code to add. The Settled table has a Scope column (`job` / `house` / `skill`; template `docs/job_template/DECISIONS.md`). Every item number gets its own row with the ruling in words; "accepted" alone is not a record (VGGT: 0 of 122 rows tagged; items 45, 49 and 70–74 had no row; rows 46–47 said only "accepted").

**Rule B, repeated fixes count.** A fix type asked for three or more times (the same kind of bold, box, caption, cross-reference or spacing fix, in Word rounds or in the markdown) is a `skill` candidate even if Frans never called it general. `fao-word-phase` logs these as it goes.

**Phase 11 itself, after the Phase 10 receipt and before the job is called closed:**

1. Frans starts a fresh Opus session (not the one that did the edit; no subagents). It reads exact ranges, never "[Input Router] Notes" summaries. Give it `DECISIONS.md`, `PLAN.md` §7, `WORD_VERSIONS.md`, the `vNN_ops_log.tsv` files, the comment-sheet rows (author, editor, archive), `SKILL_CANDIDATES.md` and the current text of `fao-manuscript-editing`, `fao-pre-export-cleanup`, `fao-word-phase`, `tools/` and the style register.
2. It reads for: every `job` or untagged ruling that is really `house` or `skill`; every fix that took more than one round or more than one attempt (and why); every check Frans found by eye that no script or skill rule catches; every rule in the skills that this job contradicted or that stayed unused.
3. It returns one numbered table: `# | Scope | What happened (one line, with the decision or version number) | File to change | Exact patch (rule text or code outline)`. At most one row per patch. It changes no file.
4. Claude shows that table to Frans in the reply format of `CLAUDE.md` (status line, table, answer by number). Nothing is applied without his answer.
5. Approved patches go into the skills, tools and templates in one branch and one pull request against `main`; after the merge, `sync_from_github.py --apply`. Record the numbers and the PR in `DECISIONS.md`; rows not approved stay in `SKILL_CANDIDATES.md` marked "declined" with the date.
6. The handover says "Retro (Phase 11): not run / done, PR <n>". A job is not called closed while it says "not run".

### Phase 12 — Finalization round: author answers (VGGT D116–118, D120–122, 3–4 Dec 2026)

When the author returns the comment sheet after delivery, the answers are applied as Word rounds and the same sheet goes back with what was done. There is no second question round, and open points are reported on the sheet (memory `fao-finalization-delivery`), with one exception: when the client answers only in part, a second set of questions may go out, limited to the unanswered points and to points the answers themselves raise (FAO27112026 au022–au024).

**Interim version** (FAO27112026 D74). When Frans rules that the client gets the text before the final check, send the current version as an interim one:
- only on his ruling for this document, logged in `DECISIONS.md` with its date and version number;
- the version's gate report is clean;
- a copy goes to `DELIVERY\INTERIM_<date>\`, and its name ends in `_Interim_<date>.docx`, never `_Edited`;
- the email says it is not the final version and what is still to come;
- no `FINAL_CHECK_RECEIPT.md` and no `package_delivery.py`: Phase 10 and the receipt remain required for the final version.

1. Save the returned workbooks in `WORK\AUTHOR_RESPONSES_<date>\`; check that no question text changed (the first four columns must equal the sheet that was sent; `finalize_sheet.py` checks this again in step 4).
2. Triage in `TRIAGE.md`: A, apply as given; B, needs a ruling. Put the B items to Frans as one decision table.
3. Per document, `word_round.py start` on the current DELIVERY file (= `v00`) in `ROUNDS\<DOC>\`, with the gate inputs filled (`fao-word-phase` rule 5; `sheet` = the returned sheet's TSV export; `master`/`source_md` = `"n/a: Word edits after delivery"` where there is no markdown). Apply the answers as rounds (catalogue rows "Author answer in the text / in a footnote", "New reference entry"); the toc round runs last where there is a ToC (`fao-word-phase` rule 6b).
4. Fill the same sheet's Status and Editor note: write `WORK\<doc>_status.tsv` (ID, Status, Editor note) while applying, then `finalize_sheet.py --returned <returned>.xlsx --sent <sheet as sent>.xlsx --notes WORK\<doc>_status.tsv --out WORK\delivery_build\<name>_CommentSheet.xlsx` (`--no-answer` for a sheet returned blank). Status and notes follow `references/comment-sheet.md` "Build, return and finalisation".
5. `package_delivery.py --finalization "<reason>" --gate <vNN>_GATE_REPORT.md --zip <name>_FINALIZED_<date>.zip …` per document: it backs up the previous DELIVERY files, replaces them, writes `FINALIZATION_RECEIPT.md` and adds the files to `DELIVERY\SEND_<date>\` (Phase 10, last paragraph). Add `--tracked` only when Frans asks for the tracked copy.
6. The zip is the same for every document of the delivery (give the same `--zip`).
7. Check every note, table, figure and section number in the email against the attached file; where the client's own table uses old numbers, give both ("note 11, your note 13"). Write a Gmail draft in the thread without an attachment; Frans attaches the files and sends (house rule H9). Claude never sends.

On a later author round, repeat these steps, and re-read every Editor note of the documents touched for reasons that are now stale (VGGT: the S4 note was trimmed on 4 Dec).

## Editor action vs author action

**Fix editorially, do not report:** spelling variants, en-dash type and spacing,
`Fig.` → `Figure`, caption punctuation, `%` → `percent` in running text, thousands
separators, unit spacing, acronym redefinition at chapter starts, NOCS country
names (scripted; see the NOCS gate, and never an author choice), close-range repetition, reference-list formatting and ordering,
year-suffix normalization, whitespace, the **keywords under the abstract —
alphabetical order, lower case except proper nouns** (scripted; see the locked
keywords procedure),
**headings and subheadings to sentence case
(FAOSTYLE §8.1)** — capitals only for the initial letter of the heading and any
proper names, with the first word after a colon also capitalized; retain published
capitalization when a heading is based on a conference, workshop, government
programme, project or journal name, and for defined proper terms used in the
manuscript (e.g. a capitalized programme role carrying an acronym). This applies
to every heading level, at every stage of the chain — if intake headings are in
Title Case, normalize them in 001NM1 so all downstream files and the DOCX
round-trip carry sentence-case headings.

**Flag — editor sheet, never the author sheet:** headings that do not look like
headings. FAOSTYLE headings are noun phrases; `scripts/flag_headings.py` (end of
001NM1, after the heading-case step) flags question forms ("7. How do we apply
FPIC under LMPL?"), first/second-person forms ("Our conclusions"), meta-discourse
("9. Next, we outline…"), rhetorical colon subtitles ("Introducing the LMPL: What
it is and why it matters"), acronym-expansion bloat ("Free, Prior and Informed
Consent (FPIC) – Procedure under…") and style misapplications (caption-like
headings, empty heading-styled paragraphs). Every flag goes **only** to the
editor comments sheet (CONLING EDITOR sheet, `STRUCTURE` rows) — never the
author sheet, and not as separate flags in the DOCX action sheet. With each
flag the editor receives resolution suggestions as a CSV of exactly
`{'current','to_replace'}` (`scripts/flag_headings.py -s <MS>_heading_suggestions.csv`;
`to_replace` may carry a style directive, e.g. "Normal, centred (caption): …",
and reruns preserve filled values). The editor applies an accepted reword as a
text edit under the same label (label integrity untouched); when an accepted
suggestion includes a style/level change, that change is applied and tracked at
the DOCX stage through the normal action-sheet flow — as application, not as an
additional flag. The full taxonomy, worked resolutions from proven runs and
the manual checks the script cannot make are in `references/heading-form.md`.
Heading phrasing is editor-side in this pipeline: the routing test must not
bounce it to the author. Heading *case*, by contrast, is auto-fixed editorially
in 001NM1 and never flagged.

**Mandatory rules are never author choices.** NOCS country names, -ize spelling,
"percent" in running text, sentence-case headings and every other rule FAOSTYLE
states as mandatory (OVR-11 in the rule register) are applied by the editor.
Never ask the author which form to use. An author reply such as "Laos is fine"
does not override the rule: keep the FAOSTYLE form and label it
`[Implemented editorially]` with the rule number.

Editorial notes use these labels, in the Phase 5 note trail and wherever an
author reply is answered:

| Label | Meaning |
|---|---|
| `[Implemented editorially]` | Fixed in place; no author action |
| `[Author to provide]` | Blocking; the author must supply content |
| `[Author to confirm]` | Non-blocking query where the edit assumed intent |
| `[Flagged — no change]` | Detected and deliberately left; reason recorded |

**Report — publication-blocking:** missing citations for legal, statistical,
scientific and event claims; sources cited in text with no reference entry;
keywords missing under the abstract or misplaced (author to supply or confirm
placement; never invented or relocated editorially);
undocumented government decrees or international-organization decisions;
unattributed stakeholder claims; sentences that cannot be split without a meaning
judgement only the author can make; factual inconsistencies; missing permissions or
credit lines for third-party material.

## Deliverables

Produce all of these unless the user narrows the scope: the LANG-EVAL baseline
artifacts; pass CSVs (001NM1, 001NM2, 001WRR); citation report, in-text map, gap
analysis, editorial note TSV; PREFLIGHT folder (findings, receipt, agent checklist) and
`PREFLIGHT_dispositions.csv`; `<MS>_heading_promotions.csv`; NOCS findings and receipts (001NM1 and delivery gate);
final consolidated edited text; rectified references;
author action checklist; author comment sheet (CONLING format); DOCX action sheet; technical review report; executive summary;
final DOCX. Item "final consolidated edited text" is the one people actually need.

## Run checklist

- [ ] Assets located; stated whether project or bundled copies are in use; mojibake check passed
- [ ] Locked mode acknowledged; label integrity verified before every delivery
- [ ] HANDOVER.md read if present; preflight script and register fetched (or project copies used, stated)
- [ ] Phase 0a: bold pseudo-headings found (`extract_headings.py`), promotions confirmed and recorded, applied in the DOCX through editor_tool; working export made from `<MS>_headings.docx` with identical labels; `<MS>_headings.docx` set as the Phase 9 base; ToC update logged
- [ ] Phase 0b: preflight reused (checksum matches, stated per document) or rerun; annexes run with the main text as `--context`; heading architecture checked and parked in the EDITOR sheet; series-wide decisions settled with the user once
- [ ] Model checked at session start (Opus, High effort); passes run in sequence in one session, no subagents
- [ ] Phase 1 complete, five baseline artifacts written (or the existing LANG-EVAL reused for unchanged files, stated)
- [ ] Phase 3 complete, both markers emitted; checkpoint 1 passed
- [ ] Acronyms: Phase 2 audit run (whole chapters, scope per "Acronyms and abbreviations"); missing definitions inserted verbatim from the document or `fao_termlist.json`, or `[EXPANSION NEEDED]` with an author row; redundant re-expansions pruned; abbreviations list checked in both directions; FAO and COVID-19 left alone
- [ ] Every preflight finding has a disposition (Applied / Rejected / Deferred / Author) in `PREFLIGHT_dispositions.csv`; agent checklist read; confirmed mandatory findings fixed editorially, never put to the author
- [ ] Keywords under the abstract normalized per the locked procedure (`normalize_keywords.py` report reviewed, sort/case/duplicate/uncertain items resolved) — or none/misplaced there and its Phase 8 comment-sheet row asks the author to supply or confirm them
- [ ] Heading form checked (`flag_headings.py` + `to_replace` suggestions drafted); all flags with `{'current','to_replace'}` suggestions parked as `STRUCTURE` rows in the EDITOR sheet only — author sheet and separate DOCX-action flags both empty; manual checks (levels, renumbering, figure-adjacent headings) done per `references/heading-form.md`
- [ ] NOCS check run with the official export (`nocs_check.py`); Apply rows fixed in 001NM1; Verify rows decided in the editor sheet; receipt filed — or the run stopped because the script or data was missing
- [ ] Phase 4 complete, four markers emitted; every 001NM2B split validated against 002ThV; checkpoint 2 passed
- [ ] Weak openers: no This/These/Those/There + verb opener in the delivered file (`thv_scan.py` against the client original, exit 0, TSV kept); every "It" opener reviewed (unclear referent named, expletive frame removed, quotations left)
- [ ] Phase 5 complete, both markers and all four artifacts; density denominator stated; checkpoint 3 passed
- [ ] Word-count drift ≤ 8 percent; checksum clean outside logged edits
- [ ] Phase 6: final text, checklist, technical review, executive summary delivered
- [ ] Phase 7: rectification done under the label-integrity contract; report written
- [ ] Author sheet tidied at every checkpoint (`tidy`, clusters consolidated with `merge`, merge log kept; before and after counts reported)
- [ ] Phase 8: comment sheet produced with the routing test applied row by row (no editor-addressed rows remain); delivered as the grouped workbook (`build --deliver`); CONLING standard fetched and followed (quoted TSV + BOM, fixed header, standard categories only, `[ref n]` labels, delivery page-number conversion); merged with author responses when returned
- [ ] Phase 9: DOCX produced by editor_tool round-trip import into the unedited source DOCX; import verification done; NOCS delivery gate passed on the exact delivered file (Apply 0, receipt saved with the delivery files); acronym delivery check clean (no undefined first use without `[EXPANSION NEEDED]` and an author row); [SPECIAL]-skipped edits and importer-reported paragraphs listed in the DOCX action sheet; post-edit audit flag list produced
- [ ] Coverage check at intake: text boxes, multi-paragraph footnotes and other non-exported content listed with a plan; text boxes edited and written back to both copies
- [ ] Word-file delivery audit on every delivered file: content and footnote check clean; no empty spacing paragraphs, bold or stray run formatting in running text; `docx_audit.py` Apply 0; every preflight "module not built" or DOCX-only rule has a recorded result (open 0); author rows consolidated and stale rows updated; workbooks rebuilt; re-gated; changed pages looked at; `DOCX_AUDIT_REPORT.md` written
- [ ] Phase 10 final check run in a fresh Opus session Frans started (JWGD procedure) on the exact delivered file, after the `toc` round and with the Editor tab at 0; `FINAL_CHECK_RECEIPT.md` written and verified by `package_delivery.py --final-check`; no document called ready, final or sent before this (an interim version on Frans's ruling: Phase 12)
- [ ] Phase 11 retro run (fresh Opus session started by Frans): every `skill` and `house` ruling and every fix repeated three times or more is in the table Frans answered; approved patches merged to `main` and synced; handover says "Retro: done, PR <n>"
- [ ] Conflicts hit during the run noted in the technical review report
- [ ] Editorial notes labelled; blockers separated from editorial fixes; no mandatory rule offered to the author as a choice

If a checkpoint fails twice, halt and report which markers or artifacts are
missing. A partial run presented as complete is worse than a stalled one: the
manuscript then carries the appearance of QA without the substance.