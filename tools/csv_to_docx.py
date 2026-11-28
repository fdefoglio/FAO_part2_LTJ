#!/usr/bin/env python3
"""
csv_to_docx_v2.py - Apply current,to_replace CSV edits to DOCX - IMPROVED FOR ITALICS

For the thesis workflow: CSV has header current,to_replace

This v2 improves handling of italics/bold when "current" spans formatted runs.

What happens with italics in v1 (old csv_to_docx.py):
------------------------------------------------------
- Paragraphs in DOCX are stored as runs, each run has formatting (italic, bold, etc.)
- Example: "Smith, J. 2020. *Water in dry regions*" might be:
  Run0: "Smith, J. 2020. " (normal)
  Run1: "Water in dry regions" (italic=True)
- If current = "Smith, J. 2020. Water" and it spans Run0+Run1,
  old code kept only Run0's formatting (normal) for replacement -> italic lost
- If current is fully inside one italic run, replacement stays italic (good)
- If current spans mixed formatting, old code flattened to first run's formatting

What v2 does:
----------------
- Detects if ANY run in matched range is italic/bold/underline
- Replacement inherits combined formatting: if any part was italic, replacement is italic
- Preserves first run's font name, size, color
- Also handles case where current is across many runs (common in references)

Usage:
    python csv_to_docx.py --csv edits.csv --docx input.docx --output output.docx
    python csv_to_docx.py --csv edits.csv --docx input.docx --output output.docx --verify --keep-italics

Examples:
---------
"(Brown & Green, 2022; Smith, 2020)","(Smith, 2020)"
- A citation list in running text, not italic: the replacement stays roman.

"Smith, J. 2020a. Water in dry regions","Smith, J. 2020. Water in dry regions"
- In a reference list the title is often italic; if current reaches into the italic
  title, v2 keeps the replacement italic (v1 lost it when the first run was roman).

Options:
  --keep-italics: force replacement to keep italic if any matched run was italic (default True)
  --keep-bold: same for bold
  --markup: italics are written explicitly in to_replace with *asterisks* (see below)

Markup mode (--markup, added 5 Nov 2026):
-----------------------------------------
Without --markup the script behaves exactly as v2 above. With --markup, every row sets
the italics itself: text between *...* in to_replace becomes italic, everything else
roman (a row without asterisks makes the replaced text roman). **...** marks bold and
***...*** bold italic; when a row uses **, its bold is set explicitly too (text outside
** becomes not bold); otherwise bold is kept from the first matched run. Font, size and
colour always come from the first matched run. "current" is matched as plain text (any asterisks in it are ignored), so a row can
add italics, remove them, or move them, e.g.
    "Smith, J. 2020. Water in dry regions. Journal of Irrigation, 12:103",
    "Smith, J. 2020. Water in dry regions. *Journal of Irrigation*, 12:103"
Use --markup only with a CSV written for it. In markup mode the match is
made on the paragraph's own runs, so text inside a hyperlink cannot be matched: such a
row is reported as NOT FOUND and must be done by hand.

Matching rule (both modes, 9 Nov 2026):
---------------------------------------
A paragraph is edited when "current" occurs exactly once in the joined text of its runs,
however Word has split it into runs. A row may apply in several paragraphs (once in each).
A paragraph in which "current" occurs more than once is refused and reported (REFUSED):
widen "current" with neighbouring words. Text found only inside a hyperlink is reported
as NOT FOUND (do it by hand). --verify still reports how often "current" occurs in the
whole document (NOT FOUND / MULTI FOUND) before the row is applied.
"""

import argparse
import copy
import csv
import sys
import re
from pathlib import Path

# Fix for Windows console encoding issues with Turkish/special characters
# This prevents UnicodeEncodeError when printing characters like ı (U+0131)
try:
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')
except AttributeError:
    # For older Python versions
    import io
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')

try:
    from docx import Document
except ImportError:
    print("python-docx not installed. Install with: pip install python-docx")
    sys.exit(1)

def load_csv(csv_path):
    rows = []
    with open(csv_path, 'r', encoding='utf-8-sig', newline='') as f:
        reader = csv.DictReader(f)
        if 'current' not in reader.fieldnames or 'to_replace' not in reader.fieldnames:
            raise ValueError(f"CSV must have header current,to_replace. Found: {reader.fieldnames}")
        for i, row in enumerate(reader, start=2):
            current = row.get('current', '')
            to_replace = row.get('to_replace', '')
            if current == '' and to_replace == '':
                continue
            if to_replace == '':
                print(f"WARNING line {i}: to_replace empty - skipping", file=sys.stderr)
                continue
            rows.append((current, to_replace, i))
    return rows

def replace_in_paragraph_v2(paragraph, current, to_replace, keep_italics=True, keep_bold=True):
    # match on the paragraph's own runs (paragraph.text also holds hyperlink text, whose runs are not
    # in paragraph.runs, so its offsets would not line up with the run map below)
    full_text = ''.join(run.text for run in paragraph.runs)
    if full_text.count(current) != 1:
        return False

    idx = full_text.find(current)
    if idx == -1:
        return False

    # Build run map
    run_texts = [run.text for run in paragraph.runs]
    cum_len = 0
    run_map = []
    for r_idx, r_text in enumerate(run_texts):
        start = cum_len
        end = cum_len + len(r_text)
        run_map.append((r_idx, start, end))
        cum_len = end

    match_start = idx
    match_end = idx + len(current)

    start_run_idx = None
    end_run_idx = None
    for r_idx, s, e in run_map:
        if s <= match_start < e and start_run_idx is None:
            start_run_idx = r_idx
        if s < match_end <= e:
            end_run_idx = r_idx
            break
        if s <= match_end - 1 < e:
            end_run_idx = r_idx

    if start_run_idx is None or end_run_idx is None:
        # Fallback rebuild
        if paragraph.runs:
            first_run = paragraph.runs[0]
            for run in paragraph.runs[1:]:
                run.text = ""
            first_run.text = full_text.replace(current, to_replace, 1)
        else:
            paragraph.text = full_text.replace(current, to_replace, 1)
        return True

    # Collect formatting from matched runs
    matched_runs = paragraph.runs[start_run_idx:end_run_idx+1]
    has_italic = any(run.italic for run in matched_runs)
    has_bold = any(run.bold for run in matched_runs)
    has_underline = any(run.underline for run in matched_runs)

    # Offsets
    start_run = paragraph.runs[start_run_idx]
    end_run = paragraph.runs[end_run_idx]
    start_offset = match_start - run_map[start_run_idx][1]
    end_offset = match_end - run_map[end_run_idx][1]

    # Build new start run text
    new_start_text = start_run.text[:start_offset] + to_replace
    if start_run_idx == end_run_idx:
        new_start_text += start_run.text[end_offset:]
        start_run.text = new_start_text
        # Preserve formatting: if any run in range had italic and keep_italics, keep it
        if keep_italics and has_italic:
            start_run.italic = True
        if keep_bold and has_bold:
            start_run.bold = True
    else:
        start_run.text = new_start_text
        # Apply combined formatting to replacement run
        if keep_italics and has_italic:
            start_run.italic = True
        if keep_bold and has_bold:
            start_run.bold = True
        if has_underline:
            start_run.underline = True

        # Clear middle runs
        for r_i in range(start_run_idx + 1, end_run_idx):
            paragraph.runs[r_i].text = ""
        # End run gets text after match
        end_run.text = end_run.text[end_offset:]

    return True

def parse_markup(text):
    """Split 'a *b* **c** ***d***' into [(text, italic, bold), ...].

    ** toggles bold, * toggles italic; *** is both."""
    segs, italic, bold = [], False, False
    for tok in re.split(r'(\*\*\*|\*\*|\*)', text):
        if tok == '***':
            italic, bold = not italic, not bold
        elif tok == '**':
            bold = not bold
        elif tok == '*':
            italic = not italic
        elif tok:
            segs.append((tok, italic, bold))
    return segs


def replace_in_paragraph_markup(paragraph, current, to_replace):
    """Replace plain-text `current` with `to_replace`, whose *...* parts are set in italics."""
    from docx.text.run import Run
    current = current.replace('*', '')
    runs = paragraph.runs
    run_text = ''.join(r.text for r in runs)
    if run_text.count(current) != 1:
        return False
    match_start = run_text.find(current)
    match_end = match_start + len(current)

    spans, pos = [], 0
    for r in runs:
        spans.append((pos, pos + len(r.text)))
        pos += len(r.text)
    si = next(i for i, (s, e) in enumerate(spans) if s <= match_start < e)
    ei = next(i for i, (s, e) in enumerate(spans) if s < match_end <= e)

    start_run, end_run = runs[si], runs[ei]
    template = copy.deepcopy(start_run._r)          # formatting of the first matched run
    suffix_template = copy.deepcopy(end_run._r)     # formatting of the text after the match
    prefix = start_run.text[:match_start - spans[si][0]]
    suffix = end_run.text[match_end - spans[ei][0]:]

    # remove the matched runs, keep the prefix in the first one
    for r in runs[si + 1:ei + 1]:
        r._r.getparent().remove(r._r)
    start_run.text = prefix
    anchor = start_run._r

    explicit_bold = '**' in to_replace
    for text, italic, bold in parse_markup(to_replace):
        new_r = copy.deepcopy(template)
        run = Run(new_r, paragraph)
        run.text = text
        run.italic = True if italic else None
        if explicit_bold:
            run.bold = True if bold else None
        anchor.addnext(new_r)
        anchor = new_r
    if suffix:
        new_r = copy.deepcopy(suffix_template)
        run = Run(new_r, paragraph)
        run.text = suffix
        anchor.addnext(new_r)
    if not prefix:
        start_run._r.getparent().remove(start_run._r)
    return True


def _replace(paragraph, current, to_replace, keep_italics, keep_bold, markup):
    if markup:
        return replace_in_paragraph_markup(paragraph, current, to_replace)
    return replace_in_paragraph_v2(paragraph, current, to_replace, keep_italics=keep_italics, keep_bold=keep_bold)


def all_paragraphs(doc):
    """Body paragraphs, table-cell paragraphs, then header and footer paragraphs, in that order."""
    for p in doc.paragraphs:
        yield p
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    yield p
    for section in doc.sections:
        for part in (section.header, section.footer):
            if part:
                for p in part.paragraphs:
                    yield p


def process_document(doc, rows, verify=False, keep_italics=True, keep_bold=True, markup=False):
    stats = {'applied': 0, 'not_found': [], 'multi_found': [], 'multi_in_paragraph': []}

    def get_full_text(document):
        texts = []
        for p in document.paragraphs:
            texts.append(p.text)
        for table in document.tables:
            for row in table.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        texts.append(p.text)
        return "\n".join(texts)

    full_text_initial = get_full_text(doc)

    for current, to_replace, line_no in rows:
        if markup:
            current = current.replace('*', '')
        occurrences = full_text_initial.count(current)
        if verify:
            if occurrences == 0:
                stats['not_found'].append((current, line_no))
                print(f"[{line_no}] NOT FOUND (0x): {current[:80]!r}...", file=sys.stderr)
                continue
            if occurrences > 1:
                stats['multi_found'].append((current, occurrences, line_no))
                print(f"[{line_no}] MULTI FOUND ({occurrences}x): {current[:80]!r}...", file=sys.stderr)

        # The rule (both modes): a paragraph is edited when `current` occurs exactly once in the text of
        # its runs, however the runs split it; it may occur once in each of several paragraphs. A paragraph
        # where it occurs more than once is refused (the row is ambiguous there), never guessed.
        replaced, refused, linked = False, [], False
        for para in all_paragraphs(doc):
            n = ''.join(r.text for r in para.runs).count(current)
            if n == 0:
                if current in para.text:
                    linked = True        # only in hyperlink or field text, which is not in para.runs
                continue
            if n > 1:
                refused.append(n)
                continue
            if _replace(para, current, to_replace, keep_italics, keep_bold, markup):
                replaced = True

        if refused:
            stats['multi_in_paragraph'].append((current, line_no))
            print(f"[{line_no}] REFUSED in {len(refused)} paragraph(s): occurs "
                  f"{', '.join(f'{n}x' for n in refused)} in one paragraph; widen current: {current[:80]!r}...",
                  file=sys.stderr)
        if replaced:
            stats['applied'] += 1
            print(f"[{line_no}] OK: {current[:60]!r} -> {to_replace[:60]!r}")
        elif not refused:
            stats['not_found'].append((current, line_no))
            why = " (only in hyperlink or field text: do it by hand)" if linked else ""
            print(f"[{line_no}] NOT FOUND{why}: {current[:80]!r}...", file=sys.stderr)

        full_text_initial = get_full_text(doc)

    return stats

def main():
    parser = argparse.ArgumentParser(description="Apply CSV edits to DOCX - v2 with italics handling")
    parser.add_argument('--csv', required=True, help='CSV with header current,to_replace')
    parser.add_argument('--docx', required=True, help='Input DOCX')
    parser.add_argument('--output', required=True, help='Output DOCX')
    parser.add_argument('--verify', action='store_true', help='Verify exactly once')
    parser.add_argument('--keep-italics', action='store_true', default=True, help='Keep italic if matched range had italic (default True)')
    parser.add_argument('--keep-bold', action='store_true', default=True, help='Keep bold if matched range had bold')
    parser.add_argument('--no-keep-italics', action='store_false', dest='keep_italics')
    parser.add_argument('--no-keep-bold', action='store_false', dest='keep_bold')
    parser.add_argument('--markup', action='store_true',
                        help='Every row sets italics explicitly: *...* italic, the rest roman (see docstring)')
    args = parser.parse_args()

    rows = load_csv(Path(args.csv))
    print(f"Loaded {len(rows)} rows")

    doc = Document(str(args.docx))
    stats = process_document(doc, rows, verify=args.verify, keep_italics=args.keep_italics, keep_bold=args.keep_bold, markup=args.markup)

    doc.save(str(args.output))
    print(f"\nSaved to {args.output}")
    print(f"Applied: {stats['applied']}/{len(rows)}")
    print(f"Not found: {len(stats['not_found'])}")
    print(f"Refused (more than once in one paragraph): {len(stats['multi_in_paragraph'])}")

if __name__ == '__main__':
    main()
