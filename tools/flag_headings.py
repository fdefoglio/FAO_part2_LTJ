#!/usr/bin/env python3
"""Flag headings that do not look like headings (FAO manuscripts, FAOSTYLE §8.1).

FAO headings are noun phrases in sentence case. This script detects the
malformation patterns observed in real runs (see references/heading-form.md
for the full taxonomy and worked resolutions).

DESTINATION — LOCKED: every flag goes to the editor comments sheet only
(CONLING EDITOR sheet, category STRUCTURE). Never the author comment sheet;
not as separate flags in the DOCX action sheet either. The editor works the
list with a suggestions CSV of exactly {'current','to_replace'} — this script
writes that CSV (option -s): 'current' is the flagged heading, 'to_replace'
starts empty and is filled with the proposed resolution (which may carry a
style directive, e.g. "Normal, centred (caption): ..."). Re-running with -s
preserves 'to_replace' values already filled in. When an adopted suggestion
includes a style/level change, that change is applied and tracked at the DOCX
stage through the normal DOCX-action-sheet flow — as application, not as an
additional flag.

The locked passes may not paraphrase, so the script never rewrites a heading
itself; drafting the 'to_replace' proposals is the editor-side (or agent-
assisted, editor-approved) step that follows detection.

Not detectable from text (manual checks, named in references/heading-form.md):
heading level promotions/demotions, renumbering cascades when a numbered
heading converts to a caption, headings that caption adjacent figures.

Run on the 001NM1 output, after the heading-case normalization, so flagged
headings are already sentence case. Detection is heuristic: review every row.

Usage:
  python3 flag_headings.py FILE.md                 # report on stdout
  python3 flag_headings.py FILE.md -o flags.tsv    # also write TSV artifact
  python3 flag_headings.py FILE.md -s suggest.csv  # also write/merge the
                                                   # {'current','to_replace'}
                                                   # suggestions CSV

Output TSV columns: label, heading, triggers, route, guidance
Exit codes: 0 = no flags; 1 = flags printed; 2 = usage error.
"""
import argparse
import csv
import os
import re
import sys

LABEL_RE = re.compile(r'^\[(\d+)\]\s*')
MD_HEADING_RE = re.compile(r'^#{1,6}\s')
NUMBERED_RE = re.compile(r'^\d+(?:\.\d+)*\.?\s+\S')
NUMBER_PREFIX_RE = re.compile(r'^\d+(?:\.\d+)*\.?\s+')
CAPTION_LEAD_RE = re.compile(
    r'^(Figure|Fig\.|Table|Box|Plate|Photo|Photograph|Map|Chart|Diagram|'
    r'Poster|Screenshot|Image|Illustration|Infographic|Note|Source|Annex|'
    r'Annexe)\b', re.IGNORECASE)
BAD_TERMINAL_RE = re.compile(r'[.!;,]\s*$')
TOKEN_RE = re.compile(r'⟦\d+\|[^⟧]*⟧')
WORDISH_RE = re.compile(r'[^\W\d_]', re.UNICODE)
ACRONYM_PAREN_RE = re.compile(r'\([A-Z][A-Z-]{1,}\)')

QUESTION_END_RE = re.compile(r'\?\s*$')
INTERROGATIVE_START_RE = re.compile(
    r'^(?:How|What|Why|When|Where|Who|Whom|Whose|Which|Can|Could|Should|'
    r'Would|Will|Shall|Do|Does|Did|Is|Are|Was|Were|May|Might|Must|Have|'
    r'Has|Had)\b')
PERSON_RE = re.compile(
    r'\b(?:we|our|ours|us|you|your|yours|i|me|my|mine)\b', re.IGNORECASE)
COLON_RHETORICAL_RE = re.compile(
    r':\s*(?:[Ww]hat|[Ww]hy|[Hh]ow|[Ww]hen|[Ww]here|[Ww]ho|[Ww]hich)\b'
    r'|:\s*[^\n]*?\b(?:what it is|what they are|what it means|'
    r'why it matters|why they matter|how it works|how they work|'
    r'what you need to know)\b')
META_DISCOURSE_RE = re.compile(
    r'\b(?:this|these)\s+(?:section|sections|chapter|chapters|paper|'
    r'report|guidelines)\b|\blet(?:\'|’)s\b|\bwe\s+(?:outline|describe|'
    r'present|examine|discuss|review|explore|explain|show)\b', re.IGNORECASE)

ROUTE = 'EDITOR sheet (STRUCTURE) only — never the author sheet'

GUIDANCE_REWORD = ('reword as a noun-phrase heading: no question form, no '
                   'first/second person, no meta-discourse, no rhetorical '
                   'subtitle; keep sentence case and proper names '
                   '(FAOSTYLE s8.1)')
GUIDANCE_ACRONYM = ('take the short acronym form once defined in the text '
                    '(e.g. "Free, Prior and Informed Consent (FPIC) - '
                    'Procedure under..." -> "FPIC procedure under...")')
GUIDANCE_CAPTION = ('caption-like heading: put the style directive in '
                    'to_replace (e.g. "Normal, centred (caption): ..."), '
                    'reword the caption text, and apply the style at the '
                    'DOCX stage when adopted')
GUIDANCE_EMPTY = ('heading-styled paragraph with no heading text '
                  '(figure/diagram holder): to_replace = "Normal (paragraph '
                  'holding the ...)"; demote the style at the DOCX stage; '
                  'never delete the paragraph (label integrity)')


def strip_label(line):
    return LABEL_RE.sub('', line, count=1).strip()


def wordish_count(text):
    return sum(1 for w in text.split() if WORDISH_RE.search(w))


def analyze(text):
    """Classify the text after the label: 'empty', 'caption', 'candidate'
    or None."""
    stripped = text.strip()
    md = bool(MD_HEADING_RE.match(stripped))
    rest = MD_HEADING_RE.sub('', TOKEN_RE.sub('', stripped)).strip()
    if not rest:
        return 'empty' if (md or stripped) else None
    numbered = bool(NUMBERED_RE.match(stripped))
    caption_lead = bool(CAPTION_LEAD_RE.match(stripped))
    if md or numbered:
        if caption_lead or wordish_count(stripped) > 14:
            return 'caption'
        return 'candidate'
    if caption_lead or wordish_count(stripped) > 14:
        return None               # long/caption-like line without heading marks
    if 2 <= wordish_count(stripped) <= 12 \
            and not BAD_TERMINAL_RE.search(stripped):
        return 'candidate'        # short standalone fragment
    return None


def triggers_for(text):
    """Return list of (trigger, guidance)."""
    flags = []
    bare = NUMBER_PREFIX_RE.sub('', text)   # "7. How ..." -> "How ..."
    if QUESTION_END_RE.search(text):
        flags.append(('question-form', GUIDANCE_REWORD))
    if INTERROGATIVE_START_RE.match(bare):
        flags.append(('interrogative-opener', GUIDANCE_REWORD))
    if PERSON_RE.search(text):
        flags.append(('first/second-person', GUIDANCE_REWORD))
    if META_DISCOURSE_RE.search(text):
        flags.append(('meta-discourse', GUIDANCE_REWORD))
    if COLON_RHETORICAL_RE.search(text):
        flags.append(('rhetorical-subtitle', GUIDANCE_REWORD))
    if ACRONYM_PAREN_RE.search(text) and wordish_count(text) >= 8:
        flags.append(('acronym-expansion', GUIDANCE_ACRONYM))
    return flags


def write_suggestions(path, currents):
    """Write the {'current','to_replace'} suggestions CSV, preserving
    to_replace values already present in an existing file."""
    existing = {}
    if os.path.exists(path):
        with open(path, newline='', encoding='utf-8') as f:
            reader = csv.DictReader(f)
            if reader.fieldnames == ['current', 'to_replace']:
                for row in reader:
                    existing[row['current']] = row.get('to_replace', '') or ''
    kept = sum(1 for c in currents if c in existing)
    with open(path, 'w', newline='', encoding='utf-8') as f:
        writer = csv.DictWriter(f, fieldnames=['current', 'to_replace'],
                                quoting=csv.QUOTE_ALL)
        writer.writeheader()
        for c in currents:
            writer.writerow({'current': c, 'to_replace': existing.get(c, '')})
    return len(currents) - kept, kept


def main():
    ap = argparse.ArgumentParser(add_help=False)
    ap.add_argument('file')
    ap.add_argument('-o', '--out')
    ap.add_argument('-s', '--suggest')
    ap.add_argument('--help', action='store_true')
    args = ap.parse_args()
    if args.help:
        print(__doc__)
        return 2

    rows = []
    currents = []
    with open(args.file, encoding='utf-8') as f:
        for line in f:
            lm = LABEL_RE.match(line)
            if not lm:
                continue
            text = strip_label(line)
            kind = analyze(text)
            if kind == 'empty':
                if MD_HEADING_RE.match(text):
                    rows.append((lm.group(1), text, 'empty-heading',
                                 GUIDANCE_EMPTY))
                continue
            if kind == 'caption':
                rows.append((lm.group(1), text, 'caption-like',
                             GUIDANCE_CAPTION))
                continue
            if kind != 'candidate':
                continue
            for trigger, guidance in triggers_for(text):
                rows.append((lm.group(1), text, trigger, guidance))

    if not rows:
        print('HEADINGS OK — no headings that do not look like headings')
        return 0

    out = ['label\theading\ttriggers\troute\tguidance']
    for label, text, trigger, guidance in rows:
        out.append(f'[{label}]\t{text}\t{trigger}\t{ROUTE}\t{guidance}')
        print(f'[{label}] {text}')
        print(f'    {trigger}')
    print(f'\n{len(rows)} flag(s) -> editor comments sheet (STRUCTURE) '
          f'ONLY. Nothing goes to the author sheet.')

    if args.out:
        with open(args.out, 'w', encoding='utf-8') as f:
            f.write('\n'.join(out) + '\n')
        print(f'wrote {args.out}')

    if args.suggest:
        seen = []
        for _, text, _, _ in rows:
            if text not in seen:
                seen.append(text)
        new, kept = write_suggestions(args.suggest, seen)
        print(f'wrote {args.suggest} ({len(seen)} rows: {kept} '
              f'to_replace preserved, {new} blank for drafting)')
    return 1


if __name__ == '__main__':
    sys.exit(main())
