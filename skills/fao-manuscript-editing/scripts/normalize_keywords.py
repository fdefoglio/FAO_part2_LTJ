#!/usr/bin/env python3
"""Normalize the Keywords block UNDER THE ABSTRACT of a labeled FAO manuscript.

FAO layout: the abstract, then the keywords block — either in its own labeled
paragraph directly under the abstract, or at the end of the abstract paragraph
itself. Official markdown styleguide rule (the markdown guide replaces the PDF
guide): render keywords as alphabetical, lower case except proper nouns.

The script locates the abstract first and only treats the keywords block
directly under it. Keywords found anywhere else are NOT edited silently — the
run exits 3 with their location, for a Phase 8 comment-sheet row (the author
confirms placement; the editor never relocates, adds or invents keywords, and
never adds a keywords paragraph to the labelled markdown — a new paragraph is
a new label, and the import contract forbids it).

For the block under the abstract, the script splits the item list, sorts it
alphabetically (case-insensitive), and lowercases items that carry no
proper-noun evidence anywhere else in the manuscript. Proper-noun status is
evidence-based:

  * a word capitalized mid-sentence elsewhere in the manuscript (not at a
    sentence, paragraph or heading start) is treated as a proper noun and
    keeps its capital;
  * all-caps tokens (FAO, GIS, COVID-19) and words with internal capitals
    are never touched;
  * `--proper NAME[,NAME...]` forces additional names to keep their
    capitalization (matched per word, case-insensitively);
  * a word with no body evidence at all (occurs only inside the keywords
    line) is UNCERTAIN: it is kept as written and flagged in the report for
    the editor to decide — never silently lowercased (locked mode).

Duplicates are flagged, not removed. Only the item list after the lead-in is
rewritten; the label, the `Keywords:` lead-in (including any markdown bold),
the rest of the abstract paragraph, and every other byte of the file stay
untouched. Run this AFTER the 001NM1 heading-case normalization (headings
must already be sentence case, or their capitalized words pollute the
proper-noun evidence).

Usage:
  python3 normalize_keywords.py FILE.md                # report only (default)
  python3 normalize_keywords.py FILE.md --write        # apply the rewrite in place
  python3 normalize_keywords.py FILE.md --proper "Cote d'Ivoire,Blue Economy"

Exit codes:
  0  keywords under the abstract found and already conformant
  1  keywords under the abstract found and non-conformant (report printed;
     rewritten with --write)
  2  usage error
  3  no keywords under the abstract — raise a Phase 8 comment-sheet row
     (supply keywords, or confirm placement if they exist elsewhere)
"""
import argparse
import re
import sys

# A word: starts with a letter, continues with letters or internal
# hyphen/apostrophe. Unicode-aware so accented keywords work.
WORD_RE = re.compile(r"[^\W\d_](?:[-'’][^\W\d_]|[^\W\d_])*", re.UNICODE)
LABEL_RE = re.compile(r'^\[(\d+)\]\s*')
ABSTRACT_RE = re.compile(
    r'^(?:\[\d+\]\s*)?#*\s*(?:\*\*)?\s*Abstract\b[.:]?\s*(?:\*\*)?(?=\s|$)',
    re.IGNORECASE)
HEADING_RE = re.compile(r'^\[\d+\]\s*#{1,6}\s')
KEY_LEAD_RE = re.compile(
    r'^(?P<label>(?:\[\d+\]\s*)?)(?P<lead>(?:\*\*)?[Kk]ey\s?[Ww]ords?'
    r'[:.]?(?:\*\*)?\s*)(?P<list>.*)$')
INLINE_KEY_RE = re.compile(
    r'(?P<lead>(?:\*\*)?[Kk]ey\s?[Ww]ords?'
    r'[:.]?(?:\*\*)?\s*)(?P<list>[^.]*)')
SENT_START_RE = re.compile(r"(?:^|[.!?]['\"”’)\]]*[\s]+)$")
WINDOW_AFTER_ABSTRACT = 12


def abstract_index(lines):
    for i, line in enumerate(lines):
        if ABSTRACT_RE.match(line):
            return i
    return None


def inline_keywords(line):
    """Keywords lead at the END of the abstract paragraph itself, if any.

    The lead must follow a sentence-ending stop (or the line start, i.e. the
    'Abstract' run-in itself) and its list must look like a list — this keeps
    a sentence like 'the keywords used in the study' from being mistaken for
    the metadata block.
    """
    for m in INLINE_KEY_RE.finditer(line):
        pre = line[:m.start()].rstrip()
        if (not pre or pre[-1] in '.!?') and re.search(r'[,;]',
                                                       m.group('list')):
            return m
    return None


def locate_keywords(lines):
    """Locate the keywords block under the abstract.

    Returns a dict:
      kind    'paragraph' — own paragraph under the abstract
              'inline'    — end of the abstract paragraph itself
              'fallback'  — no abstract found; matched by position
              None        — nothing found (see 'hits')
      idx     line index of the keywords material
      offset  0, or char offset of the lead within line idx (inline)
      match   the KEY_LEAD_RE/INLINE_KEY_RE match
      note    human-readable caveat, or None
      hits    when kind is None: [(line_index, label)] of keywords-looking
              lines elsewhere in the file
    """
    anchor = abstract_index(lines)
    if anchor is not None:
        m = inline_keywords(lines[anchor])
        if m:
            return {'kind': 'inline', 'idx': anchor, 'offset': m.start(),
                    'match': m, 'note': None, 'hits': []}
        limit = min(anchor + WINDOW_AFTER_ABSTRACT, len(lines) - 1)
        j = anchor + 1
        while j <= limit:
            if HEADING_RE.match(lines[j]):
                break
            m = KEY_LEAD_RE.match(lines[j])
            if m:
                return {'kind': 'paragraph', 'idx': j, 'offset': 0,
                        'match': m, 'note': None, 'hits': []}
            m = inline_keywords(lines[j])
            if m:
                return {'kind': 'inline', 'idx': j, 'offset': m.start(),
                        'match': m, 'note': None, 'hits': []}
            j += 1
        hits = keywords_elsewhere(lines)
        return {'kind': None, 'idx': None, 'offset': 0, 'match': None,
                'note': 'abstract found, no keywords under it', 'hits': hits}

    # No abstract heading: fall back to positional matching, in priority
    # order — labeled keywords line in the front matter, then any labeled
    # one, then an unlabeled one in the front matter. Beyond the front
    # matter an unlabeled 'Keywords:' line is usually body text.
    labeled_fm = labeled_any = unlabeled_fm = None
    for i, line in enumerate(lines):
        m = KEY_LEAD_RE.match(line)
        if not m:
            continue
        if m.group('label'):
            if i < 60 and labeled_fm is None:
                labeled_fm = (i, m)
            elif labeled_any is None:
                labeled_any = (i, m)
        elif i < 60 and unlabeled_fm is None:
            unlabeled_fm = (i, m)
    found = labeled_fm or labeled_any or unlabeled_fm
    if found:
        i, m = found
        return {'kind': 'fallback', 'idx': i, 'offset': 0, 'match': m,
                'note': 'no Abstract heading found — matched by position '
                        'only; confirm the block really is the abstract '
                        'keywords', 'hits': []}
    return {'kind': None, 'idx': None, 'offset': 0, 'match': None,
            'note': 'no abstract and no keywords block found', 'hits': []}


def keywords_elsewhere(lines):
    hits = []
    for i, line in enumerate(lines):
        if KEY_LEAD_RE.match(line):
            lm = LABEL_RE.match(line)
            hits.append((i, lm.group(1) if lm else 'unlabeled'))
    return hits


def split_items(lst):
    """Split the item list; preserve separator and trailing period."""
    sep = ';' if ';' in lst else ','
    items = [it.strip() for it in lst.split(sep)]
    trailing_period = bool(items and items[-1].endswith('.'))
    if trailing_period:
        items[-1] = items[-1][:-1].strip()
    return [it for it in items if it], sep, trailing_period


def strip_label_and_marks(line):
    """Line with the paragraph label and heading hashes stripped."""
    line = LABEL_RE.sub('', line, count=1)
    return line.lstrip('#* \t')


def body_evidence(lines, skip):
    """Case evidence from the manuscript outside the keywords line.

    Returns (proper, lowercase_seen):
      proper         — dict lowercase form -> capitalized form, for words
                       with a mid-sentence capitalized occurrence
      lowercase_seen — set of word forms seen in lowercase somewhere
    """
    proper = {}
    lowercase_seen = set()
    for i, raw in enumerate(lines):
        if i == skip:
            continue
        line = strip_label_and_marks(raw)
        for m in WORD_RE.finditer(line):
            w = m.group(0)
            prefix = line[:m.start()]
            if w[:1].isupper() and not w[1:].isupper() and \
                    not SENT_START_RE.search(prefix):
                proper.setdefault(w.lower(), w)
            if not w[:1].isupper():
                lowercase_seen.add(w.lower())
    return proper, lowercase_seen


def fix_word(w, proper, lowercase_seen, whitelist):
    """Return (new_word, action)."""
    if not w[:1].isupper():
        return w, 'unchanged'
    if w.isupper() or any(c.isupper() for c in w[1:]):
        return w, 'kept-caps'          # acronym / internal capitals
    lw = w.lower()
    if lw in whitelist:
        return w, 'kept-whitelisted'
    if lw in proper:
        return w, 'kept-proper'
    if lw in lowercase_seen:
        return lw, 'lowercased'
    return w, 'UNCERTAIN'              # no evidence — editor decides


def normalize_item(item, proper, lowercase_seen, whitelist):
    actions = []

    def repl(m):
        new, act = fix_word(m.group(0), proper, lowercase_seen, whitelist)
        # UNCERTAIN is reported even when the word is kept as written —
        # the editor must actively decide those.
        if new != m.group(0) or act == 'UNCERTAIN':
            actions.append((act, m.group(0), new))
        return new

    new_item = WORD_RE.sub(repl, item)
    return new_item, actions


def main():
    ap = argparse.ArgumentParser(add_help=False)
    ap.add_argument('file')
    ap.add_argument('--write', action='store_true')
    ap.add_argument('--proper', default='')
    ap.add_argument('--help', action='store_true')
    args = ap.parse_args()
    if args.help:
        print(__doc__)
        return 2

    with open(args.file, encoding='utf-8') as f:
        text = f.read()
    lines = text.split('\n')

    loc = locate_keywords(lines)
    if loc['kind'] is None:
        print('NO KEYWORDS UNDER THE ABSTRACT')
        if loc['hits']:
            where = ', '.join(f'line {i + 1} [{lab}]' for i, lab in loc['hits'])
            print(f'  keywords-looking text exists elsewhere ({where})')
            print('  -> one Phase 8 comment-sheet row asking the author to '
                  'confirm placement;')
        else:
            print('  -> one Phase 8 comment-sheet row asking the author to '
                  'supply keywords;')
        print('     never add, relocate or invent keywords in the labelled '
              'markdown.')
        return 3

    m = loc['match']
    idx = loc['idx']
    if loc['note']:
        print(f'NOTE: {loc["note"]}')

    items, sep, trailing_period = split_items(m.group('list'))
    if not items:
        print('KEYWORDS LINE EMPTY')
        return 3

    whitelist = set()
    for name in args.proper.split(','):
        whitelist.update(w.lower() for w in WORD_RE.findall(name))

    proper, lowercase_seen = body_evidence(lines, idx)

    seen = set()
    report = []
    new_items = []
    for item in items:
        new_item, actions = normalize_item(
            item, proper, lowercase_seen, whitelist)
        key = new_item.lower()
        dup = key in seen
        seen.add(key)
        for act, old, new in actions:
            report.append((act, old, new))
        if dup:
            report.append(('DUPLICATE', item, item))
        if new_item != item:
            report.append(('rewritten', item, new_item))
        new_items.append(new_item)

    sorted_items = sorted(new_items, key=lambda s: (s.lower(), s))
    if sorted_items != new_items:
        report.append(('REORDERED', '; '.join(new_items),
                       '; '.join(sorted_items)))
    joined = ('; ' if sep == ';' else ', ').join(sorted_items)
    if trailing_period:
        joined += '.'

    if loc['kind'] == 'inline':
        # keep everything before the lead and after the list byte-identical;
        # the sentence period after the list lives in the remainder
        remainder = lines[idx][m.end():]
        new_line = (lines[idx][:loc['offset']] + m.group('lead') + joined
                    + remainder)
    else:
        new_line = m.group('label') + m.group('lead') + joined

    conformant = (new_line == lines[idx]) and not any(
        a[0] == 'DUPLICATE' for a in report)

    if report:
        lm = LABEL_RE.match(lines[idx])
        label = f'[{lm.group(1)}]' if lm else 'unlabeled'
        where = ('end of the abstract paragraph'
                 if loc['kind'] == 'inline' else f'line {idx + 1}')
        print(f'KEYWORDS UNDER THE ABSTRACT {label} ({where}):')
        for act, old, new in report:
            print(f'  {act:14} {old}  ->  {new}')
    if new_line != lines[idx]:
        print('\nPROPOSED:')
        print(new_line)

    if conformant:
        print('KEYWORDS CONFORMANT (alphabetical, lower case except proper '
              'nouns)')
        return 0

    if args.write:
        lines[idx] = new_line
        with open(args.file, 'w', encoding='utf-8') as f:
            f.write('\n'.join(lines))
        print('\nWRITTEN. Re-run without --write to verify exit 0.')
    else:
        print('\nNon-conformant. Re-run with --write to apply, or edit '
              'manually.')
    return 1


if __name__ == '__main__':
    sys.exit(main())
