"""sentence_cap.py: sentences over the 34-word cap in a DOCX (retro row 19, VGGT D110, 4 Dec 2026).

A 36-word sentence reached the delivered VGGT Annex 4; Frans found it by eye in Word Compare. This is the Phase 9 gate
for it. It reads what thv_scan.texts() reads (body, tables at any depth, text boxes, footnotes, endnotes) and splits
sentences with spaCy (en_core_web_sm).
  over the cap and not in the original (introduced by the edit)  -> FAIL
  over the cap and already in the original                         -> Verify (listed, not failing)
"In the original" means: the original sentence that holds most of its words (at least 70 % of the distinct words) was
itself over the cap, so a lightly edited long author sentence, or a piece of a split one, is Verify; a sentence the
edit lengthened past the cap or wrote new fails.
  quotations (rule 42) and reference entries ("Author. Year.")    -> skipped
Without --original every sentence over the cap fails (as thv_scan does).
Usage: python -I -X utf8 sentence_cap.py <edited.docx> [--original <original.docx>] [--cap 34] [--out hits.tsv]
Exit 1 when a sentence over the cap was introduced (or, without --original, when any is found)."""
import argparse, csv, os, re, sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from thv_scan import texts  # noqa: E402

QUOTE = re.compile(r'“[^”]*”|"[^"]*"|‘[^’]{12,}’')
REF = re.compile(r'^(.+?)\.?\s+(?:\d{4}[a-z]?|n\.d(?:\.[a-z])?|\[Year to be supplied by author\.\])\.')


def norm(s):
    return re.sub(r'\W+', ' ', s.lower()).strip()


def quoted(s):
    s = s.strip()
    if s[:1] in '“"‘':
        return True
    q = sum(len(m.group(0)) for m in QUOTE.finditer(s))
    return q >= 0.5 * len(s)


def sentences(nlp, path):
    for where, t in texts(path):
        if REF.match(t):  # a reference entry, not prose
            continue
        for s in nlp(t).sents:
            yield where, s.text.strip()


def main():
    ap = argparse.ArgumentParser(); ap.add_argument('edited'); ap.add_argument('--original'); ap.add_argument('--cap', type=int, default=34)
    ap.add_argument('--out')
    a = ap.parse_args()
    import spacy
    nlp = spacy.load('en_core_web_sm')
    # the original sentence each long sentence comes from: the one holding most of its words (at least 70 %). Lightly
    # edited author sentences, and pieces of a split author sentence, that were already over the cap are Verify; a
    # sentence the edit made long (or wrote new) fails.
    osents = [(set(norm(s).split()), len(s.split())) for _, s in sentences(nlp, a.original)] if a.original else None
    rows = []; skipped = 0
    for where, s in sentences(nlp, a.edited):
        n = len(s.split())
        if n <= a.cap:
            continue
        if quoted(s):
            skipped += 1; continue
        kind = 'INTRODUCED'
        if osents is not None:
            ws = set(norm(s).split()); best, bn = 0.0, 0
            for ow, on in osents:
                if not ow:
                    continue
                j = len(ws & ow) / len(ws)
                if j > best:
                    best, bn = j, on
            if best >= 0.7 and bn > a.cap:
                kind = 'VERIFY'
        rows.append((kind, n, where, s))
    intro = [r for r in rows if r[0] == 'INTRODUCED']
    if a.out:
        with open(a.out, 'w', encoding='utf-8-sig', newline='') as f:
            w = csv.writer(f, delimiter='\t', quoting=csv.QUOTE_ALL); w.writerow(['kind', 'words', 'where', 'sentence'])
            w.writerows(rows)
    print(f'{os.path.basename(a.edited)}: over {a.cap} words: introduced {len(intro)}, in the original {len(rows) - len(intro)} (Verify), '
          f'quotations skipped {skipped}')
    for k, n, where, s in rows:
        print(f'  {k} {n}w {where}: {s[:140]}')
    sys.exit(1 if intro else 0)


if __name__ == '__main__':
    main()
