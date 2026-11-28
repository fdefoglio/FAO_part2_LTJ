"""hp_checks.py: heading and pronoun scans for the clean-up skill (28 Nov 2026, decision 28).

DOCX-native, read-only versions of G5 (first-person pronouns) and G6 (heading rules) of the JWGD final-check procedure
(FAO_single_run_manuscript_procedure_JWGD.md, commit af314d9), plus the numbering-gap check (E3). They find; they never change text.
Wording of a heading or a pronoun is an editor decision in 001NM1 or an author row, so every finding gets a route.
Imported by fao_extra_checks.py; the same rules run again on the delivered file in Phase 10.
"""
import re
from docx.oxml.ns import qn

PRON = re.compile(r"\b(I|We|we|Our|our|Ours|ours|Us|us|Me|me|My|my|Mine|mine|Myself|myself|Ourselves|ourselves)\b")
ROMAN_BEFORE = re.compile(r"(Phase|Part|Annex|Chapter|Section|Table|Figure|Box|Step|Article|Level|Group|Type|Class|Category|Stage|World War|Declaration|Appendix)\s+$", re.I)
QUESTION_START = re.compile(r"^(?:\d+(?:\.\d+)*\.?\s+)?(how|what|why|where|when|who|which|should|can|could|do|does|is|are|will|would)\b", re.I)
ABBR = re.compile(r"\b[A-Z][A-Z0-9+&\-]{1,}\b")
ALLOWED_ABBR = {"FAO", "COVID-19", "COVID"}
NUMBERED = re.compile(r"^\s*(\d+(?:\.\d+)*)\.?\s+(?=\S)")
FRONT_BACK = re.compile(r"^(abbreviations?|acronyms?|acknowledg(e)?ments?|foreword|preface|abstract|executive summary|summary|contents|references|bibliography|further reading|annex(es)?\b.*|appendix\b.*)$", re.I)


def level(p):
    m = re.match(r"(?i)heading\s*(\d)", p.style.name)
    return int(m.group(1)) if m else None


def is_heading(p):
    return level(p) is not None and p.text.strip() != ""


def in_quotes(text, pos):
    """True when position pos sits inside a quotation (odd number of opening quote marks before it)."""
    before = text[:pos]
    curly = before.count("“") - before.count("”")
    straight = before.count('"') % 2
    return curly > 0 or straight == 1


def reference_start(paras):
    for i, p in enumerate(paras):
        if is_heading(p) and re.match(r"(?i)^(\d+\.?\s*)?(references?|bibliography|reference list|list of references|sources)\s*$", p.text.strip()):
            return i
    return len(paras)


def pronouns(d):
    """G5: first-person pronouns outside quotations, reference list, Roman numerals and initials."""
    out, paras = [], d.paragraphs
    stop = reference_start(paras)
    items = [(i, p, "body") for i, p in enumerate(paras[:stop])]
    for t_i, t in enumerate(d.tables):
        for r in t.rows:
            for c in r.cells:
                for p in c.paragraphs:
                    items.append((None, p, f"table {t_i + 1}"))
    seen = set()
    for i, p, where in items:
        txt = p.text
        if not txt.strip() or p.style.name.lower().startswith("toc"):
            continue
        for m in PRON.finditer(txt):
            w = m.group(1)
            nxt = txt[m.end():m.end() + 1]
            if w == "I" and (nxt in ".):" or ROMAN_BEFORE.search(txt[:m.start()]) or re.match(r"[IVX]+\b", txt[m.start():m.start() + 4])):
                continue
            if w in ("us", "Us") and txt[max(0, m.start() - 1):m.start()] == "-":
                continue
            if in_quotes(txt, m.start()):
                continue
            key = (id(p._p), m.start())
            if key in seen:
                continue
            seen.add(key)
            out.append(dict(para=i, where=where, word=w, text=txt[max(0, m.start() - 50):m.end() + 40].strip(), heading=is_heading(p)))
    return out


def headings(d):
    """G6: heading rules. Returns [(para index, rule, text, route)]."""
    paras = d.paragraphs
    stop = reference_start(paras)
    hs = [(i, p) for i, p in enumerate(paras) if is_heading(p)]
    out = []
    for n, (i, p) in enumerate(hs):
        t = p.text.strip(); lv = level(p)
        body = NUMBERED.sub("", t, count=1) if NUMBERED.match(t) else t
        if t.endswith("?") or QUESTION_START.match(t):
            out.append((i, "question heading", t, "editor row: reword as a noun phrase; author row informs the author"))
        if t.endswith(".") and not re.search(r"\b\d\.$", t):
            out.append((i, "final full stop", t, "editor: remove the full stop"))
        words = body.split()
        if len(words) > 12 or (len(words) > 8 and re.search(r"\b(is|are|was|were|has|have|should|must|will|can|may)\b", body, re.I)):
            out.append((i, "long or sentence-like heading", t, "editor row: shorten to a noun phrase if the section settles it, else author"))
        bad = [a for a in ABBR.findall(body) if a not in ALLOWED_ABBR and not a.isdigit()]
        if bad:
            out.append((i, "abbreviation in heading (" + ", ".join(sorted(set(bad))[:4]) + ")", t, "editor: expand in the heading unless FAO/COVID-19; decision S10"))
        if re.search(r"\s[-‐-‒]\s|:\s", body) and " – " not in body:
            out.append((i, "subtitle separator (use a spaced en dash)", t, "editor"))
        if n + 1 < len(hs):
            j, q = hs[n + 1]
            el, has_body = p._p.getnext(), False
            while el is not None and el is not q._p:
                tag = el.tag.split('}')[1]
                if tag == 'tbl' or (tag == 'p' and (el.xpath('string(.)').strip() or el.xpath('.//w:drawing|.//w:pict', namespaces=el.nsmap))):
                    has_body = True
                    break
                el = el.getnext()
            if not has_body and level(q) is not None and level(q) <= lv and i < stop:
                out.append((i, "orphan heading (no body before the next heading)", t, "editor row; author if the section is empty"))
    # unnumbered headings among numbered siblings
    by_level = {}
    for i, p in hs:
        by_level.setdefault(level(p), []).append((i, p))
    for lv, items in by_level.items():
        if lv is None or lv < 2:
            continue
        for k, (i, p) in enumerate(items):
            t = p.text.strip()
            if NUMBERED.match(t) or FRONT_BACK.match(t) or i >= stop:
                continue
            nb = [items[x][1].text for x in (k - 1, k + 1) if 0 <= x < len(items)]
            if any(NUMBERED.match(x) for x in nb):
                out.append((i, "unnumbered heading among numbered siblings", t, "editor: keep (FAOSTYLE §2.2.3 allows unnumbered subheadings) or number; logged"))
    return sorted(out)


def numbering_gaps(d):
    out, prev = [], None
    for i, p in enumerate(d.paragraphs):
        if not is_heading(p):
            continue
        m = NUMBERED.match(p.text)
        if not m:
            continue
        cur = [int(x) for x in m.group(1).split(".")]
        if prev:
            ok = cur == prev + [1] or any(
                cur[:k] == prev[:k] and len(cur) > k and cur[k] == prev[k] + 1 and all(x == 1 for x in cur[k + 1:])
                for k in range(len(prev)))
            if not ok:
                out.append((i, "numbering gap or jump (%s → %s)" % (".".join(map(str, prev)), ".".join(map(str, cur))), p.text.strip(), "author row: missing section?"))
        prev = cur
    return out


def level_jumps(d):
    out, prev = [], None
    for i, p in enumerate(d.paragraphs):
        lv = level(p) if p.text.strip() else None
        if lv is None:
            continue
        if prev is not None and lv > prev + 1:
            out.append((i, "heading level jumps from %d to %d" % (prev, lv), p.text.strip(), "editor: promote or restructure (§2.2.3)"))
        prev = lv
    return out
