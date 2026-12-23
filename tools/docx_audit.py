"""FAOSTYLE delivery audit on a Word file (10 Nov 2026).

Checks the rules the markdown preflight cannot check ("module not built yet" and DOCX-only rules),
on the exact file being delivered: body, tables at any depth, text boxes and footnotes.

Usage: python3 docx_audit.py <edited.docx> [--name Guide] [--out findings.tsv]
Writes a TSV of findings (rule, module, action, where, finding, suggestion) and prints a summary.
Action: Apply = editorial fix; Verify = editor decision; Author = author row; Info = report only.
"""
import sys, re, zipfile, argparse, collections, csv, unicodedata, json, os
from lxml import etree

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
MC = '{http://schemas.openxmlformats.org/markup-compatibility/2006}'
WP = '{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}'
R_NS = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
LABEL = re.compile(r'^(Box|Table|Figure|Case example)[\s ]+(A?\d+(?:\.\d+)?)\.?\s*(.*)$')
# a caption or bare label (number then '.', ':' or end) - not a sentence that opens with a callout
CAPLIKE = re.compile(r'^(Box|Table|Figure|Case example)[\s\u00a0]+A?\d+(?:\.\d+)?(?:\.(?!\d)|:|\s*$)')
PLURAL = re.compile(r'\b(Tables|Figures|Boxes)[\s\u00a0]+(A?\d+(?:\.\d+)?(?:\s*(?:,|and|to|–|-)\s*A?\d+(?:\.\d+)?)+)')
def expand_plural(text):
    """'Tables A2.2, A2.3 and A2.5' / 'Tables 3-5' -> 'Table A2.2 Table A2.3 ...' so plural callouts count."""
    out = []
    for m in PLURAL.finditer(text):
        sing = {'Tables': 'Table', 'Figures': 'Figure', 'Boxes': 'Box'}[m.group(1)]
        nums, rng = [], False
        for x in re.split(r'\s*(,|and|to|–|-)\s*', m.group(2)):
            if x in ('to', '–', '-'): rng = True; continue
            if x in (',', 'and') or not x: continue
            if rng and nums:
                a, b = nums[-1], x
                pa, na = a.rsplit('.', 1) if '.' in a else ('', a)
                pb, nb = b.rsplit('.', 1) if '.' in b else ('', b)
                if pa == pb and na.isdigit() and nb.isdigit():
                    nums += [(pa + '.' if pa else '') + str(k) for k in range(int(na) + 1, int(nb) + 1)]
                else: nums.append(b)
                rng = False
            else: nums.append(x)
        out += [f'{sing} {n}' for n in nums]
    return ' '.join(out)
SRC = re.compile(r'^(Sources?|Notes?)\s*[:–-]', re.I)


class Para:
    def __init__(self, el, where, style, runs, numbered, footnotes, drawing, descr):
        self.el, self.where, self.style, self.runs = el, where, style, runs
        self.text = ''.join(t for t, *_ in runs).strip()
        self.numbered, self.footnotes, self.drawing, self.descr = numbered, footnotes, drawing, descr

    @property
    def heading(self):
        m = re.match(r'heading (\d)', self.style.lower())
        return int(m.group(1)) if m else 0


def load(path):
    z = zipfile.ZipFile(path)
    styles = etree.fromstring(z.read('word/styles.xml'))
    sname, snum = {}, set()
    for s in styles.findall(W + 'style'):
        sid = s.get(W + 'styleId'); n = s.find(W + 'name')
        sname[sid] = n.get(W + 'val') if n is not None else sid
        if s.find(W + 'pPr/' + W + 'numPr') is not None: snum.add(sid)
    doc = etree.fromstring(z.read('word/document.xml'))
    fn = etree.fromstring(z.read('word/footnotes.xml')) if 'word/footnotes.xml' in z.namelist() else None
    settings = etree.fromstring(z.read('word/settings.xml')) if 'word/settings.xml' in z.namelist() else None
    return z, doc, fn, settings, sname, snum


def runs_of(p):
    """(text, bold, italic, underline, in_hyperlink) for the paragraph's own runs (not nested text boxes)."""
    out = []
    for r in p.iter(W + 'r'):
        a = r.getparent(); skip = False; link = False
        while a is not None and a is not p:
            if a.tag in (W + 'txbxContent', MC + 'Fallback'): skip = True; break
            if a.tag == W + 'hyperlink': link = True
            a = a.getparent()
        if skip: continue
        t = ''.join((x.text or '') if x.tag == W + 't' else ('\t' if x.tag == W + 'tab' else '') for x in r if x.tag in (W + 't', W + 'tab'))
        if not t: continue
        rp = r.find(W + 'rPr')
        def on(tag):
            if rp is None: return False
            e = rp.find(W + tag)
            return e is not None and e.get(W + 'val') not in ('0', 'false', 'none')
        out.append((t, on('b'), on('i'), on('u'), link))
    return out


def walk(container, where, sname, snum, out, tcount):
    for k in container:
        if k.tag == W + 'p':
            # text boxes anchored in this paragraph
            for tb in k.iter(W + 'txbxContent'):
                a = tb.getparent(); fb = False
                while a is not None and a is not k:
                    if a.tag == MC + 'Fallback': fb = True; break
                    a = a.getparent()
                if not fb: walk(tb, where + '/text box', sname, snum, out, tcount)
            ps = k.find(W + 'pPr/' + W + 'pStyle'); sid = ps.get(W + 'val') if ps is not None else 'Normal'
            numbered = k.find(W + 'pPr/' + W + 'numPr') is not None or sid in snum
            fns = [f.get(W + 'id') for f in k.iter(W + 'footnoteReference')]
            dr = [d for d in k.iter(WP + 'docPr')]
            descr = [(d.get('descr') or '').strip() for d in dr]
            out.append(Para(k, where, sname.get(sid, sid), runs_of(k), numbered, fns, bool(dr), descr))
        elif k.tag == W + 'tbl':
            tcount[0] += 1; n = tcount[0]
            out.append(('TABLE_START', n, k, where))
            for tc in k.iter(W + 'tc'):
                if tc.getparent().getparent() is not k: continue  # nested tables walked from their own cell
                walk(tc, where + f'/table {n}', sname, snum, out, tcount)
            out.append(('TABLE_END', n, k, where))
        elif k.tag == W + 'sdt':
            c = k.find(W + 'sdtContent')
            if c is not None: walk(c, where, sname, snum, out, tcount)


# Reference-list sort key (REF-12_5_1-001), shared with para_ops.py insert_ref (retro rows 11 and 23, VGGT D121.2):
# a lower-case particle before the surname (de, van, von ...) is ignored, so "de Oliveira" sorts under O.
# The full stop after the year is matched by the caller, so "n.d." is written here without its last one (retro R2 row 2).
REF_YR = r'(?:\d{4}[a-z]?|n\.d(?:\.[a-z])?)'
PARTICLE = re.compile(r'^(?:(?:de|da|das|do|dos|du|del|della|der|den|di|la|le|van|von|ter|ten)\s+)+')
norm_year = lambda y: re.sub(r'^n\.d\.?', 'nd', y)  # 'nd' sorts after every dated work by the same author
PERSON = re.compile(r"([A-Z][\w’'\-]+(?:\s(?:[a-z]{1,3}\s)?[A-Z][\w’'\-]+)*),\s(?:[A-Z]\.(?:[A-Z]\.|-[A-Z]\.)*)")


def author_key(auth):
    """(persons, sort key) of the author string of a reference entry."""
    abbr = re.match(r'^([A-Z][A-Za-z+\-&]*[A-Z])\s*\(', auth)
    persons = PERSON.findall(auth + '.')
    lead = PARTICLE.sub('', auth)
    return persons, (tuple(norm(x) for x in persons) if len(persons) > 1 else (norm(abbr.group(1) if abbr else lead.split('(')[0]),))


def ref_parse(text):
    """(author string, year, persons, sort key) of a reference entry, or None when no 'Author. Year.' is found."""
    m = re.match(r'^(.+?)\.?\s+(' + REF_YR + r'|\[Year to be supplied by author\.\])\.', text)
    if not m: return None
    auth = m.group(1); yr = norm_year(m.group(2))
    persons, key = author_key(auth)
    return auth, yr, persons, (key, yr)


def ref_sortkey(text):
    r = ref_parse(text)
    return r[3] if r else None


def norm(s):
    s = unicodedata.normalize('NFKD', s); s = ''.join(c for c in s if not unicodedata.combining(c))
    return re.sub(r'[^a-z]', '', s.lower())


def split_year(yr):
    """'2024b' -> ('2024', 'b'), 'nd' -> ('nd', ''), 'nda' -> ('nd', 'a')."""
    m = re.match(r'(\d{4}|nd)([a-z]?)$', yr)
    return m.groups() if m else (yr, '')


# an author-date citation with all its years: "FAO, 2021a, 2021b", "FAO (2021a and 2021b)", "FAO, 2021a, b"
LETTER_CITE = re.compile(r"((?:[A-Z][\w’'\-]+)(?:\s(?:[A-Z][\w’'\-]+|de|da|van|von|del|of|the|and|&))*?(?:\set al\.)?)(?:,\s(?:eds?\.,\s)?|\s\()"
                         r"((?:\d{4}|n\.d\.)[a-z]?(?:(?:,\s?|\sand\s)(?:(?:\d{4}|n\.d\.)[a-z]?|[a-z])(?![\w]))*)(?=[\);,:.]|\s?\)|$)")


def after_year(runs):
    """(author string, year, text after the year, italic flag per character) of a full reference "Author. Year. Title ...",
    without its web address and [Cited ...] note; None when the runs hold no such reference."""
    t = ''.join(x[0] for x in runs); fl = [bool(x[2]) for x in runs for _ in x[0]]
    lead = re.match(r'\s*(?:(?:See(?: also)?|For example|E\.g\.)[,:]?\s+)?', t).end()
    m = re.match(r'([^\s].*?)\.\s+(' + REF_YR + r')\.\s+(?=\S)', t[lead:])
    if not m: return None
    t2, f2 = t[lead + m.end():], fl[lead + m.end():]
    keep = [True] * len(t2)
    for x in re.finditer(r'\[(?:Cited|Access date)[^\]]*\]\.?|https?://\S+|\bdoi:\s?\S+', t2):
        keep[x.start():x.end()] = [False] * (x.end() - x.start())
    return m.group(1), norm_year(m.group(2)), ''.join(c for c, k in zip(t2, keep) if k), [f for f, k in zip(f2, keep) if k]


def ital_span(t, fl):
    """(text before the first italic character, first to last italic character, text after it)."""
    k = [i for i, f in enumerate(fl) if f and t[i].strip()]
    return (t[:k[0]], t[k[0]:k[-1] + 1], t[k[-1] + 1:]) if k else ('', '', t)


def cut(s, n=70):
    return s if len(s) <= n else s[:n - 1] + '…'


def note_positions(p):
    """[(offset in the paragraph's own text, footnote id)] in reading order; offsets as in runs_of()."""
    out, pos = [], 0
    for r in p.iter(W + 'r'):
        a = r.getparent()
        while a is not None and a is not p and a.tag not in (W + 'txbxContent', MC + 'Fallback'): a = a.getparent()
        if a is not p: continue
        for x in r:
            if x.tag == W + 't': pos += len(x.text or '')
            elif x.tag == W + 'tab': pos += 1
            elif x.tag == W + 'footnoteReference': out.append((pos, x.get(W + 'id')))
    return out


class Audit:
    def __init__(self, path, name):
        self.path, self.name = path, name
        self.z, self.doc, self.fn, self.settings, self.sname, self.snum = load(path)
        self.items = []; walk(self.doc.find(W + 'body'), 'body', self.sname, self.snum, self.items, [0])
        self.paras = [x for x in self.items if isinstance(x, Para)]
        self.findings = []; self.checked = collections.OrderedDict()
        # sections
        sec = None; self.refsec = {}
        for p in self.paras:
            if p.heading and p.where == 'body':
                low = p.text.strip().lower()
                if low in ('bibliography', 'references', 'further reading', 'selected references'):
                    sec = 'further' if low == 'further reading' else 'refs'
                elif sec and low not in ('references', 'further reading'):
                    sec = None
            self.refsec[id(p)] = sec if (p.where == 'body' and not p.heading) else None
        first_h = next((k for k, p in enumerate(self.paras) if p.heading and p.where == 'body'), 0)
        self.front = set(id(p) for p in self.paras[:first_h])
        self.main = [p for p in self.paras if p.where == 'body' and not p.heading and not self.refsec[id(p)]
                     and id(p) not in self.front and p.style.lower() != 'caption' and not p.style.lower().startswith('toc')
                     and not CAPLIKE.match(p.text.replace('\u00a0', ' '))]
        self.refs = [p for p in self.paras if self.refsec[id(p)] and p.text]
        self.footnotes = []
        if self.fn is not None:
            for f in self.fn.findall(W + 'footnote'):
                if int(f.get(W + 'id')) < 1: continue
                ps = f.findall(W + 'p')
                self.footnotes.append((f.get(W + 'id'), ps, ' '.join(''.join(x.text or '' for x in p.iter(W + 't')) for p in ps).strip()))

    def add(self, rule, module, action, where, finding, suggestion=''):
        self.findings.append([rule, module, action, where, finding.strip()[:300], suggestion[:300]])

    def mark(self, rules, module, note=''):
        for r in rules.split(): self.checked[r] = (module, note)

    # ------------------------------------------------------------ elements
    def elements(self):
        """Find figures, tables and boxes with their titles, notes and in-text callouts."""
        self.mark('PUB-2_2_5-005 PUB-2_2_5-006 PUB-2_2_5-007 REF-12_4-002 PUB-2_2_5_1-002 REF-12_4-001 '
                  'NOT-11_1-006 NOT-11_1-009 NOT-11_3_2-004 NOT-11_3_2-005 PUB-2_2_5-003 PUB-2_1_5_4-002 '
                  'PUB-2_1_5_3-002 PUB-2_2_5_1-008 PUB-2_2_5-002 PUB-2_2_5_1-014 PUB-2_2_6-004 PUB-2_2_6-003 '
                  'REF-12_1-002 WRT-3_5_1-005 PUB-2_2_5_1-015 PUB-2_2_5_1-016 PUB-2_2_5_1-017', 'elements')
        els = []
        items = self.items
        for i, it in enumerate(items):
            if isinstance(it, tuple) and it[0] == 'TABLE_START' and it[3] == 'body':
                n = it[1]
                inner = []; j = i + 1
                while not (isinstance(items[j], tuple) and items[j][0] == 'TABLE_END' and items[j][1] == n):
                    if isinstance(items[j], Para): inner.append(items[j])
                    j += 1
                before = next((items[k] for k in range(i - 1, -1, -1) if isinstance(items[k], Para) and items[k].text), None)
                after = next((items[k] for k in range(j + 1, len(items)) if isinstance(items[k], Para) and items[k].text), None)
                first = next((p for p in inner if p.text), None)
                title = None; kind = None
                for cand, pos in ((before, 'above'), (first, 'inside-top')):
                    if cand is not None:
                        m = LABEL.match(cand.text.replace(' ', ' '))
                        if m: title = (cand, pos, m); break
                if title is None and first is not None and first.runs and all(b for _, b, *__ in first.runs if _.strip()) and len(first.text.split()) < 15:
                    title = (first, 'inside-top-unnumbered', None)
                src_in = [p for p in inner[-3:] if SRC.match(p.text)]
                src_after = after if (after is not None and SRC.match(after.text)) else None
                cells = [tc for tc in it[2].iter(W + 'tc')]
                ncols = max((len(tr.findall(W + 'tc')) for tr in it[2].findall(W + 'tr')), default=0)
                els.append(dict(kind='table', n=n, title=title, src=src_in or ([src_after] if src_after else []),
                                inner=inner, el=it[2], ncols=ncols, nrows=len(it[2].findall(W + 'tr')), cells=cells,
                                before=before, after=after))
        for p in self.paras:
            if p.drawing and p.where == 'body':
                # a picture, not a text box or shape group (those carry their own text); cover art before the first heading is FAO Publishing's
                if not any(etree.QName(e).localname == 'pic' for e in p.el.iter()) or id(p) in self.front: continue
                k = self.paras.index(p)
                before = next((q for q in reversed(self.paras[:k]) if q.text), None)
                after = next((q for q in self.paras[k + 1:] if q.text), None)
                title = None
                for cand, pos in ((before, 'above'), (after, 'below')):
                    if cand is not None and LABEL.match(cand.text.replace(' ', ' ')) and LABEL.match(cand.text.replace(' ', ' ')).group(1) == 'Figure':
                        title = (cand, pos, LABEL.match(cand.text.replace(' ', ' '))); break
                els.append(dict(kind='figure', p=p, title=title, before=before, after=after,
                                src=[q for q in (after,) if q is not None and SRC.match(q.text)]))
        # numbering, sources, callouts
        seq = collections.defaultdict(list)
        maintext = ' '.join(p.text for p in self.main if not CAPLIKE.match(p.text.replace(' ', ' '))).replace(' ', ' ')
        maintext += ' ' + expand_plural(maintext)
        for e in els:
            t = e['title']
            if t and t[2]:
                label, num = t[2].group(1), t[2].group(2)
                e['label'] = f'{label} {num}'
                seq[label].append(num)
                if label in ('Table', 'Box') and t[1] not in ('above', 'inside-top'):
                    self.add('PUB-2_2_5-005', 'caption_format', 'Apply', e['label'], 'Title is not above the table/box.')
                if label == 'Figure' and t[1] != 'above':
                    self.add('PUB-2_2_5-006', 'caption_format', 'Verify', e['label'], f'Figure title is {t[1]} the figure.')
                if 'NEEDED' in t[0].text:
                    pass  # author row exists for [TITLE NEEDED]
            else:
                e['label'] = (t[0].text[:50] if t else (e['inner'][0].text[:50] if e.get('inner') else 'image'))
            is_layout = e['kind'] == 'table' and e.get('ncols', 0) <= 1 and e['label'].startswith(('Box', 'Case example')) is False and e.get('title') is None
            if e['kind'] == 'figure' and e['title'] is None and not e['p'].descr[0]:
                pass
            # source line
            if not e['src'] and not is_layout:
                self.add('REF-12_4-001', 'caption_format', 'Author', e['label'],
                         'No "Source:" line under this element.',
                         'Author to give the source, or confirm "Source: Authors’ own elaboration."')
            for s in e['src']:
                if not re.match(r'^(Sources?|Notes?):', s.text):
                    self.add('NOT-11_1-009', 'element_notes', 'Apply', e['label'], f'Note/source label not in the form "Source:"/"Note:": {s.text[:60]}')
            # callouts (figures and tables only: PUB-2_2_5_1-008)
            lab = e['label']
            if lab.startswith(('Table', 'Figure')):
                if not re.search(re.escape(lab) + r'(?!\.\d)', maintext.replace(e['title'][0].text if e['title'] else '', '')):
                    self.add('PUB-2_2_5_1-008', 'crossref_elements', 'Apply', lab, 'Not referred to in the main text.',
                             'Add the number to the sentence that introduces it.')
            elif lab.startswith(('Box', 'Case example')):
                if not re.search(re.escape(lab) + r'(?!\.\d)', maintext):
                    self.add('PUB-2_2_5_1-008', 'crossref_elements', 'Info', lab, 'Box not referred to in the text (FAOSTYLE requires callouts for figures and tables only).')
            # alt text
            if e['kind'] == 'figure' and not any(e['p'].descr):
                self.add('PUB-2_2_5_1-014', 'alt_text', 'Author', lab, 'Image has no alternative text.')
            # empty cells in data tables (more than one column)
            if e['kind'] == 'table' and e['ncols'] > 1:
                empty = sum(1 for tc in e['cells'] if not ''.join(x.text or '' for x in tc.iter(W + 't')).strip())
                if empty:
                    self.add('PUB-2_2_5_1-015', 'table_cells', 'Verify', lab, f'{empty} empty cell(s) in a {e["nrows"]}×{e["ncols"]} table.')
        # boxes set in text boxes are not tables: add their labels in document order (10 Nov 2026, guide Box 1)
        pos = {id(q): k for k, q in enumerate(self.paras)}
        order = [(pos.get(id(e['title'][0]), 0), e['title'][2].group(1), e['title'][2].group(2)) for e in els if e['title'] and e['title'][2]]
        for q in self.paras:
            if '/text box' in q.where:
                m = LABEL.match(q.text.replace('\u00a0', ' '))
                if m: order.append((pos[id(q)], m.group(1), m.group(2)))
        seq = collections.defaultdict(list)
        for _, label, num in sorted(order): seq[label].append(num)
        for label, nums in seq.items():
            if label == 'Case example': pass
            keys = []
            for n in nums:
                m = re.match(r'A?(\d+)(?:\.(\d+))?$', n)
                keys.append(int(m.group(2) or m.group(1)))
            if keys != list(range(1, len(keys) + 1)):
                self.add('PUB-2_2_5-003', 'caption_numbering', 'Apply', label, f'{label} numbering not consecutive: {nums}')
        # vague references
        for p in self.main:
            for m in re.finditer(r'\b(the (?:table|figure|box|map|chart) (?:below|above)|(?:table|figure|box) (?:below|above)|the following (?:table|figure)|see the (?:table|figure|box)\b)', p.text, re.I):
                self.add('PUB-2_2_5_1-010', 'crossref_elements', 'Apply', p.where, f'Vague element reference: "{m.group(0)}"', p.text[max(0, m.start() - 60):m.end() + 40])
        # consecutive elements
        run = 0
        for it in self.items:
            if isinstance(it, tuple) and it[0] == 'TABLE_END' and it[3] == 'body': run += 1
            elif isinstance(it, Para) and it.where == 'body' and it.text and not LABEL.match(it.text.replace(' ', ' ')) and not SRC.match(it.text) and it.style != 'Caption':
                if run >= 3:
                    self.add('PUB-2_2_5-002', 'element_sequence', 'Verify', 'body', f'{run} figures/tables/boxes in a row before "{it.text[:50]}"')
                run = 0
        self.els = els

    # ------------------------------------------------------------ citations
    def citations(self):
        self.mark('PUB-2_1_5_1-001 REF-12_3_1-007 REF-12_5_1-002 REF-12_5_1-003 REF-12_3_1-006 REF-12_3_1-002 '
                  'REF-12_3_3-003 REF-12_3_1-010 REF-12_3_1-011 REF-12-006 PUB-2_1_5_1-003 REF-12_2-002 REF-12_3-001', 'citations')
        entries = []
        for p in self.refs:
            r = ref_parse(p.text)
            if not r: continue
            auth, yr, persons, sortkey = r
            abbr = re.match(r'^([A-Z][A-Za-z+\-&]*[A-Z])\s*\(', auth)
            n_auth = len(persons) if persons else 1
            etal = ' et al' in auth
            first = abbr.group(1) if abbr else (persons[0] if persons else re.split(r',|\s&\s|\sand\s|\(', auth)[0].strip().rstrip('.'))
            entries.append(dict(key=norm(first), yr=yr, n=n_auth + (4 if etal else 0), text=p.text, sec=self.refsec[id(p)],
                                persons=len(persons), etal=etal, sortkey=sortkey))
        cites = []
        CITE = re.compile(r"((?:[A-Z][\w’'\-]+)(?:\s(?:[A-Z][\w’'\-]+|de|da|van|von|del|of|the|and|&))*?(?:\set al\.)?)(?:,\s(?:eds?\.,\s)?|\s\()((?:\d{4}|n\.d\.)[a-z]?)(?=[\);,:.]|\s?\)|$)")
        texts = [(p.where, p.text) for p in self.paras if not self.refsec[id(p)] and not p.heading] + [('footnote ' + i, t) for i, _, t in self.footnotes]
        for where, t in texts:
            for m in CITE.finditer(t):
                name = re.sub(r'^(?:See|In|As|By|From|Under|Also|Following|cf\.)\s+', '', m.group(1))
                first = re.split(r'\s(?:et al\.|and|&)\s?', name)[0].strip().split(',')[0]
                cites.append(dict(where=where, raw=m.group(0), key=norm(first), yr=m.group(2).replace('n.d.', 'nd'),
                                  etal='et al.' in name, nnamed=1 + len(re.findall(r'\s(?:and|&)\s|,\s(?=[A-Z])', name)), ctx=t))
        ek = collections.defaultdict(list)
        for e in entries: ek[(e['key'], e['yr'])].append(e)
        # et al. with <= 3 authors; > 3 authors without et al.
        seen = set()
        for c in cites:
            es = ek.get((c['key'], c['yr']))
            if not es: continue
            e = es[0]
            if c['etal'] and e['n'] <= 3 and (c['raw'], 'a') not in seen:
                seen.add((c['raw'], 'a'))
                self.add('REF-12_3_1-007', 'citation_crossref', 'Apply', c['where'], f'"{c["raw"]}" uses et al. for a work with {e["n"]} author(s).', e['text'][:120])
            if not c['etal'] and e['n'] > 3 and (c['raw'], 'b') not in seen:
                seen.add((c['raw'], 'b'))
                self.add('REF-12_3_1-007', 'citation_crossref', 'Apply', c['where'], f'"{c["raw"]}" names authors of a work with more than three authors (use et al.).', e['text'][:120])
        # suffixes: same author+year without suffix while suffixed entries exist
        bykey = collections.defaultdict(set)
        for e in entries: bykey[(e['key'], e['yr'][:4])].add(e['yr'])
        for c in cites:
            yrs = bykey.get((c['key'], c['yr'][:4]))
            if yrs and len(yrs) > 1 and c['yr'] == c['yr'][:4]:
                self.add('REF-12_5_1-002', 'citation_crossref', 'Verify', c['where'], f'"{c["raw"]}" has no a/b suffix but the list has {sorted(yrs)}.')
        # order of citations within one parenthesis
        orders = collections.Counter()
        for where, t in texts:
            for grp in re.findall(r'\(([^()]*?\d{4}[a-z]?(?:;[^()]*?\d{4}[a-z]?)+)\)', t):
                parts = [x.strip() for x in grp.split(';')]
                yrs = [re.search(r'(\d{4})', x).group(1) if re.search(r'(\d{4})', x) else '9999' for x in parts]
                names = [norm(x) for x in parts]
                o = 'chronological' if yrs == sorted(yrs) else ('alphabetical' if names == sorted(names) else 'other')
                orders[o] += 1
                if o == 'other':
                    self.add('REF-12_3_1-006', 'citation_order', 'Verify', where, f'Citations neither chronological nor alphabetical: ({grp[:120]})')
        self.citation_orders = dict(orders)
        # quotations: page locator and block length
        for where, t in texts:
            for m in re.finditer(r'“([^”]{40,})”', t):
                q = m.group(1); nw = len(q.split())
                tail = t[m.end():m.end() + 80]
                if nw >= 8 and re.match(r'\s*\([^)]*\d{4}[a-z]?\)', tail) and not re.search(r'\bpp?\.\s*\d', tail[:80]) and 'Art' not in tail[:40]:
                    self.add('REF-12_3_1-002', 'quote_locator', 'Author', where, f'Quotation ({nw} words) cited without a page number: “{q[:60]}…”{tail[:40]}')
                if nw > 60:
                    self.add('REF-12_3_3-003', 'quote_block', 'Verify', where, f'Long quotation ({nw} words) run into the text: “{q[:60]}…”')
        # citation system: footnotes holding only a citation
        only = [i for i, _, t in self.footnotes if re.fullmatch(r"[\w’'\s,.&\-()]+?\d{4}[a-z]?\.(?:\s*;?.*\d{4}[a-z]?\.)?", t.strip()) and len(t.split()) < 25]
        if only:
            self.add('REF-12_3-001', 'citation_system', 'Info', 'footnotes', f'{len(only)} footnotes hold only an author–date citation (author–date system used inside notes).', 'Client layout; no change.')
        self.entries, self.cites = entries, cites

    # ------------------------------------------------------------ formatting
    def formatting(self):
        self.mark('ITA-9_2-001 ITA-9_2-002 ITA-9_3-001 REF-12_6-007 REF-12_6-009 ITA-9_1-009 CAP-8_2-006 ITA-9_1-001', 'formatting')
        bold_main = [p for p in self.main if p.where == 'body' and any(b for t, b, *_ in p.runs if t.strip())]
        for p in bold_main:
            self.add('ITA-9_2-002', 'formatting', 'Apply', 'body', f'Bold in running text: {"".join(t for t, b, *_ in p.runs if b)[:60]}')
        # reference entries: bold author names consistent; italic title present
        bolded = [p for p in self.refs if p.runs and p.runs[0][1]]
        if bolded and len(bolded) != len(self.refs):
            for p in self.refs:
                if not (p.runs and p.runs[0][1]):
                    self.add('ITA-9_2-001', 'formatting', 'Apply', 'reference list', f'Author name not bold (others are): {p.text[:70]}')
        for p in self.refs:
            if not any(i for t, b, i, *_ in p.runs if t.strip()) and not re.search(r'\bv\.\s', p.text):
                self.add('REF-12_6-007', 'reference_format', 'Verify', 'reference list', f'No italic title: {p.text[:90]}')
            if any(b for t, b, *_ in p.runs[1:] if t.strip() and len(t.strip()) > 3) and p.runs and p.runs[0][1]:
                tail_b = [t for t, b, *_ in p.runs[1:] if b and t.strip()]
                if tail_b and not all(re.match(r'^[\s.,&]*$', x) or x.strip().endswith('.') and len(x) < 60 for x in tail_b[:1]):
                    pass
        # et al. italic (decision 18) and legal cases italic
        for p in self.paras + [None]:
            if p is None: break
            for t, b, i, u, l in p.runs:
                if 'et al.' in t and not i:
                    self.add('ITA-9_1-001', 'formatting', 'Apply', p.where, f'"et al." not italic: {p.text[:70]}'); break
        for p in self.main:
            for m in re.finditer(r"\b([A-Z][\w’'()\- ]{2,60} v\. [A-Z][\w’'()\- ]{2,60})", p.text):
                seg = m.group(1); off = m.start(); pos = 0; ital = True
                for t, b, i, u, l in p.runs:
                    if pos + len(t) > off and pos < off + len(seg) and t.strip() and not i: ital = False
                    pos += len(t)
                if not ital: self.add('ITA-9_1-009', 'formatting', 'Apply', p.where, f'Legal case name not italic: {seg[:70]}')
        # hyperlinks
        for p in self.paras:
            if p.style.lower().startswith('toc'): continue
            for t, b, i, u, l in p.runs:
                if l and t.strip() and not u and not re.match(r'^\s*(https?://|www\.)', t):
                    self.add('ITA-9_3-001', 'formatting', 'Verify', p.where, f'Hyperlinked text not underlined: {t[:60]}'); break

    # ------------------------------------------------------------ headings
    def headings(self):
        self.mark('CAP-8_1-001 PUB-2_2_3-001 PUB-2_2_3-003 PUB-2_2_3-004 NOT-11_1-004 PUN-5_7-007', 'headings')
        levels = sorted({p.heading for p in self.paras if p.heading and p.where == 'body' and p.text})
        body_levels = [l for l in levels if l > 1] if 1 in levels and sum(1 for p in self.paras if p.heading == 1) <= 1 else levels
        if len(body_levels) > 4:
            self.add('PUB-2_2_3-001', 'heading_levels', 'Author', 'body', f'{len(body_levels)} heading levels in use: {body_levels}')
        caps_mid = collections.Counter(); low = collections.Counter()
        for p in self.main:
            for s in re.split(r'(?<=[.!?:])\s+', p.text):
                ws = s.split()[1:]
                for w in ws:
                    w2 = re.sub(r'[^\w’\-]', '', w)
                    if w2[:1].isupper(): caps_mid[w2.lower()] += 1
                    elif w2[:1].islower(): low[w2.lower()] += 1
        bodytext = ' '.join(p.text for p in self.main)
        for p in self.paras:
            if not p.heading or not p.text: continue
            if p.footnotes: self.add('NOT-11_1-004', 'note_indicators', 'Verify', 'heading', f'Note indicator in heading: {p.text[:70]}')
            if re.search(r'[.;]$', p.text.strip()) and not re.search(r'\bet al\.$|\bn\.d\.$', p.text.strip()):
                self.add('PUN-5_7-007', 'heading_case', 'Apply', 'heading', f'Full stop at end of heading: {p.text[:70]}')
            words = re.sub(r'^(?:Section\s+\d+\.|[A-Z]\.|\d+(?:\.\d+)*\.?|Step\s+\d+\.|Annex\s+\d+\.)\s*', '', p.text.strip()).split()
            after_colon = False
            for k, w in enumerate(words[1:], 1):
                w2 = re.sub(r'[^\w’\-]', '', w)
                if words[k - 1].endswith((':', '–')): continue
                if w2[:1].isupper() and not w2.isupper() and not re.match(r'^[A-Z][a-z]+[A-Z]', w2):
                    # proper name: a window of 3+ heading words around this one occurs verbatim in the body text
                    proper = any(' '.join(re.sub(r'[,;:]+$', '', x) for x in words[a:b]) in bodytext for a in range(max(0, k - 6), k + 1)
                                 for b in range(max(k + 1, a + 3), min(len(words), a + 9) + 1))
                    if not proper and low[w2.lower()] > caps_mid[w2.lower()] and w2.lower() not in ('indigenous', 'peoples', 'peoples’'):
                        self.add('CAP-8_1-001', 'heading_case', 'Apply', 'heading', f'Capital not used elsewhere mid-sentence: "{w2}" in "{p.text[:70]}"'); break
        # pseudo-headings: short Normal paragraph, no terminal punctuation, followed by text
        ps = self.main
        for k, p in enumerate(ps[:-1]):
            t = p.text.strip()
            if p.numbered or not t or len(t.split()) > 12 or re.search(r'[.:;,?!]$', t) or LABEL.match(t.replace(' ', ' ')) or SRC.match(t): continue
            if t.startswith(('http', '[')) or re.match(r'^[A-Z]{2,}[^a-z]*:', t): continue
            nxt = ps[k + 1]
            if nxt.text and len(nxt.text.split()) > 15:
                self.add('PUB-2_2_3-004', 'heading_styles', 'Verify', 'body', f'Possible heading without a heading style: "{t[:70]}"')

    # ------------------------------------------------------------ lists
    def lists(self):
        self.mark('PUN-5_9-001 PUN-5_9-002 PUN-5_9-003 PUN-5_9-004 PUN-5_9-005 PUN-5_9_1-001 PUN-5_9_1-002 PUN-5_9_1-003', 'lists')
        groups = []; cur = []
        for p in self.paras:
            if p.numbered and p.text and not p.heading and not self.refsec[id(p)]:
                if cur and cur[-1][0].where != p.where: groups.append(cur); cur = []
                cur.append((p, self.paras.index(p)))
            elif p.text:
                if cur: groups.append(cur); cur = []
        if cur: groups.append(cur)
        for g in groups:
            items = [p.text.strip() for p, _ in g]
            if len(items) < 2: continue
            lead_i = g[0][1] - 1
            lead = next((self.paras[k] for k in range(lead_i, -1, -1) if self.paras[k].text), None)
            ends = [('.' if t.endswith('.') else ';' if t.endswith(';') else ';and' if t.endswith('; and') or t.endswith('; or') else ',' if t.endswith(',') else ':' if t.endswith(':') else '-') for t in items]
            sentences = all(re.search(r'[.!?]["”’)]?$', t) and len(t.split()) > 6 and t[:1].isupper() for t in items)
            short = all(len(t.split()) <= 3 for t in items)
            caps = {t[:1].isupper() for t in items}
            pattern_ok = (sentences or short and set(ends) == {'-'} or
                          (all(e in (';', ';and') for e in ends[:-1]) and ends[-1] == '.' and ends[-2:-1] in (['; and'.replace(' ', '')], [';and']) ) or
                          (all(e in (';',) for e in ends[:-2]) and ends[-2] == ';and' and ends[-1] == '.'))
            if not pattern_ok:
                self.add('PUN-5_9-005', 'list_format', 'Verify', g[0][0].where, f'List of {len(items)} items, endings {"".join(e if e != ";and" else "&" for e in ends)} (first: "{items[0][:50]}")',
                         'FAOSTYLE §5.9.1: complete sentences → capital + full stop; otherwise lower case, ";" … "; and" … "."')
            label_like = lead is not None and len(lead.text.split()) <= 6 and not re.search(r'[.;,]$', lead.text.strip())
            def cell(q):
                a = q.el.getparent()
                while a is not None and a.tag not in (W + 'tc', W + 'txbxContent'): a = a.getparent()
                return a
            if lead is not None and cell(lead) is not cell(g[0][0][0] if isinstance(g[0][0], tuple) else g[0][0]): lead = None  # e.g. a box ends just before the list
            if lead is not None and not lead.numbered and not lead.text.rstrip().endswith(':') and not lead.heading and not label_like:
                self.add('PUN-5_9-002', 'list_format', 'Verify', g[0][0].where, f'Lead-in does not end with a colon: "…{lead.text[-60:]}"')

    # ------------------------------------------------------------ notes
    def notes(self):
        self.mark('NOT-11_1-023 NOT-11_1-016 PUB-2_2_4-001 NOT-11_1-001 NOT-11_1-002 NOT-11_1-008 NOT-11_3_1-001 NOT-11_3_1-003', 'notes')
        for i, ps, t in self.footnotes:
            first = ps[0] if ps else None
            if first is not None:
                txt = ''; seen = False
                for r in first.iter(W + 'r'):
                    if r.find(W + 'footnoteRef') is not None: seen = True; continue
                    if seen: txt += ''.join(x.text or '' for x in r.iter(W + 't'))
                if seen and txt and not txt.startswith((' ', '\t')):
                    self.add('NOT-11_1-023', 'note_indicators', 'Apply', f'footnote {i}', f'No space after the note number: "{txt[:40]}"')
            if len(t.split()) > 80:
                self.add('PUB-2_2_4-001', 'footnote_length', 'Verify', f'footnote {i}', f'Footnote of {len(t.split())} words: {t[:60]}')
        for p in self.paras:
            if not p.footnotes: continue
            # character before each footnote reference
            pos = 0
            for r in p.el.iter(W + 'r'):
                if r.find(W + 'footnoteReference') is not None:
                    before = ''.join(t for t, *_ in p.runs)[:pos]
                    after = ''
                    nxt = r.getnext()
                    while nxt is not None and not after:
                        after = ''.join(x.text or '' for x in nxt.iter(W + 't')); nxt = nxt.getnext()
                    nx = after.lstrip()[:1]
                    if before and (before[-1:].isalnum() or before[-1:] in ')]’”"\'') and nx and nx in '.,;:!?':  # also "(2022)²." (10 Nov 2026)
                        self.add('NOT-11_1-016', 'note_indicators', 'Apply', p.where, f'Note indicator before punctuation: "…{before[-30:]}[n]{after[:5]}"')
                    elif before and before[-1:] in '.;:!?' and nx and nx in '.,;:!?':
                        self.add('NOT-11_1-016', 'note_indicators', 'Apply', p.where, f'Punctuation on both sides of the note indicator: "…{before[-30:]}[n]{after[:5]}"', 'Delete the punctuation after the indicator.')
                    elif before[-1:].isspace():
                        self.add('NOT-11_1-016', 'note_indicators', 'Apply', p.where, f'Space before the note indicator: "…{before[-30:]}[n]{after[:5]}"', 'Delete the space; the indicator follows the word or punctuation directly.')
                else:
                    pos += len(''.join(x.text or '' for x in r.iter(W + 't')))

    # ------------------------------------------------------------ consistency
    def consistency(self):
        self.mark('SPL-4-008 WRT-3_1-010 CAP-8_2-002 NUM-10-007 PUB-2_1_5_1-013 PUN-5_6-005', 'consistency')
        text = ' '.join(p.text for p in self.paras if not self.refsec[id(p)]) + ' ' + ' '.join(t for _, _, t in self.footnotes)
        words = re.findall(r"[A-Za-z][A-Za-z’'\-]+", text)
        lw = collections.Counter(w.lower() for w in words)
        bigr = collections.Counter(' '.join(x).lower() for x in zip(words, words[1:]))
        for w, n in lw.items():
            if '-' in w and w.count('-') == 1:
                a, b = w.split('-')
                if len(a) < 2 or len(b) < 2: continue
                closed = lw.get(a + b, 0); spaced = bigr.get(f'{a} {b}', 0)
                if closed:
                    self.add('SPL-4-008', 'consistency', 'Verify', 'text', f'"{w}" ({n}) and "{a+b}" ({closed})')
                spaced = len(re.findall(rf'\b{re.escape(a)}[ \u00a0]+{re.escape(b)}\b', text, re.I))  # a real space, not an en dash
                dashed = len(re.findall(rf'\b{re.escape(a)}\u2013{re.escape(b)}\b', text, re.I))
                if dashed:
                    self.add('SPL-4-008', 'consistency', 'Apply', 'text', f'"{w}" ({n}) and "{a}\u2013{b}" ({dashed}): hyphen and en dash for the same compound')
                if spaced and not re.match(r'^(non|co|self|multi|cross|well|long|short|large|small|high|low|full|part|decision|land|rights|human|state|community|indigenous|peoples)$', a):
                    # FAOSTYLE: open as a noun, hyphenated before a noun. Pass silently when the usage follows that pattern.
                    STOP = r'(?:and|or|is|are|was|were|that|which|in|of|for|to|with|by|as|at|on|should|must|may|can|will|has|have|between|among|under)\b'
                    hy_attr = [bool(re.match(r'\s+(?!' + STOP + r')[A-Za-z]', text[m.end():m.end() + 30])) for m in re.finditer(rf'\b{re.escape(w)}\b', text, re.I)]
                    sp_attr = [bool(re.match(r'\s+(?!' + STOP + r')[a-z]{4,}(?:s|ion|ment|ments|ions|ies|ity|ers|ure|ures|ance|ence|ship|ships|ing|ings|ts|ks|es)\b', text[m.end():m.end() + 30]))
                               for m in re.finditer(rf'\b{re.escape(a)}[ \u00a0]+{re.escape(b)}\b', text, re.I)]
                    if all(hy_attr) and not any(sp_attr): continue
                    self.add('SPL-4-008', 'consistency', 'Verify', 'text', f'"{w}" ({n}) and "{a} {b}" ({spaced}) — check: open as a noun, hyphenated before a noun')
        # capitalization of the same word mid-sentence
        mid = collections.defaultdict(collections.Counter)
        for p in self.main + [x for x in self.paras if '/table' in x.where]:
            for s in re.split(r'(?<=[.!?:])\s+', p.text):
                for w in s.split()[1:]:
                    w2 = re.sub(r'[^\w’\-]', '', w)
                    if w2 and w2[0].isalpha(): mid[w2.lower()][w2[0].isupper()] += 1
        for w in ('state', 'states', 'guide', 'government', 'governments', 'parties', 'annex', 'section', 'convention', 'declaration', 'guidelines', 'member', 'south', 'north', 'global'):
            c = mid.get(w)
            if c and c[True] and c[False]:
                self.add('SPL-4-008', 'consistency', 'Verify', 'text', f'"{w}" capitalized {c[True]}× and lower case {c[False]}× mid-sentence')
        for p in self.main:
            if len(re.findall(r'\s–\s', p.text)) >= 4:
                self.add('PUN-5_6-005', 'paragraph_dash_count', 'Verify', p.where, f'{len(re.findall(r"\s–\s", p.text))} spaced en dashes in one paragraph: {p.text[:60]}')

    # ------------------------------------------------------------ references
    def references(self):
        self.mark('PUB-2_1_5_1-007 PUB-2_1_5_1-012 REF-12_5_1-001 PUN-5_7-003 REF-12_6-025 PUB-2_1_5_1-006 PUB-2_1_5_1-010 REF-12_5_1-004 REF-12_6-001', 'references')
        for sec in ('refs', 'further'):
            es = [e for e in getattr(self, 'entries', []) if e['sec'] == sec]
            keys = [e['sortkey'] for e in es]
            for a, b in zip(keys, keys[1:]):
                if (a[0] > b[0]) or (a[0] == b[0] and a[1] > b[1] and a[1] != '?'):
                    self.add('REF-12_5_1-001', 'reference_order', 'Apply', 'reference list', f'Out of order: "{a[0]} {a[1]}" before "{b[0]} {b[1]}"')
        # retro row 21 (VGGT D116b, D121.1; FAOSTYLE §12): up to ten authors, all of them; more than ten, the first seven + et al.
        self.mark('REF-12-authors', 'reference_authors', 'author lists: all up to ten, first seven + et al. above ten')
        for e in getattr(self, 'entries', []):
            if e['etal'] and e['persons'] and e['persons'] != 7:
                self.add('REF-12-authors', 'reference_authors', 'Verify', 'reference list',
                         f'{e["persons"]} name(s) before "et al.": {e["text"][:90]}',
                         'Up to ten authors: name all of them; more than ten: the first seven and "et al." (FAOSTYLE §12). Names from Crossref or the DOI record.')
            elif not e['etal'] and e['persons'] > 10:
                self.add('REF-12-authors', 'reference_authors', 'Verify', 'reference list',
                         f'{e["persons"]} authors listed in full: {e["text"][:90]}', 'More than ten authors: the first seven and "et al." (FAOSTYLE §12).')
        for p in self.refs:
            t = p.text.strip()
            if not t.endswith('.') and not re.search(r'(https?://\S+|\])$', t):
                self.add('PUN-5_7-003', 'reference_format', 'Apply', 'reference list', f'Entry does not end with a full stop: …{t[-50:]}')
            if re.search(r'https?://', t) and 'doi.org' not in t and '[Cited' not in t and '[Access date' not in t and re.search(r'\bIn:\s', t):
                self.add('REF-12_6-025', 'reference_format', 'Verify', 'reference list', f'Web page without [Cited …] date: {t[:80]}')
        heads = [p.text.strip().lower() for p in self.paras if p.heading]
        if 'further reading' in heads and 'bibliography' not in heads:
            self.add('PUB-2_1_5_1-010', 'bibliography_structure', 'Apply', 'reference list', 'Further reading without an overall "Bibliography" title.')

    # ------------------------------------------------------------ letters after the year, notes against the list
    def _note_refs(self):
        """[(note id, paragraph element, author string, year, text after the year, italic flags)] for each full reference in a note.
        A full reference is "Author. Year. Title ..."; the full stop before the year keeps prose ("... until 2020. It ...") out."""
        out = []
        for i, ps, _ in self.footnotes:
            for p in ps:
                r = after_year(runs_of(p))
                if r: out.append((i, p) + r)
        return out

    def reference_letters(self):
        """Retro R2 row 4 (FAO27112026 F3, F4; FAOSTYLE 12.5.1): 2024a is the work cited first, notes included in reading
        order; an uncited work (Further reading) comes after the cited ones."""
        self.mark('REF-12_5_1-letters', 'reference_letters', 'letters after the year follow the order of first citation')
        entries = getattr(self, 'entries', [])
        groups = collections.defaultdict(list)
        for e in entries:
            base, letter = split_year(e['yr'])
            # works cited as "Name et al." share their letters whatever the co-authors are
            if letter: groups[((e['key'], 'et al.') if e['n'] > 3 else e['sortkey'][0], base)].append((letter, e))
        groups = {k: g for k, g in groups.items() if len(g) > 1}
        if not groups: return
        note = {i: t for i, _, t in self.footnotes}
        noterefs = collections.defaultdict(list)
        for i, _, auth, yr, *_ in self._note_refs():
            noterefs[i].append((author_key(auth)[1], yr))
        first = {}

        def cite(name, yr, where):
            for g in groups.values():
                for _, e in g:
                    if e['yr'] == yr and name in (e['key'], e['sortkey'][0]): first.setdefault(id(e), (len(first), where))

        def text_cites(t):
            for m in LETTER_CITE.finditer(t):
                name = re.sub(r'^(?:See|In|As|By|From|Under|Also|Following|cf\.)\s+', '', m.group(1))
                key = norm(re.split(r'\s(?:et al\.|and|&)\s?', name)[0].strip().split(',')[0]); base = ''
                for y in re.findall(r'(?:\d{4}|n\.d\.)[a-z]?|\b[a-z]\b', m.group(2)):
                    if len(y) > 1: y = y.replace('n.d.', 'nd'); base = split_year(y)[0]
                    else: y = base + y
                    yield m.start(), key, y

        for p in self.paras:
            if self.refsec[id(p)] or p.style.lower().startswith('toc'): continue
            ev = [(pos, 0, key, yr, p.where) for pos, key, yr in text_cites(''.join(t for t, *_ in p.runs))]
            for pos, i in note_positions(p.el):
                ev += [(pos, 1, key, yr, f'note {self.note_no(i)}') for key, yr in noterefs.get(i, [])]
                ev += [(pos, 1, key, yr, f'note {self.note_no(i)}') for _, key, yr in text_cites(note.get(i, ''))]
            for _, _, key, yr, where in sorted(ev, key=lambda x: x[:2]): cite(key, yr, where)
        for (_, base), g in groups.items():
            g.sort(key=lambda x: x[0])
            want = sorted(g, key=lambda x: first.get(id(x[1]), (len(first), ''))[0])  # stable: uncited last, in their present order
            if want == g: continue
            say = lambda e: f'first cited in {first[id(e)][1]}' if id(e) in first else 'not cited'
            now = '; '.join(f'{e["yr"]} {say(e)}' for _, e in g)
            fix = '; '.join(f'{old}: {e["text"].split(". ", 2)[-1][:45]}' for (old, _), (_, e) in zip(g, want))
            self.add('REF-12_5_1-letters', 'reference_letters', 'Verify', 'reference list',
                     f'Letters do not follow the order of first citation: {g[0][1]["text"].split(". ")[0][:60]} {now}',
                     f'Order by first citation, cited before uncited: {fix}. Change the notes, the citations and the list order with it.')

    def note_no(self, fid):
        """The number the reader sees: the position of the note's first mark in the body (the id when it has none)."""
        if not hasattr(self, '_nn'):
            self._nn = {}
            for r in self.doc.iter(W + 'footnoteReference'): self._nn.setdefault(r.get(W + 'id'), len(self._nn) + 1)
        return self._nn.get(fid, fid)

    def notes_vs_list(self):
        """Retro R2 row 5 (FAO27112026 F1, F5): a full reference in a note says the same as its list entry: author, title,
        italic part, year, place and publisher. The web address and the [Cited ...] date are not compared."""
        self.mark('REF-note-list', 'notes_vs_list', 'full references in notes against the reference list')
        if not self.refs: return
        lst = []
        for p in self.refs:
            r = after_year(p.runs)
            if r: lst.append((author_key(r[0])[1],) + r)
        if not lst: return
        sq = lambda s: re.sub(r'\s+', ' ', s).strip(' .,;')
        start = next(k for k, p in enumerate(self.paras) if p is self.refs[0])
        other = [sq(p.text).lower() for p in self.paras[start:] if not self.refsec[id(p)] and p.text]  # e.g. a Legal instruments list
        for i, _, auth, yr, txt, ital in self._note_refs():
            where = f'note {self.note_no(i)}'; key = author_key(auth)[1]
            title = lambda t, fl: sq(ital_span(t, fl)[1] or t).lower()
            mine = title(txt, ital)
            same = [x for x in lst if x[0] == key]
            hit = next((x for x in same if x[2] == yr and title(x[3], x[4]) == mine), None) \
                or next((x for x in same if sq(x[3]).lower() == sq(txt).lower()), None) \
                or next((x for x in same if x[2] == yr), None) \
                or next((x for x in lst if title(x[3], x[4]) == mine), None)
            if hit is None:
                if not any(mine in o for o in other):
                    self.add('REF-note-list', 'notes_vs_list', 'Verify', where, f'Reference in the note has no entry in the list: {auth}. {yr}. {txt[:120]}',
                             'Add the entry, or correct the author or year.')
                continue
            _, lauth, lyr, ltxt, lital = hit
            diffs = []
            if sq(auth) != sq(lauth): diffs.append(('author', auth, lauth))
            if yr != lyr: diffs.append(('year', yr, lyr))
            head, span, tail = ital_span(ltxt, lital)
            a = txt.find(span) if span else -1
            if a >= 0:
                if sq(txt[:a]) != sq(head): diffs.append(('title', txt[:a], head))
                if sq(txt[a + len(span):]) != sq(tail): diffs.append(('place and publisher', txt[a + len(span):], tail))
            elif sq(txt) != sq(ltxt):
                diffs.append(('title or publisher', txt, ltxt))
            it, lit = (sq(''.join(c for c, f in zip(t, fl) if f)) for t, fl in ((txt, ital), (ltxt, lital)))
            if it != lit and a >= 0: diffs.append(('italic part', it, lit))
            if diffs:
                self.add('REF-note-list', 'notes_vs_list', 'Verify', where, f'{auth[:40]}. {yr}: ' + '; '.join(
                    f'{k}: note "{cut(sq(x))}", list "{cut(sq(y))}"' for k, x, y in diffs), 'The note and its list entry must agree; check which one is right.')

    # ------------------------------------------------------------ settings / ToC
    def settings_toc(self):
        self.mark('PUN-5_8-003 PUB-2_1_3_4-002', 'settings/ToC')
        if self.settings is not None:
            ah = self.settings.find(W + 'autoHyphenation')
            if ah is not None and ah.get(W + 'val') not in ('0', 'false'):
                self.add('PUN-5_8-003', 'docx_settings', 'Apply', 'settings', 'Automatic hyphenation is on.')
        toc = [p for p in self.paras if p.style.lower().startswith('toc')]
        if toc:
            heads = {re.sub(r'\s+', ' ', p.text.strip()) for p in self.paras if p.heading in (2, 3) and p.text}
            entries = [re.sub(r'\s+', ' ', re.sub(r'\t?\d+$', '', p.text)).strip() for p in toc if p.style.lower() not in ('toc heading',) and p.text.strip().lower() not in ('table of contents', 'contents')]
            for h in heads:
                if not any(e.startswith(h[:40]) for e in entries):
                    self.add('PUB-2_1_3_4-002', 'toc_consistency', 'Apply', 'contents', f'Heading not in the table of contents: "{h[:70]}"', 'Update the ToC field (F9).')
            for e in entries:
                if e and not any(e.startswith(h[:40]) or h.startswith(e[:40]) for h in heads | {re.sub(r'\s+', ' ', p.text.strip()) for p in self.paras if p.heading}):
                    self.add('PUB-2_1_3_4-002', 'toc_consistency', 'Apply', 'contents', f'ToC entry with no matching heading: "{e[:70]}"', 'Update the ToC field (F9).')

    # ------------------------------------------------------------ stray run formatting in running text
    def run_format(self):
        """Direct size, colour or character spacing that differs from the running text around it.
        Scope: top-level body paragraphs between the first heading and Bibliography/References."""
        self.mark('DLV-runformat', 'run_format', 'font size, colour and character spacing consistency in running text')
        body = self.doc.find(W + 'body')
        def txt(p): return ''.join(t.text or '' for t in p.iter(W + 't'))
        def sty(p):
            e = p.find(W + 'pPr/' + W + 'pStyle'); return e.get(W + 'val') if e is not None else 'Normal'
        tops = [c for c in body if c.tag == W + 'p']
        try: start = next(i for i, p in enumerate(tops) if sty(p).lower().startswith('heading') and txt(p).strip())
        except StopIteration: return
        end = next((i for i, p in enumerate(tops) if i > start and sty(p).lower().startswith('heading') and re.match(r'^(Bibliography|References)\b', txt(p).strip())), len(tops))
        scope = [p for p in tops[start:end] if not re.match(r'(?i)heading|caption|toc|title', sty(p)) and txt(p).strip()]
        def runs(p):
            for r in p.iter(W + 'r'):
                a = r.getparent(); ok = True
                while a is not p:
                    if a.tag in (W + 'txbxContent', MC + 'Fallback'): ok = False; break
                    a = a.getparent()
                if ok: yield r
        size = collections.Counter(); colour = collections.Counter()
        for p in scope:
            for r in runs(p):
                n = len(''.join(t.text or '' for t in r.iter(W + 't')))
                e = r.find(W + 'rPr/' + W + 'sz'); size[e.get(W + 'val') if e is not None else None] += n
                c = r.find(W + 'rPr/' + W + 'color'); colour[(c.get(W + 'val') if c is not None else 'auto').replace('000000', 'auto')] += n
        dom_size = size.most_common(1)[0][0] if size else None
        total = sum(colour.values()) or 1
        flagged = []
        for p in scope:
            odd = set()
            for r in runs(p):
                rp = r.find(W + 'rPr')
                if rp is None or not ''.join(t.text or '' for t in r.iter(W + 't')): continue
                e = rp.find(W + 'sz'); c = rp.find(W + 'color'); sp = rp.find(W + 'spacing')
                if e is not None and e.get(W + 'val') != dom_size: odd.add(f'size {int(e.get(W + "val")) / 2:g} pt')
                cv = (c.get(W + 'val') if c is not None else 'auto').replace('000000', 'auto')
                if cv != 'auto' and colour[cv] / total < 0.05: odd.add(f'colour {cv}')  # a colour used as a deliberate label style is common
                if sp is not None and sp.get(W + 'val') != '0': odd.add('condensed/expanded spacing')
            if odd: flagged.append((p, frozenset(odd)))
        # a repeated label design (same formatting on 3+ paragraphs that open with the same word, e.g. "Objective.") is deliberate
        pattern = collections.Counter((sig, (txt(p).split() or [''])[0]) for p, sig in flagged)
        for p, sig in flagged:
            if pattern[(sig, (txt(p).split() or [''])[0])] >= 3:
                self.add('DLV-runformat', 'run_format', 'Info', 'body', f'Label design kept ({", ".join(sorted(sig))}): {txt(p)[:60]}')
            else:
                self.add('DLV-runformat', 'run_format', 'Apply', 'body', f'Direct formatting differs from the running text ({", ".join(sorted(sig))}): {txt(p)[:60]}',
                         'Remove the direct formatting (tools: run_format_normalise.py).')

    # ------------------------------------------------------------ footnote text format
    def footnote_format(self):
        """One size and one font for all footnote text (edited notes often lose the 8 pt direct size and fall back
        to the style's 10 pt or Normal's 12 pt; theme fonts such as Aptos creep in). Fix: footnote_format.py."""
        self.mark('DLV-footnoteformat', 'footnote_format', 'size and font consistency across footnotes')
        if self.fn is None: return
        st = etree.fromstring(self.z.read('word/styles.xml'))
        sty = {x.get(W + 'styleId'): x for x in st.findall(W + 'style')}
        dd = st.find(W + 'docDefaults/' + W + 'rPrDefault/' + W + 'rPr/' + W + 'sz')
        def ssz(sid, depth=0):
            x = sty.get(sid)
            if x is None or depth > 10: return dd.get(W + 'val') if dd is not None else '20'
            e = x.find(W + 'rPr/' + W + 'sz')
            if e is not None: return e.get(W + 'val')
            b = x.find(W + 'basedOn'); return ssz(b.get(W + 'val'), depth + 1) if b is not None else (dd.get(W + 'val') if dd is not None else '20')
        per = []; size = collections.Counter(); font = collections.Counter()
        for n in self.fn.findall(W + 'footnote'):
            if int(n.get(W + 'id')) < 1: continue
            sizes, fonts = collections.Counter(), collections.Counter()
            for p in n.findall(W + 'p'):
                ps = p.find(W + 'pPr/' + W + 'pStyle'); psid = ps.get(W + 'val') if ps is not None else 'Normal'
                for r in p.iter(W + 'r'):
                    t = ''.join(x.text or '' for x in r.findall(W + 't'))
                    rs = r.find(W + 'rPr/' + W + 'rStyle')
                    if not t.strip() or (rs is not None and 'FootnoteReference' in rs.get(W + 'val', '')): continue
                    e = r.find(W + 'rPr/' + W + 'sz'); v = e.get(W + 'val') if e is not None else ssz(psid)
                    f = r.find(W + 'rPr/' + W + 'rFonts')
                    fv = (f.get(W + 'ascii') or ('theme' if any('heme' in a for a in f.attrib) else 'style')) if f is not None else 'style'
                    sizes[v] += len(t); fonts[fv] += len(t); size[v] += len(t); font[fv] += len(t)
            per.append((n.get(W + 'id'), sizes, fonts))
        if not size: return
        dsz, dft = size.most_common(1)[0][0], font.most_common(1)[0][0]
        for nid, sizes, fonts in per:
            odd = [f'{int(k) / 2:g} pt' for k in sizes if k != dsz] + [f'font {k}' for k in fonts if k != dft]
            if odd:
                self.add('DLV-footnoteformat', 'footnote_format', 'Apply', f'footnote id {nid}',
                         f'Footnote text differs from the other notes ({", ".join(odd)}; most notes: {int(dsz) / 2:g} pt, {dft})',
                         'Run footnote_format.py.')

    # ------------------------------------------------------------ delivery extras (final check, 10 Nov 2026)
    def delivery_extras(self):
        """Things the independent final check found that no other check looked for:
        numbered reference lists, highlighting, paragraphs starting with a space or a lower-case
        sentence fragment outside a list, footnote paragraphs in different styles."""
        self.mark('DLV-extras', 'delivery_extras', 'numbered reference list, highlighting, leading spaces, fragments, note styles')
        body = self.doc.find(W + 'body')
        def txt(p): return ''.join(t.text or '' for t in p.iter(W + 't'))
        def sty(p):
            e = p.find(W + 'pPr/' + W + 'pStyle'); return e.get(W + 'val') if e is not None else 'Normal'
        tops = [c for c in body if c.tag == W + 'p']
        inrefs = False; numbered = 0
        for p in tops:
            t = txt(p).strip(); sv = sty(p)
            if sv.lower().startswith('heading') and re.match(r'^(Bibliography|References|Further reading)$', t):
                inrefs = True; continue
            if inrefs and sv.lower().startswith('heading'):
                inrefs = False
            if inrefs and t and p.find(W + 'pPr/' + W + 'numPr') is not None:
                numbered += 1
        if numbered:
            self.add('DLV-extras', 'delivery_extras', 'Apply', 'references', f'{numbered} reference entries carry list numbering (FAOSTYLE 12.5: unnumbered, alphabetical)',
                     'Remove the numbering; keep a hanging indent.')
        hl = [txt(r.getparent().getparent()) if r.getparent().getparent() is not None else '' for r in body.iter(W + 'highlight')]
        if hl:
            self.add('DLV-extras', 'delivery_extras', 'Apply', 'body', f'{len(hl)} highlighted runs left in the text', 'Remove the highlighting (or ask what it marks).')
        for p in tops:
            raw = txt(p)
            if not raw.strip():
                continue
            listed = p.find(W + 'pPr/' + W + 'numPr') is not None or 'List' in sty(p)
            if raw[0] == ' ':
                self.add('DLV-extras', 'delivery_extras', 'Apply', 'body', f'Paragraph starts with a space: "{raw[:60]}"', 'Delete the leading space.')
            elif not listed and re.match(r'^[a-z]', raw.strip()) and not sty(p).lower().startswith(('toc', 'caption')) and not re.match(r'^(e\.g\.|i\.e\.|et al)', raw.strip()):
                self.add('DLV-extras', 'delivery_extras', 'Verify', 'body', f'Paragraph outside a list starts in lower case (fragment?): "{raw[:60]}"', 'Check the sentence is complete.')
            elif not listed and re.match(r'^(Ensuring|Providing|Establishing|Promoting|Supporting|Including)\b', raw.strip()) and not re.search(r'\b(is|are|was|were|should|must|can|will|may|has|have)\b', raw.split('.')[0]):
                self.add('DLV-extras', 'delivery_extras', 'Verify', 'body', f'Paragraph outside a list may lack a main verb: "{raw[:60]}"', 'Check the sentence is complete.')
        if self.fn is not None:
            styles = collections.Counter()
            for n in self.fn.findall(W + 'footnote'):
                if int(n.get(W + 'id')) < 1: continue
                for p in n.findall(W + 'p'):
                    e = p.find(W + 'pPr/' + W + 'pStyle'); styles[e.get(W + 'val') if e is not None else 'Normal'] += 1
            if len(styles) > 1:
                self.add('DLV-extras', 'delivery_extras', 'Apply', 'notes', f'Footnote paragraphs use several styles: {dict(styles)}', 'Give every note paragraph the Footnote Text style.')

    # ------------------------------------------------------------ visibility (text colour vs shading)
    def visibility(self):
        """Text that cannot be read: run colour (direct, else style chain) too close to the paragraph or cell shading.
        Catches headings whose white text was stripped while the coloured bar stayed (Annex 4, 10 Nov 2026)."""
        self.mark('DLV-visibility', 'visibility', 'text colour against shading; white or near-invisible text')
        st = etree.fromstring(self.z.read('word/styles.xml'))
        sty = {s.get(W + 'styleId'): s for s in st.findall(W + 'style')}
        def style_color(sid, depth=0):
            s = sty.get(sid)
            if s is None or depth > 10: return None
            c = s.find(W + 'rPr/' + W + 'color')
            if c is not None and c.get(W + 'val') not in (None, 'auto'): return c.get(W + 'val')
            b = s.find(W + 'basedOn')
            return style_color(b.get(W + 'val'), depth + 1) if b is not None else None
        def lum(h):
            try: rgb = [int(h[i:i + 2], 16) / 255 for i in (0, 2, 4)]
            except Exception: return None
            rgb = [c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4 for c in rgb]
            return 0.2126 * rgb[0] + 0.7152 * rgb[1] + 0.0722 * rgb[2]
        def ratio(a, b):
            la, lb = lum(a), lum(b)
            if la is None or lb is None: return 21
            hi, lo = max(la, lb), min(la, lb); return (hi + 0.05) / (lo + 0.05)
        for p in self.doc.iter(W + 'p'):
            fill = None
            shd = p.find(W + 'pPr/' + W + 'shd')
            if shd is not None and shd.get(W + 'fill') not in (None, 'auto'): fill = shd.get(W + 'fill')
            else:
                tc = p.getparent()
                if tc is not None and tc.tag == W + 'tc':
                    cs = tc.find(W + 'tcPr/' + W + 'shd')
                    if cs is not None and cs.get(W + 'fill') not in (None, 'auto'): fill = cs.get(W + 'fill')
            if fill is None:  # text box: the shape's fill is the background (DrawingML, or VML in the Fallback copy)
                a = p.getparent()
                while a is not None:
                    tag = etree.QName(a).localname
                    if tag == 'wsp':
                        f = a.find('.//{http://schemas.microsoft.com/office/word/2010/wordprocessingShape}spPr/{http://schemas.openxmlformats.org/drawingml/2006/main}solidFill')
                        if f is not None:
                            c = f.find('{http://schemas.openxmlformats.org/drawingml/2006/main}srgbClr')
                            fill = c.get('val') if c is not None else 'UNKNOWN'
                        break
                    if tag in ('shape', 'rect', 'roundrect') and a.get('fillcolor'):
                        fc = a.get('fillcolor').split()[0].lstrip('#'); fill = fc if re.fullmatch(r'[0-9A-Fa-f]{6}', fc) else 'UNKNOWN'; break
                    a = a.getparent()
            if fill == 'UNKNOWN': continue
            ps = p.find(W + 'pPr/' + W + 'pStyle'); psid = ps.get(W + 'val') if ps is not None else 'Normal'
            for r in p.iter(W + 'r'):
                a = r.getparent(); nested = False
                while a is not None and a is not p:
                    if a.tag == W + 'txbxContent': nested = True; break
                    a = a.getparent()
                if nested: continue  # text-box runs are checked with their own paragraph
                t = ''.join(x.text or '' for x in r.findall(W + 't'))
                if not t.strip(): continue
                c = r.find(W + 'rPr/' + W + 'color'); rs = r.find(W + 'rPr/' + W + 'rStyle')
                col = c.get(W + 'val') if c is not None and c.get(W + 'val') != 'auto' else None
                col = col or (style_color(rs.get(W + 'val')) if rs is not None else None) or style_color(psid) or '000000'
                bg = fill or 'FFFFFF'
                if ratio(col, bg) < 3:
                    txt = ''.join(x.text or '' for x in p.iter(W + 't'))
                    self.add('DLV-visibility', 'visibility', 'Apply', 'body', f'Text colour {col} on background {bg} is unreadable (contrast {ratio(col, bg):.1f}:1): {txt[:60]}',
                             'Restore the text colour (for example white on a dark bar) or remove the shading.')
                    break

    # ------------------------------------------------------------ Appendix 2 italic / roman entries (10 Nov 2026)
    # FAOSTYLE Appendix 2 (List of recommended words) is the authority; §6.4 only says that *adopted* foreign
    # words are roman. "et al." is listed as "italicized" (p. 78) – a chat prompt reading §6.4 alone got this wrong.
    A2_ITALIC = ['et al.', 'et seq.', 'ex ante', 'ex post facto', 'ex post', 'ex situ', 'in situ', 'in vitro', 'in vivo',
                 'inter alia', 'laissez-passer']
    A2_ROMAN = ['ad hoc', 'ad lib', 'addendum', 'addenda', 'de facto', 'etc.', 'ibid.', 'idem', 'i.e.', 'op cit.',
                'per annum', 'per capita', 'per diem', 'prima facie', 'status quo', 'versus', 'vice versa', 'wadi']

    def appendix2_italics(self):
        """Every Appendix 2 entry marked "italicized" must be italic, every entry marked "not italicized" roman.
        Checks run by run in body, tables, both text-box copies and notes (a phrase split over runs counts as italic
        only if all its runs are). Inside an italic title the roman rule is reversed (rule NAM-6_3_3-006 logic),
        so a roman-list phrase in a longer italic run is Verify, not Apply. "et al." is also covered by ITA-9_1-001."""
        self.mark('DLV-appendix2', 'appendix2_italics', 'Appendix 2 italic/roman entries (et al., inter alia, in situ … / ad hoc, de facto, status quo …)')
        def italic(r):
            rp = r.find(W + 'rPr')
            if rp is None: return False
            i = rp.find(W + 'i'); rs = rp.find(W + 'rStyle')
            if i is not None: return i.get(W + 'val') not in ('0', 'false')
            return rs is not None and rs.get(W + 'val') in ('Emphasis', 'Italic')
        def pat(ph):
            return re.compile(r'(?<![\w])' + re.escape(ph).replace(r'\ ', r'[\s ]') + (r'' if ph.endswith('.') else r'(?![\w])'), re.I)
        rules = [(ph, True, pat(ph)) for ph in self.A2_ITALIC] + [(ph, False, pat(ph)) for ph in self.A2_ROMAN]
        for where, root in (('body', self.doc), ('notes', self.fn)):
            if root is None: continue
            wrong = collections.Counter(); verify = []
            for p in root.iter(W + 'p'):
                spans = []; pos = 0; text = ''
                for r in p.iter(W + 'r'):
                    a = r.getparent(); nested = False
                    while a is not None and a is not p:
                        if a.tag == W + 'txbxContent': nested = True; break
                        a = a.getparent()
                    if nested: continue
                    t = ''.join(x.text or '' for x in r.findall(W + 't'))
                    if t: spans.append((pos, pos + len(t), italic(r))); text += t; pos += len(t)
                taken = []
                for ph, want_it, rx in rules:
                    for m in rx.finditer(text):
                        if any(m.start() < e and s < m.end() for s, e in taken): continue  # "ex post facto" before "ex post"
                        taken.append((m.start(), m.end()))
                        cover = [it for s, e, it in spans if s < m.end() and m.start() < e]
                        is_it = bool(cover) and all(cover)
                        if is_it == want_it: continue
                        # roman-list phrase inside a longer italic run: probably a title → Verify
                        if not want_it and any(it and (e - s) > len(m.group(0)) + 3 for s, e, it in spans if s <= m.start() and m.end() <= e):
                            verify.append(f'"{m.group(0)}" inside italic text: {text[max(0, m.start() - 30):m.end() + 30]}'); continue
                        wrong[(ph, want_it)] += 1
            for (ph, want_it), n in sorted(wrong.items()):
                self.add('DLV-appendix2', 'appendix2_italics', 'Apply', where,
                         f'"{ph}" should be {"italic" if want_it else "roman"} ({n}×) – FAOSTYLE Appendix 2: "{ph} {"italicized" if want_it else "not italicized"}"',
                         f'Set in {"italics" if want_it else "roman"}.')
            for v in verify:
                self.add('DLV-appendix2', 'appendix2_italics', 'Verify', where, v[:140], 'Roman, unless it is part of an italicized title.')

    def placeholders(self):
        """Every [EXPANSION NEEDED] placeholder is a lookup the editor owes before it becomes an author row
        (decision 97, VGGT, 10 Nov 2026: REDD+ was sent to the author although the UNFCCC defines it).
        Listed per abbreviation with every place it occurs (text, tables, text boxes, notes, abbreviations list)."""
        self.mark('DLV-placeholder', 'placeholders', '[EXPANSION NEEDED] placeholders: look up the issuing body before an author row')
        rx = re.compile(r'\[EXPANSION NEEDED\]\s*([A-Z][A-Za-z0-9+\-&]*[A-Z0-9+])(?![a-z])|([A-Z][A-Za-z0-9+\-&]*[A-Z0-9+]):\s*\[EXPANSION NEEDED\]')
        hits = collections.OrderedDict()
        texts = [(p.where, p.text) for p in self.paras] + [(f'note {nid}', t) for nid, _, t in self.footnotes]
        for where, t in texts:
            for m in rx.finditer(t or ''):
                hits.setdefault(m.group(1) or m.group(2), []).append(where)
        # the editor's own credit line is never an author question (decision 101, VGGT, 10 Nov 2026)
        for where, t in texts:
            if re.search(r'(proofread|copy-?edit|language[- ]edit|edited)\w*\s+(?:\w+\s+){0,4}by\s+\[[^\]]*(name|confirm|supplied)[^\]]*\]', t or '', re.I):
                self.add('DLV-placeholder', 'placeholders', 'Apply', where, f'Editor credit left as a placeholder: "{t[:90]}"',
                         'Insert the editor\'s own name and company (CONLING); close any author row that asks for it.')
        for ab, places in hits.items():
            self.add('DLV-placeholder', 'placeholders', 'Verify', ', '.join(sorted(set(places))),
                     f'{ab}: [EXPANSION NEEDED] in {len(places)} place(s)',
                     'Look up the expansion from the body that issues the term (e.g. UNFCCC, UN Term, FAO Term Portal); if found, '
                     'insert it at first use in each scope and in the abbreviations list, lower case for a common noun (ABB-7-009), '
                     'log it [Implemented editorially] and close the author row. Author row only if no authoritative source exists.')

    def unnumbered_boxes(self):
        """Boxed content without a "Box n" label (FAOSTYLE 2.2.5: figures, tables and boxes are numbered
        consecutively). Text boxes and one-column tables with a title line and running text (40+ words) count
        as boxes; short pull quotes (under 40 words) do not. Added 10 Nov 2026 after the guide's IPLC text box
        (page 6) was delivered unnumbered while Boxes 1-8 were numbered."""
        self.mark('DLV-boxnumber', 'unnumbered_boxes', 'text boxes and one-column framed tables with a title but no Box number')
        def ptxt(p): return ''.join(t.text or '' for t in p.iter(W + 't')).replace('\u00a0', ' ').strip()
        def boxed(paras, kind):
            texts = [t for t in (ptxt(p) for p in paras) if t]
            if not texts or sum(len(t.split()) for t in texts) < 40: return
            if any(LABEL.match(t) for t in texts[:2]): return
            title = texts[0] if len(texts[0].split()) <= 15 else '(no title line)'
            self.add('DLV-boxnumber', 'unnumbered_boxes', 'Verify', f'body/{kind}', f'Boxed text without a Box number: "{title[:80]}"',
                     'Number it in the document\'s box series (Box n, consecutively; renumber the boxes after it and their callouts), '
                     'or confirm it is not a box (front-matter note, pull quote) and record the decision.')
        for tb in self.doc.iter(W + 'txbxContent'):
            a = tb.getparent(); fb = False
            while a is not None:
                if a.tag == MC + 'Fallback': fb = True; break
                a = a.getparent()
            if not fb: boxed([p for p in tb.iter(W + 'p')], 'text box')
        for tbl in self.doc.find(W + 'body').iter(W + 'tbl'):
            rows = tbl.findall(W + 'tr')
            if not rows or max(len(r.findall(W + 'tc')) for r in rows) > 1: continue
            if any(x.tag == W + 'tc' for x in tbl.iterancestors()): continue  # panel inside a box (e.g. "Why this matters" in Box 5)
            prev = tbl.getprevious()
            while prev is not None and prev.tag == W + 'p' and not ptxt(prev): prev = prev.getprevious()
            if prev is not None and prev.tag == W + 'p' and LABEL.match(ptxt(prev)): continue
            boxed([p for p in tbl.iter(W + 'p') if not any(x.tag == W + 'txbxContent' for x in p.iterancestors())], 'framed table')

    def title_format(self):
        """Titles of the same kind (Box, Case example, Table, Figure) share one size and weight (decision 105,
        VGGT, 10 Nov 2026: box and case-example titles ranged from 9 to 14 pt, some not bold). Colour is not
        compared: it follows each box's background. Direct run formatting of the first text run is read;
        an inherited size shows as "style"."""
        self.mark('DLV-titleformat', 'title_format', 'one size and weight per title kind (boxes, case examples, tables, figures)')
        kinds = collections.defaultdict(list)
        for q in self.paras:
            m = LABEL.match(q.text.replace('\u00a0', ' '))
            if not m or not m.group(3) or not re.match(r'^(Box|Table|Figure|Case example)\s+A?\d+(?:\.\d+)?\.\s', q.text.replace('\u00a0', ' ')): continue  # titles only, not callout sentences
            r = next((r for r in q.el.iter(W + 'r') if ''.join(x.text or '' for x in r.findall(W + 't')).strip()), None)
            rp = r.find(W + 'rPr') if r is not None else None
            sz = rp.find(W + 'sz') if rp is not None else None
            b = rp.find(W + 'b') if rp is not None else None
            sig = ((str(int(sz.get(W + 'val')) / 2).rstrip('0').rstrip('.') + ' pt') if sz is not None else 'style',
                   'bold' if (b is not None and b.get(W + 'val') not in ('0', 'false')) else 'not bold')
            kinds[m.group(1)].append((f'{m.group(1)} {m.group(2)}', sig))
        for kind, items in kinds.items():
            sigs = collections.Counter(s for _, s in items)
            if len(sigs) > 1:
                main = sigs.most_common(1)[0][0]
                odd = [f'{lab} ({", ".join(s)})' for lab, s in items if s != main]
                self.add('DLV-titleformat', 'title_format', 'Verify', kind,
                         f'{kind} titles differ: most are {", ".join(main)}; different: {"; ".join(odd)[:220]}',
                         'Give all titles of this kind one size and weight (keep colours that follow the background).')

    # ------------------------------------------------------------ FAO27112026 retro rows 15-17 (30 Nov 2026)
    def retro_checks(self):
        """Rows 15-17 of the FAO27112026 retro. Exact checks are Apply; checks that need a reader are Verify."""
        self.mark('PUN-5_9_1-004 PUN-5_9_1-005 SPL-4-009 WRD-A2-list QUO-5_10-001 PAR-elements TAB-col-stop REP-sentence '
                  'HDG-empty BRK-page-sentence', 'retro_checks')
        body = [p for p in self.paras if not self.refsec[id(p)] and id(p) not in self.front
                and not p.style.lower().startswith('toc')]
        MARK = re.compile(r'^\s*(?:[•▪◦·●○■□➢►\-–—*]\s+|\(?[a-z]\)\s+|\(?[ivx]{1,4}\)\s+|\d{1,2}[.)]\s+)')

        # row 15 (§5.9.1): fragment items lower case; item paragraphs typed by hand with no list style
        groups, cur = [], []
        for p in self.paras:
            if p.numbered and p.text and not p.heading and not self.refsec[id(p)]:
                if cur and cur[-1].where != p.where: groups.append(cur); cur = []
                cur.append(p)
            elif p.text:
                if cur: groups.append(cur); cur = []
        if cur: groups.append(cur)
        # unstyled lists: a run of paragraphs ending ";" ("; and", "; or"), closed by one ending "."
        SEMI = re.compile(r';(?:\s+(?:and|or))?$')
        styled = {id(p) for g in groups for p in g}
        k = 0
        while k < len(body):
            j = k
            while j < len(body) and body[j].text and not body[j].heading and id(body[j]) not in styled \
                    and body[j].where == body[k].where and SEMI.search(body[j].text.strip()):
                j += 1
            if j - k >= 2:
                last = [body[j]] if j < len(body) and body[j].where == body[k].where and not body[j].heading and body[j].text.strip().endswith('.') \
                    and len(body[j].text.split()) <= 40 else []
                g = body[k:j] + last
                groups.append(g)
                self.add('PUN-5_9_1-005', 'list_format', 'Verify', g[0].where,
                         f'{len(g)} list items with no list style: "{g[0].text[:50]}"', 'Apply the list style so the items behave as a list.')
                k = j + len(last)
            else:
                k += 1
        PROPER = re.compile(r'^(?:[A-Z][A-Z0-9&\-]+\b|[A-Z][\w’\-]+\s+(?:[A-Z][\w’\-]+|of|and|for)\s|(?:I|FAO|UN)\b)')
        for g in groups:
            items = [p.text.strip() for p in g]
            if len(items) < 2: continue
            semi = [t for t in items[:-1] if SEMI.search(t)]
            if len(semi) == len(items) - 1:        # a ";" list: fragments, FAOSTYLE §5.9.1
                caps = [t for t in items if t[:1].isupper() and not PROPER.match(t)]
                if caps:
                    self.add('PUN-5_9_1-004', 'list_format', 'Apply', g[0].where,
                             f'List items ending ";" start with a capital ({len(caps)} of {len(items)}): "{caps[0][:50]}"',
                             'FAOSTYLE §5.9.1: fragment items start lower case; items that are sentences take a full stop instead.')
                if not re.search(r';\s+(?:and|or)$', items[-2]):
                    self.add('PUN-5_9_1-004', 'list_format', 'Apply', g[-2].where, f'Item before the last does not end "; and" / "; or": "…{items[-2][-40:]}"')
                if not items[-1].endswith('.'):
                    self.add('PUN-5_9_1-004', 'list_format', 'Verify', g[-1].where, f'Last list item does not end with a full stop: "…{items[-1][-40:]}"')
            sentences = all(re.search(r'[.!?]["”’)]?$', t) and len(t.split()) > 6 for t in items)
            frag = [t for t in items if len(t.split()) > 3 and not re.search(r'[.!?]["”’)]?$', t[:-1] if t.endswith((';', '.')) else t)]
            if not sentences and len(frag) == len(items):
                up = [t for t in items if t[:1].isupper() and not re.match(r'^[A-Z][A-Za-z]*[A-Z]|^[A-Z]\w+\s+[A-Z]', t)]
                if up and len(up) < len(items):
                    self.add('PUN-5_9_1-004', 'list_format', 'Verify', g[0].where,
                             f'Fragment list mixes capitals and lower case ({len(up)} of {len(items)} capitalized): "{up[0][:50]}"',
                             'FAOSTYLE §5.9.1: fragment items start lower case and end with ";", "; and" before the last.')
        run = []
        for p in body + [None]:
            if p is not None and p.text and not p.numbered and not p.heading and MARK.match(p.text):
                if run and run[-1].where != p.where:
                    run = []
                run.append(p); continue
            if len(run) >= 2:
                self.add('PUN-5_9_1-005', 'list_format', 'Verify', run[0].where,
                         f'{len(run)} item paragraphs typed by hand, no list style: "{run[0].text[:50]}"',
                         'Apply the list style (bullets or numbering) so the items behave as a list.')
            run = []

        # row 16 (a): minority form of a word pair (spaced, hyphenated or closed) where one form clearly dominates
        txt = ' '.join(p.text for p in body) + ' ' + ' '.join(t for _, _, t in self.footnotes)
        low = ' '.join(p.text for p in body).lower()       # body, tables, boxes; notes cite titles, so they are left out here
        hy = collections.Counter(re.findall(r"(?<![\w\-])([a-z]{3,})-([a-z]{3,})(?![\w\-])", low))
        ATTR = r'\s+(?:(?:and|or)\s+[a-z]+-[a-z]+|(?!(?:and|or|is|are|was|were|that|which|in|of|for|to|with|by|as|at|on|from)\b)[a-z]{3,})'
        for (a, b), nh in hy.items():
            ns = len(re.findall(rf'(?<![\w\-]){a}[ \u00a0]{b}(?![\w\-])', low)); nc = len(re.findall(rf'\b{a}{b}\b', low))
            forms = sorted([(nh, f'{a}-{b}'), (ns, f'{a} {b}'), (nc, f'{a}{b}')], reverse=True)
            (n1, f1), (n2, f2) = forms[0], forms[1]
            if {f1, f2} == {f'{a}-{b}', f'{a} {b}'} and f2 == f'{a}-{b}' and all(
                    re.match(ATTR, low[m.end():m.end() + 40]) for m in re.finditer(rf'(?<![\w\-]){a}-{b}(?![\w\-])', low)):
                continue   # hyphenated only before a noun, open as a noun: FAOSTYLE pattern, not a minority form
            if n2 and n1 >= 5 * n2 and n2 <= 3:
                self.add('SPL-4-009', 'consistency', 'Verify', 'text', f'Minority form "{f2}" ({n2}) against "{f1}" ({n1})',
                         'Use the majority form unless the minority one is a different part of speech (open noun, hyphenated modifier).')
        # row 16 (b): Appendix 2 wrong forms (fao_recommended_words.json beside this script, when present)
        wl = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'fao_recommended_words.json')
        if os.path.exists(wl):
            R = json.load(open(wl, encoding='utf-8')).get('rules', [])
            heads = {(r.get('headword') or '').lower() for r in R if r.get('entry_type') == 'form' and r.get('headword') and ' ' not in r['headword']}
            for r in R:
                for pair in ((r.get('check') or {}).get('pairs') or []) if (r.get('check') or {}).get('method') == 'wordlist' else []:
                    wrong, right = pair[0], pair[1]
                    n = len(re.findall(rf'(?<![\w\-]){re.escape(wrong)}(?![\w\-])', txt, re.I))
                    if n:
                        self.add('WRD-A2-list', 'recommended_words', 'Apply' if r.get('kind') == 'mandatory' else 'Verify', 'text',
                                 f'"{wrong}" ×{n}: Appendix 2 has "{right}" ({r["id"]})')
            seen = set()
            for w in re.findall(r"\b[a-z]+(?:[- ][a-z]+)?\b", low):
                j = w.replace('-', '').replace(' ', '')
                alt = 'agri' + j[4:] if j.startswith('agro') else None
                hit = j if (j in heads and w != j and len(j) >= 7) else alt if alt in heads else None
                if hit and w not in seen and w != hit:
                    seen.add(w)
                    n = len(re.findall(rf'\b{re.escape(w)}\b', low))
                    self.add('WRD-A2-list', 'recommended_words', 'Verify', 'text', f'"{w}" ×{n}: Appendix 2 form is "{hit}"')
        # row 16 (c): single quotation marks as the main quotation marks (FAOSTYLE §5.10)
        n1 = 0; ex = ''
        for p in body:
            t = p.text
            for m in re.finditer(r'(?:(?<=^)|(?<=[\s(\[—–]))‘([^’]{2,}?)’(?=[\s.,;:!?)\]—–]|$)', t):
                before = t[:m.start()]
                if before.count('“') > before.count('”'): continue   # a quotation inside a quotation
                n1 += 1; ex = ex or m.group(0)[:50]
        if n1:
            self.add('QUO-5_10-001', 'quotation_marks', 'Verify', 'text', f'{n1} quotation(s) in single marks outside double ones, e.g. {ex}',
                     'FAOSTYLE §5.10: double quotation marks; single only inside a quotation.')

        # row 17 (a): paragraphs that open the same way but differ in style or wording
        lab = collections.defaultdict(set)
        for p in body:
            m = re.match(r'^([A-Z][\w’\-]*(?: [\w’\-]+){0,3}):\s', p.text)
            if m and not p.numbered:
                label = re.sub(r'\b(\d+(?:\.\d+)*|[A-Z]|[IVX]+)$', 'N', m.group(1))   # "Step 1" and "Step 2" are one form
                lab[label.split()[0].lower()].add((label, p.style, bool(p.runs and p.runs[0][1]), bool(p.runs and p.runs[0][2])))
        for k, v in lab.items():
            if len({x[0] for x in v}) > 1 or len({x[1:] for x in v}) > 1:
                self.add('PAR-elements', 'parallel_elements', 'Verify', 'body',
                         'Same opening, different form: ' + '; '.join(sorted({f'"{x[0]}:" ({x[1]}{", bold" if x[2] else ""}{", italic" if x[3] else ""})' for x in v}))[:250])
        short = collections.defaultdict(set)
        for p in body:
            w = p.text.split()
            if 2 <= len(w) <= 15 and not p.text.endswith(('.', ':', ';')) and not p.numbered and '/table' not in p.where:
                italic = all(r[2] for r in p.runs if r[0].strip()) if p.runs else False
                short[' '.join(w[:2]).lower()].add((p.style, italic))
        for k, v in short.items():
            if len(v) > 1 and any(s.lower().startswith('heading') for s, _ in v) and not re.match(r'^(table|figure|box|map|annex)\b', k):
                self.add('PAR-elements', 'parallel_elements', 'Verify', 'body',
                         f'Titles starting "{k}" in different forms: ' + ', '.join(sorted(f'{s}{" italic" if i else ""}' for s, i in v)))
        # row 17 (b): table columns where sentence cells disagree on the full stop
        for it in self.items:
            if not (isinstance(it, tuple) and it[0] == 'TABLE_START'): continue
            tbl = it[2]; cols = collections.defaultdict(list)
            for r in tbl.findall(W + 'tr')[1:]:
                for c, tc in enumerate(r.findall(W + 'tc')):
                    t = ' '.join(''.join(x.text or '' for x in q.iter(W + 't')) for q in tc.findall(W + 'p')).strip()
                    if len(t.split()) >= 6 and t[:1].isupper(): cols[c].append(t)
            for c, ts in cols.items():
                stop = sum(1 for t in ts if re.search(r'[.!?]["”’)]?$', t))
                if 0 < stop < len(ts) and len(ts) >= 3:
                    self.add('TAB-col-stop', 'table_cells', 'Verify', f'table {it[1]}',
                             f'Column {c + 1}: {stop} of {len(ts)} sentence cells end with a full stop', 'One pattern per column.')
        # row 17 (c): a sentence of 12 or more words repeated word for word
        sc = collections.Counter()
        for p in body:
            for s in re.split(r'(?<=[.!?])\s+', p.text):
                if len(s.split()) >= 12: sc[' '.join(s.split())] += 1
        for s, n in sc.items():
            if n > 1:
                self.add('REP-sentence', 'repetition', 'Verify', 'text', f'Sentence repeated {n}×: "{s[:90]}"')
        # row 17 (d): empty paragraph with a heading style (table cells and text boxes included)
        for p in self.paras:
            if p.heading and not p.text and not p.drawing and not ''.join(x.text or '' for x in p.el.iter(W + 't')).strip():
                self.add('HDG-empty', 'heading_styles', 'Apply', p.where, f'Empty paragraph in {p.style}', 'Delete it or set it to Normal: it shows in the ToC.')
        # row 17 (e): a manual page break inside a sentence
        for k, p in enumerate(self.paras):
            brs = [b for b in p.el.iter(W + 'br') if b.get(W + 'type') == 'page']
            if not brs or not p.text: continue
            before = []
            for x in p.el.iter(W + 't', W + 'br'):
                if x is brs[0]: break
                if x.tag == W + 't': before.append(x.text or '')
            before = ''.join(before).rstrip()
            after = p.text[len(before.strip()):].strip() if before else ''
            nxt = self.paras[k + 1].text if k + 1 < len(self.paras) else ''
            mid = before and not re.search(r'[.!?:;]["”’)]?$', before) and (after[:1].islower() or (not after and nxt[:1].islower()))
            if mid:
                self.add('BRK-page-sentence', 'page_breaks', 'Apply', p.where, f'Page break inside a sentence: "…{before[-50:]}"',
                         'Remove the break and join the parts (para_ops join_next).')

    def run(self):
        for f in (self.elements, self.citations, self.formatting, self.headings, self.lists, self.notes, self.consistency, self.references, self.reference_letters, self.notes_vs_list, self.settings_toc, self.visibility, self.run_format, self.footnote_format, self.delivery_extras, self.appendix2_italics, self.placeholders, self.unnumbered_boxes, self.title_format, self.retro_checks):
            f()
        return self


NA = {
    'abstract_length': 'no abstract', 'author_affiliation': 'no author affiliations in the manuscript',
    'required_citation': 'required citation and copyright page are added by FAO Publishing',
    'section_length_ratio': 'no executive summary', 'section_order': 'annexes are separate documents',
    'endnote_keys': 'no endnotes', 'endnote_numbering': 'no endnotes', 'endnote_order': 'no endnotes',
    'footnote_numbering': 'no front-matter notes', 'table_totals': 'no tables with totals', 'table_format': 'tables are Word tables',
    'photo_credit': 'no photographs', 'readability': 'information only', 'quote_mask': 'information only',
    'recommended_words': 'run by the preflight (WRD rules)', 'alphabetical_order': 'no glossary',
    'abbreviations_list': 'covered by the acronym audit', 'section_presence': 'summary: editor decision',
}

if __name__ == '__main__':
    ap = argparse.ArgumentParser(); ap.add_argument('docx'); ap.add_argument('--name', default=''); ap.add_argument('--out')
    a = ap.parse_args()
    au = Audit(a.docx, a.name).run()
    if a.out:
        with open(a.out, 'w', encoding='utf-8-sig', newline='') as f:
            w = csv.writer(f, delimiter='\t', quoting=csv.QUOTE_ALL); w.writerow(['document', 'rule', 'module', 'action', 'where', 'finding', 'suggestion'])
            for r in au.findings: w.writerow([a.name] + r)
    c = collections.Counter((r[0], r[2]) for r in au.findings)
    print(f'{a.name or a.docx}: {len(au.findings)} findings')
    for (rule, act), n in sorted(c.items()): print(f'  {rule:18} {act:7} {n}')
