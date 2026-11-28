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
