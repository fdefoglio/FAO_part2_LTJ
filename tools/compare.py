import sys,re,unicodedata,json
sys.path.insert(0,__import__('os').path.dirname(__file__))
from units import units
def norm(s):
    s=unicodedata.normalize('NFKC',s).replace('’',"'").replace('‘',"'").replace('“','"').replace('”','"')
    s=re.sub(r'⟦\d+\|','',s); s=s.replace('⟧','')
    s=re.sub(r'\[\^?T?[\d.:\-a-z]*\]','',s)  # labels
    s=re.sub(r'[*_#>`]','',s)
    s=s.lower()
    s=re.sub(r'ise\b','ize',s); s=re.sub(r'isation','ization',s); s=re.sub(r'ised\b','ized',s); s=re.sub(r'ising\b','izing',s)
    return re.findall(r"[a-z0-9]+",s)
def grams(tok,n=3): return {' '.join(tok[i:i+n]) for i in range(len(tok)-n+1)}
def cover(unit_tok, G, joined):
    if len(unit_tok)<4:
        return 1.0 if (' '+' '.join(unit_tok)+' ') in joined else 0.0
    g=grams(unit_tok); return len(g & G)/len(g)
def build(text_tokens):
    return grams(text_tokens), ' '+' '.join(text_tokens)+' '
orig, export_md, master_md, delivered = sys.argv[1:5]
U=units(orig)
D=units(delivered); Dtok=[]; [Dtok.extend(norm(t)) for _,t in D]
Dexact={re.sub(r'\s+',' ',t).strip() for _,t in D}
GE,JE=build(norm(open(export_md,encoding='utf-8').read()))
GM,JM=build(norm(open(master_md,encoding='utf-8').read()))
GD,JD=build(Dtok)
rows=[]
from collections import Counter
cnt=Counter(k for k,_ in U)
for k,t in U:
    tok=norm(t)
    if not tok: continue
    ce,cm,cd=cover(tok,GE,JE),cover(tok,GM,JM),cover(tok,GD,JD)
    rows.append(dict(kind=k,words=len(tok),export=round(ce,2),master=round(cm,2),delivered=round(cd,2),unchanged_in_delivered=t in Dexact,text=t))
json.dump(dict(counts=cnt,rows=rows),open(sys.argv[5],'w',encoding='utf-8'),ensure_ascii=False,indent=0)
miss=[r for r in rows if r['master']<0.5]
print('units by place:',dict(cnt))
print('not in master (<50% of 3-word sequences):',len(miss),'| of which words:',sum(r['words'] for r in miss))
for kind in sorted({r['kind'] for r in miss}):
    m=[r for r in miss if r['kind']==kind]
    print(f'  {kind}: {len(m)} units, {sum(r["words"] for r in m)} words; in delivered: {sum(1 for r in m if r["delivered"]>=0.5)}; delivered verbatim (unedited): {sum(1 for r in m if r["unchanged_in_delivered"])}')
