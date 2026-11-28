r"""fill_final_check.py: fill the placeholders of the JWGD final-check procedure from the job (28 Nov 2026, decision 29).

  python -I -X utf8 fill_final_check.py --docx DELIVERED.docx --md EXPORT.md --ref REF1795790575 --code MAIN --out WORK\final_check_MAIN
        [--sheet rows.tsv] [--template path\to\final-check-jwgd.md]
Writes <out>\final_check_prompt.md for an independent subagent (a fresh agent that did not do the edit) and creates <out>\ for its files.
{{LABELLED_MD}} and {{MD}} both get --md (the procedure allows it when only the labelled markdown exists); {{DOCX}} gets the DOCX;
{{SHEET}} the comment-sheet rows or "none". Lists any {{placeholder}} left unfilled and stops."""
import argparse, os, re, sys

a = argparse.ArgumentParser()
a.add_argument('--docx', required=True); a.add_argument('--md', required=True); a.add_argument('--ref', required=True)
a.add_argument('--code', required=True); a.add_argument('--out', required=True); a.add_argument('--sheet', default='none')
a.add_argument('--template', default=os.path.join(os.path.expanduser('~'), '.claude', 'skills', 'fao-manuscript-editing', 'references', 'final-check-jwgd.md'))
a = a.parse_args()
if not os.path.exists(a.template):
    sys.exit(f'Procedure not found: {a.template}. Run sync_from_github.py --apply.')
vals = {'REF': a.ref, 'Pn': a.code, 'LABELLED_MD': os.path.abspath(a.md), 'MD': os.path.abspath(a.md),
        'DOCX': os.path.abspath(a.docx), 'SHEET': os.path.abspath(a.sheet) if a.sheet != 'none' else 'none', 'OUT': os.path.abspath(a.out) + os.sep}
t = open(a.template, encoding='utf-8').read()
t = re.sub(r'\{\{(\w+)\}\}', lambda m: vals.get(m.group(1), m.group(0)), t)
left = sorted(set(re.findall(r'\{\{(\w+)\}\}', t)))
os.makedirs(a.out, exist_ok=True)
p = os.path.join(a.out, 'final_check_prompt.md'); open(p, 'w', encoding='utf-8').write(t)
if left:
    sys.exit(f'Unfilled placeholders: {", ".join(left)} (written to {p} anyway)')
print('Filled prompt:', p)
