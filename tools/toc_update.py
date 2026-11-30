"""Update every table of contents field in a DOCX through Word itself (F9 equivalent), 30 Nov 2026 (FAO27112026 decision 54).
Usage: toc_update.py in.docx out.docx [--dry]. Needs Word and pywin32. The ToC text changes, so word_round needs --allow-structure for this step."""
import sys, os, shutil
src, dst = sys.argv[1:3]; dry = '--dry' in sys.argv
import win32com.client
shutil.copy2(src, dst)
w = win32com.client.DispatchEx('Word.Application'); w.Visible = False; w.DisplayAlerts = 0
try:
    d = w.Documents.Open(os.path.abspath(dst), False, False, False)
    n = d.TablesOfContents.Count
    if not dry:
        for i in range(1, n + 1): d.TablesOfContents(i).Update()
        d.Save()
    d.Close(0)
finally:
    w.Quit()
if dry: os.remove(dst)
print(f'tables of contents: {n}' + (' (dry: not updated)' if dry else ' updated'))
