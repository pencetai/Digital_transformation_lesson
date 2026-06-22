"""
Generate Part 3 (学术文章) .docx with template formatting.
No footnotes for Part 3 — each article has in-text GB/T 7714 citation.
"""
import os
import win32com.client
import pythoncom
import shutil

doc_dir = r'E:\研究生课程文件\f-Shang_lession\report-workflow'

src_doc = os.path.join(doc_dir, '周报1.doc')
out_docx = os.path.join(doc_dir, '周报_第三部分_预览.docx')
shutil.copy2(src_doc, out_docx)

with open(os.path.join(doc_dir, '周报_第三部分_草稿.txt'), 'r', encoding='utf-8') as f:
    draft = f.read()

print('Opening template...')
pythoncom.CoInitialize()
word = win32com.client.Dispatch('Word.Application')
word.Visible = False
word.DisplayAlerts = False

doc = word.Documents.Open(os.path.abspath(out_docx))
doc.Content.Delete()
print('Template content cleared.')

rng = doc.Range(0, 0)
rng.Text = draft
print('Draft content inserted.')

# Apply font formatting
for style_name in ['正文', 'Normal']:
    try:
        ns = doc.Styles(style_name)
        ns.Font.NameFarEast = '宋体'
        ns.Font.NameAscii = 'Times New Roman'
        print(f'Font configured via style: {style_name}')
        break
    except Exception:
        continue
else:
    doc.Content.Font.NameFarEast = '宋体'
    doc.Content.Font.NameAscii = 'Times New Roman'

# Save as .docx
doc.SaveAs2(os.path.abspath(out_docx), FileFormat=16)
doc.Close()
word.Quit()
pythoncom.CoUninitialize()

print(f'\nSaved: {out_docx}')
print('Done!')
