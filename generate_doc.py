"""
Generate Part 1 .doc with template formatting.
Strategy: Copy 周报1.doc as base (preserves headers/footers/styles),
clear body, insert new content with Word COM, add footnotes.
"""
import os, re
import win32com.client
import pythoncom
import shutil

doc_dir = r'E:\研究生课程文件\f-Shang_lession\report-workflow'

# Copy template
src_doc = os.path.join(doc_dir, '周报1.doc')
out_doc = os.path.join(doc_dir, '周报_第一部分_预览.doc')
shutil.copy2(src_doc, out_doc)

# Read draft
with open(os.path.join(doc_dir, '周报_第一部分_草稿.txt'), 'r', encoding='utf-8') as f:
    draft = f.read()

# Footnote definitions: (unique_text_before_footnote, footnote_text)
# The footnote will be inserted right after the matching text
footnotes_data = [
    ('过度泛化国家安全概念',
     '参见2026年6月8日，美联社（AP News），《Pentagon labels tech giant Alibaba and electric car maker BYD as aiding Chinese military》，地址：https://apnews.com/article/china-military-pentagon-alibaba-byd-baidu-unitree-4d664a6f164538b451263eafcceddaa5'),
    ('美伊军事冲突持续升级',
     '参见2026年6月10日，美国财政部，《Economic Fury Disrupts Foreign Networks Supporting Iran\'s Military and Weapons Programs》，地址：https://home.treasury.gov/news/press-releases/sb0528'),
    ('以联合盟友对抗中国电动汽车的全球扩张',
     '参见2026年6月10日，欧盟对外行动署（EEAS），《EU announces new sanctions package》，地址：https://www.eeas.europa.eu/'),
    ('并即将完成洲际弹道导弹技术',
     '参见2026年6月8日，美联社（AP News），《Xi arrives in Pyongyang for state visit to DPRK》，地址：https://apnews.com/article/china-north-korea-xi-kim-3aa60c2ed4f7a115c0c297df4dd04118'),
    ('亚洲主要股市普遍走强',
     '参见2026年6月10日，路透社（Reuters），《China May exports surge on AI-driven demand》，地址：https://www.reuters.com/'),
    ('上海美国商会会长郑艺在接受新华社采访时表示',
     '参见2026年6月4日，新华社，《上海美国商会会长：美中关系新定位利好双边经贸发展》，地址：https://app.xinhuanet.com/news/article.html?articleId=2026060423e8c33770f94d71a26a56100dda2e29'),
]

print('Opening template...')
pythoncom.CoInitialize()
word = win32com.client.Dispatch('Word.Application')
word.Visible = False
word.DisplayAlerts = False

# Open the copied template
doc = word.Documents.Open(os.path.abspath(out_doc))

# Delete all content (headers, footers, styles remain)
doc.Content.Delete()
print('Template content cleared.')

# Insert content as plain text first
rng = doc.Range(0, 0)
rng.Text = draft
print('Draft content inserted.')

# Apply font formatting: Chinese -> 宋体, English/Numbers -> Times New Roman
# Try WPS style name first ("正文"), then Word style name ("Normal"), then direct formatting
font_applied = False
for style_name in ['正文', 'Normal']:
    try:
        ns = doc.Styles(style_name)
        ns.Font.NameFarEast = '宋体'
        ns.Font.NameAscii = 'Times New Roman'
        print(f'Font configured via style: {style_name}')
        font_applied = True
        break
    except Exception:
        continue

if not font_applied:
    # Fallback: apply directly to all content
    doc.Content.Font.NameFarEast = '宋体'
    doc.Content.Font.NameAscii = 'Times New Roman'
    print('Font configured via direct content formatting.')

# Now go through and find footnote anchor positions
# For each footnote: find the anchor text, move to end of it, insert footnote
for anchor, fn_text in footnotes_data:
    find_rng = doc.Range()
    find = find_rng.Find
    find.Text = anchor
    find.Forward = True
    find.Wrap = 0  # wdFindStop

    if find.Execute():
        # Position at the end of the found text
        # Add footnote at current position
        try:
            doc.Footnotes.Add(find_rng, Text=fn_text)
            print(f'  OK: footnote at "{anchor[:30]}..."')
        except Exception as e:
            print(f'  ERR adding footnote: {e}')
    else:
        print(f'  MISS: "{anchor[:40]}..." not found')

# Save
doc.Save()
doc.Close()
word.Quit()
pythoncom.CoUninitialize()

print(f'\nSaved: {out_doc}')
print('Done!')
