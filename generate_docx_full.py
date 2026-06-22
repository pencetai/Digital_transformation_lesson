"""Generate complete weekly report .docx."""
import os, win32com.client, pythoncom, shutil

doc_dir = r'E:\研究生课程文件\f-Shang_lession\report-workflow'

src_doc = os.path.join(doc_dir, '周报1.doc')
out_docx = os.path.join(doc_dir, '周报_完整版_20260620.docx')
shutil.copy2(src_doc, out_docx)

with open(os.path.join(doc_dir, '周报_完整版_草稿.txt'), 'r', encoding='utf-8') as f:
    draft = f.read()

# Footnotes for Parts 1 & 2 (Part 3 has no footnotes per workflow)
footnotes = [
    # Part 1 — negative news
    ('停止使用排他性小圈子规则破坏国际经济贸易秩序',
     '参见2026年6月18日，中国日报（China Daily），《China urges G7 to follow market rules after statement on rare earths》，地址：https://www.chinadaily.com.cn/a/202606/18/WS6a33b6eba310986e2b460c88.html'),
    ('已向欧方提出严正交涉',
     '参见2026年6月10日，新华社，《欧盟对俄新制裁或涉及中国企业，外交部回应》，地址：https://news.sina.com.cn/c/2026-06-10/doc-iniaxeis2719511.shtml'),
    ('封堵了通过马来西亚等第三国转口的监管漏洞',
     '参见2026年6月，凤凰秀，《美国全链堵芯欧盟加速筑墙 中国立法全域反制》，地址：https://www.fengshows.com/article/57c737c0-60ef-11f1-a5a7-07d176a53529'),
    # Part 1 — positive news
    ('更有信心将资本配置到中国',
     '参见2026年6月19日，央视网，《"更有信心将资本配置到中国"》，地址：https://news.cctv.com/2026/06/19/ARTIBLaeCXDMquEXxp8V5iJq260619.shtml'),
    ('首批目标是对至少300亿美元的非敏感类商品实现关税削减',
     '参见2026年6月3日，美国贸易代表办公室（USTR），《USTR Seeks Public Comment on Proposed U.S.-China Trade Council》，地址：https://ustr.gov/'),
    # Part 2
    ('白俄罗斯在本次峰会上完成了加入上合组织的全部法律程序',
     '参见2026年6月，Ahram Online，《Putin, Xi to meet in Central Asian summit in Kazakhstan》，地址：https://english.ahram.org.eg/NewsContentMulti/526516/Multimedia.aspx'),
    ('和合文明论坛已成为中国与中亚国家人文交流的重要品牌活动',
     '参见2026年6月13日，新华网，《2026和合文明论坛聚焦"和合智慧"与高质量发展》，地址：http://www.xinhuanet.com.cn/20260612/412c1cbb771f4cfcaf33198dbd774e3f/c.html'),
]

print('Opening template...')
pythoncom.CoInitialize()
word = win32com.client.Dispatch('Word.Application')
word.Visible = False
word.DisplayAlerts = False

doc = word.Documents.Open(os.path.abspath(out_docx))
doc.Content.Delete()
print('Template cleared.')

rng = doc.Range(0, 0)
rng.Text = draft
print(f'Draft inserted ({len(draft)} chars).')

# Font
for s in ['正文', 'Normal']:
    try:
        doc.Styles(s).Font.NameFarEast = '宋体'
        doc.Styles(s).Font.NameAscii = 'Times New Roman'
        break
    except Exception:
        continue

# Footnotes (reverse)
for anchor, text in reversed(footnotes):
    find_rng = doc.Range()
    f = find_rng.Find
    f.Text = anchor
    f.Forward = True
    f.Wrap = 0
    if f.Execute():
        fn = doc.Footnotes.Add(find_rng)
        fn.Range.Text = text
        print(f'  OK: "{anchor[:40]}..."')
    else:
        print(f'  MISS: "{anchor[:40]}..."')

doc.SaveAs2(os.path.abspath(out_docx), FileFormat=16)
doc.Close()
word.Quit()
pythoncom.CoUninitialize()
print(f'\nSaved: {out_docx}')
