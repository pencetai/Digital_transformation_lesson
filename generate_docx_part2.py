"""
Generate Part 2 (会议讯息) .docx with template formatting.
Strategy: Copy 周报1.doc as base (preserves headers/footers/styles),
clear body, insert Part 2 content, add footnotes, save as .docx.
"""
import os
import win32com.client
import pythoncom
import shutil

doc_dir = r'E:\研究生课程文件\f-Shang_lession\report-workflow'

# Copy template
src_doc = os.path.join(doc_dir, '周报1.doc')
out_docx = os.path.join(doc_dir, '周报_第二部分_预览.docx')
shutil.copy2(src_doc, out_docx)

# Read Part 2 draft
with open(os.path.join(doc_dir, '周报_第二部分_草稿.txt'), 'r', encoding='utf-8') as f:
    draft = f.read()

# Footnote definitions: (anchor_text, footnote_text)
# Each anchor must be a unique string in the draft that the footnote should follow
footnotes_data = [
    # （一）中摩合作论坛
    ('来自中摩两国高校和研究机构的60余名专家学者与会',
     '参见2026年6月9日，宁夏大学新闻中心，《宁夏大学与摩洛哥哈桑一世大学共同主办第二届"一带一路"中摩合作国际论坛》，地址：https://news.nxu.edu.cn/info/1022/27933.htm'),

    # （二）中非农业论坛
    ('100多名代表与会',
     '参见2026年6月9日，新华网，《中非农业科技产业合作论坛聚焦农业现代化合作》，地址：https://www.news.cn/world/20260609/de1a56909073433689f345eceb5c779b/c.html'),

    # （三）东盟10+3高官会
    ('来自东盟11个成员国和中国、日本、韩国的高级外交官出席',
     '参见2026年6月9日，越南通讯社（VietnamPlus），《东盟与对话伙伴系列高官会：重申东盟及其引领各种机制对促进区域对话和树立互信的核心地位》，地址：https://zh.vietnamplus.vn/article-post261787.vnp'),

    # （四）SCO教育部长会议
    ('王光彦代表中方签署了会议纪要',
     '参见2026年6月18日，上海合作组织秘书处官网，《10th Meeting of Ministers of Education of the SCO Member States takes place in Minsk》，地址：https://eng.sectsco.org/20260618/2386501.html；另见2026年6月18日，中国教育部，《王光彦访问白俄罗斯》，地址：https://hudong.moe.gov.cn/jyb_zzjg/huodong/202606/t20260618_1441164.html'),

    # （五）SCO能源部长会议
    ('各方同意共同制定"上合组织成员国能源联盟"概念文件',
     '参见2026年6月19日，吉尔吉斯斯坦卡巴尔通讯社，《上海合作组织成员国第六次能源部长会议在比什凯克举行》，地址：https://cn.kabar.kg/news/；另见2026年6月19日，国际文传电讯社（Interfax），《SCO energy ministers agree to develop concept for energy consortium》，地址：https://interfax.com/newsroom/top-stories/118151/'),
]

print('Opening template...')
pythoncom.CoInitialize()
word = win32com.client.Dispatch('Word.Application')
word.Visible = False
word.DisplayAlerts = False

# Open the copied template
doc = word.Documents.Open(os.path.abspath(out_docx))

# Delete all content (headers, footers, styles remain)
doc.Content.Delete()
print('Template content cleared.')

# Insert content as plain text
rng = doc.Range(0, 0)
rng.Text = draft
print('Draft content inserted.')

# Apply font formatting: Chinese -> 宋体, English/Numbers -> Times New Roman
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
    doc.Content.Font.NameFarEast = '宋体'
    doc.Content.Font.NameAscii = 'Times New Roman'
    print('Font configured via direct content formatting.')

# Insert footnotes — process in reverse so anchors near each other don't interfere
for anchor, fn_text in reversed(footnotes_data):
    find_rng = doc.Range()
    find = find_rng.Find
    find.Text = anchor
    find.Forward = True
    find.Wrap = 0  # wdFindStop

    if find.Execute():
        try:
            fn = doc.Footnotes.Add(find_rng)
            fn.Range.Text = fn_text
            print(f'  OK: footnote at "{anchor[:50]}..."')
        except Exception as e:
            print(f'  ERR adding footnote: {e}')
    else:
        print(f'  MISS: "{anchor[:50]}..." not found')

# Save as .docx (Word 2007+ format), FileFormat=16 = wdFormatXMLDocument
doc.SaveAs2(os.path.abspath(out_docx), FileFormat=16)
doc.Close()
word.Quit()
pythoncom.CoUninitialize()

print(f'\nSaved: {out_docx}')
print('Done!')
