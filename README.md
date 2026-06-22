# 周报自动化工作流 · Report Automation Pipeline

基于 Python + Word COM 的周报自动化制作系统，采用 5 步流水线架构，从新闻搜集到格式化输出全流程覆盖。

## 📊 可视化 Dashboard

👉 **[查看 Dashboard](https://htmlpreview.github.io/?https://github.com/YOUR_USERNAME/YOUR_REPO/blob/main/workflow_dashboard.html)**

或直接下载 `workflow_dashboard.html` 在浏览器中打开。

## 🏗️ 工作流程（5 步）

```
01 新闻素材搜集 → 02 新闻分析与撰写 → 03 会议讯息整理 → 04 学术文章摘要 → 05 排版与格式
```

| 步骤 | 内容 | 关键约束 |
|------|------|----------|
| 1 | 新闻素材搜集 | 7天窗口、5级来源优先级、官方可信媒体 |
| 2 | 新闻分析与撰写 | 3维度分析/条、Word 脚注、中文引号规范 |
| 3 | 会议讯息整理 | 一带一路/五眼优先、中国必须为直接参与方、不与中国境内 |
| 4 | 学术文章摘要 | 3中文+1外文、经济/管理类顶刊、数据要素主题 |
| 5 | 排版与格式 | .docx 输出、GB/T 7714 引用、宋体+Times New Roman |

## 📁 项目文件

| 文件 | 说明 |
|------|------|
| `工作流程方案.md` | 完整工作流程方案文档（含模板分析、步骤说明、质量检查清单） |
| `要求.txt` | 原始需求说明 |
| `workflow_dashboard.html` | 交互式可视化 Dashboard |
| `generate_doc.py` | Part 1 自动化生成脚本 |
| `generate_docx_full.py` | 完整版 .docx 生成脚本 |
| `generate_docx_part2.py` | Part 2（会议讯息）生成脚本 |
| `generate_docx_part3.py` | Part 3（学术文章）生成脚本 |

## 🔧 技术栈

- **语言**: Python 3.11
- **COM 桥接**: `win32com.client`
- **Word 引擎**: Microsoft Word COM (需 Windows + 已安装 Word)
- **模板**: 基于 .doc 模板，输出 .docx (Office Open XML)
- **引用标准**: GB/T 7714-2015

## ⚠️ 关键踩坑记录

- ❌ `doc.Footnotes.Add(range, Text=fn_text)` — `Text=` 参数不支持中文，脚注会空白
- ✅ `fn = doc.Footnotes.Add(range)` → `fn.Range.Text = fn_text` — 中文脚注正确写入
- win32com `gen_py` 缓存损坏时需手动清理 `%TEMP%/gen_py/` 目录
- Word COM `Quit()` 偶发报错（COM 断开时序问题），属于无害错误

## 🚀 使用方式

1. 准备 Word 模板（.doc 格式）
2. 准备草稿文本（.txt，UTF-8 编码）
3. 修改脚本中的路径和脚注锚点文本
4. 运行对应脚本生成 .docx

```bash
python generate_docx_full.py
```

详见 `工作流程方案.md` 中的完整说明。
