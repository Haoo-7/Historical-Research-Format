---
name: historical-research-format
description: 把写好的 docx（Word/WPS 原生稿件，单篇或整组参会论文合册）原位改造成《历史研究》期刊格式：自动识别标题/摘要/各级标题，统一字体行距缩进，脚注规范为当页下①编号每页重排，补页脚页码，正文 [n] 夹注可转真脚注；支持按原文保留楷体引文及通过甄别清单将真正的文献直引设为楷体（不误改术语/地名/栏目名/回指词等非引文双引号词）；支持多篇合册装帧（封面/封底/超链接目录/奇偶页眉/三线表）与 OOXML 包级严格校验；内容原样保留（图片表格不动）、不修改源文件。当用户要求"把这篇 word 稿子排成《历史研究》格式"、"按期刊格式规范这篇 docx"、"原文件转成历史研究格式"、"把引文改成楷体"或"多篇参会稿合册排版"时使用。不用于：Markdown 源的论文转换（走 md2docx-historypaper-skill）、docx/PDF 转 md、非论文文档排版、编辑 docx 的局部内容。
metadata:
  version: "1.2.0"
agent_created: true
---

# docx → 《历史研究》格式（原位改造）

## 用途

把用户在 Word/WPS 里直接写好的 docx 稿件，原位改造成符合《历史研究》引文注释规定（《史星》审稿自检表体系）的投稿版式。与 md2docx-historypaper-skill 的分工：那个从 Markdown 重建；本 skill 不重建，直接改造现有 docx——**原文一字不改**（图片、表格、批注、修订全部保留），只改版面。

## 前置

- 纯 Python 标准库，**不依赖 editor_sdk、不联网、无凭据**；核心路径任何 Python ≥3.10 可跑。
- 源文件须为 .docx；.doc 先让用户在 Word/WPS 里「另存为 .docx」。.pdf 不做（提取损耗大，先转 docx）。
- 中文文件名与中文输出名（`<原名>_历史研究格式.docx`）均已实测。

## 工作流

### 1. 盘点（先看再改）

```text
<python> <skill-dir>/scripts/format_docx.py <源.docx> <输出.docx>
```

脚本自带盘点并随执行一起回报：识别出标题/摘要/关键词几段、各级标题几处、正文几段；脚注是**真 Word 脚注**还是**正文 [n] 夹注**；图片表格各几处。输出永远是**新文件**，源文件只读不改。

两种脚注路径自动分流：
- **真脚注**（Word 里插入的脚注）：直接规范编号与字体，注释文字原样保留。
- **夹注**（正文 [1]/[^1] + 文末注释节）：自动转为真脚注（删除文末注释节、按文档顺序建脚注条目），再走规范。注释节识别不到时不动原文，在报告里列未匹配编号交用户。

### 2. 验证（交付前必过）

```text
<python> <skill-dir>/scripts/verify_docx.py <输出.docx> --expect-footnotes N --expect-images N --expect-tables N
<python> <skill-dir>/scripts/strict_check_docx.py <输出.docx>
```

N 用第 1 步盘点的真实数字。退出码非 0 逐项修完再交付。`strict_check_docx.py` 额外拦截 Microsoft Word 严格校验但 LibreOffice/WPS 常放行的问题（`docProps/core.xml` 重复 `<dc:title>`、`CT_PPr`/`CT_RPr`/`CT_SectPr` 子元素顺序违规、缺失 `xmlns:r` 等非良构 XML）。排查先读 `references/pitfalls.md`。

### 3. 真引文改楷体（可选，按需对单篇或终稿执行）

**核心规则：真正的引文需要楷体，并非所有双引号内的词都需要楷体；真引文内部还要区分：随文短引/部分引保持宋体，只有完整长引句或独立成段引文才改楷体。**

- **改楷体**：完整长引句或独立成段引文（文献、档案、方志、调查报告、公文条款、学者原话等完整直引；行内完整长引句的引号内文字设为标准 `楷体`，外层 `“` `”` 弯引号保持宋体，避免楷体弯引号间距过宽）。
- **保持宋体（不改楷体）**：随文短引/部分引（嵌入正文句子、只节引片语或分句，未引用全句/全段者），以及街区/地名、行话术语、专名、表格或名册表头栏目名、简短评价词或结语回指词。

严禁用正则将所有双引号批量改楷体，须先导出候选列表再人工/Agent 甄别：

```text
<python> <skill-dir>/scripts/apply_kaiti_quotes.py --src <稿.docx> --list-quotes --json-out quotes_raw.json
<python> <skill-dir>/scripts/apply_kaiti_quotes.py --src <稿.docx> --out <稿_引文楷体.docx> --quotes quotes_verified.json
<python> <skill-dir>/scripts/strict_check_docx.py <稿_引文楷体.docx>
```

### 4. 多篇合册流水线（进阶，来自 history-forum-format）

仓库同时附带完整论坛论文集合册工具（需 Windows + Word COM）：`prep_collection.py` → `merge_collection.ps1` → `format_collection.py`（封面/封底/同节超链接目录与凡例/双面补白/奇偶页眉/三线表与浮动图重排/`SEQ` 与孤立 `REF` 冻结）→ `preview_toc.py` + `export_preview_pdf.ps1` → `word_finalize.ps1` → `verify_collection.py` + `strict_check_docx.py`。

### 5. 交付与回报

`present_files` 交付输出 docx。回复必须包含：① 识别与重排统计（标题/摘要/各级标题/正文段数）② 脚注路径与转换数 ③ **引证缺口清单**——逐条列出缺页码或页码范围过宽的脚注（若用户要求补核页码，必须逐条核对原件印刷页码，禁用全文范围替代单点引证；原书附录确无印刷页码时直接写`附录一《……》`，**无需加注`（无页码）`**；补不了就列出来交用户，禁止编造）④ 需人工确认项：源文件带页眉、通篇无脚注、夹注未能转换等。

> **保护已定稿/过检正文**：若用户已手动微调或通过 AI 检测，仅需修改脚注或页码时，直接手术编辑 `word/footnotes.xml`（注意 `w:id = fn + 1`），并校验 `word/document.xml` SHA-256 字节完全一致；写入前检查 `~$*.docx` 锁文件，遇占用则另存新文件而不强杀 Word；Windows 下建议补跑 Word COM 只读打开终检。

## 识别规则（依据《历史研究》标题层级惯例）

| 对象 | 规则 |
|---|---|
| 标题 | 第一个非空段落（≤60 字） |
| 摘要/关键词 | 以 摘要/提要/关键词 开头的段落 |
| 一级标题 | `^[一二三四五六七八九十]+、` → 黑体三号居左缩进 2 字符 |
| 二级标题 | `^（[一二三四五六七八九十]+）` → 黑体小三 |
| 三级标题 | `^\d+、` → 黑体四号 |
| 四级标题 | `^（\d+）` → 宋体加粗小四 |
| 正文 | 其余段落 → 宋体/Times New Roman 小四、1.5 倍行距、段前段后 0.5 行、首行缩进 2 字符 |

## 格式参数（默认值，见 `references/format-spec.md`）

页面 A4、上下 2.54cm、左右 3.17cm；标题黑体三号居中；摘要/关键词楷体小四；脚注宋体小五、①编号每页单独排序、序号置于含引文句子标点后；页脚居中页码。完整参数表与识别规则读 `references/format-spec.md`；换目标期刊时改 `scripts/format_docx.py` 顶部的格式常量区（集中在一处），或让用户提供格式文件后重设。

## 边界

- **只排格式，不改内容**：不润色文字、不补页码、不改写引证——引证质量问题只出清单。
- 表格内文字只统一字体（宋体/Times New Roman），**保留原字号与版式**；图片段落整体跳过。
- 源文件的页眉、旧页脚引用会被替换为期刊页脚；页眉内容保留但在报告中提示。
- 复杂文档（多级列表、域代码、主控文档、大型修订）未实测——报告里如实说明。

## 兼容性

- 实测平台：Windows + Git Bash，Python 3.13；macOS/Linux 未实测（纯标准库，预期可用）。
- 不依赖任何宿主能力；与 md2docx-historypaper-skill 互不依赖，可单独安装。
- frontmatter 的 `agent_created: true` 是 WorkBuddy 宿主 skill 管理要求。
