# Historical-Research-Format

<p align="center">
  <img src="./assets/readme/hero@2x.png" width="100%" alt="Historical-Research-Format：把 Word 原稿原位改成《历史研究》版式。左侧是字体混杂、单倍行距、正文带 [1] 夹注的 Word 原稿（只读），中间朱笔标注三项改写动作（夹注转真脚注、字体字号行距缩进、补页脚页码），右侧是同文改造后的期刊页面：黑体三号标题、楷体关键词、宋体正文首行缩进、当页下①脚注与居中页码。图中论文与引证为合成样例">
</p>

<p align="center">
  <a href="https://github.com/Haoo-7/Historical-Research-Format/releases"><img src="https://img.shields.io/github/v/release/Haoo-7/Historical-Research-Format?label=%E7%89%88%E6%9C%AC&color=9e2a2b&labelColor=454545&style=flat" alt="版本"></a> <img src="https://img.shields.io/badge/%E8%BE%93%E5%85%A5%E6%A0%BC%E5%BC%8F-Word%20%C2%B7%20WPS%20%28.docx%29-9e2a2b?style=flat&labelColor=454545" alt="输入格式: Word · WPS (.docx)"> <img src="https://img.shields.io/badge/Python-3.10%2B-9e2a2b?style=flat&labelColor=454545" alt="Python: 3.10+">
  <br>
  <img src="https://img.shields.io/badge/%E6%9C%9F%E5%88%8A%E8%A7%84%E8%8C%83-%E3%80%8A%E5%8E%86%E5%8F%B2%E7%A0%94%E7%A9%B6%E3%80%8B%20%C2%B7%20%E3%80%8A%E5%8F%B2%E6%98%9F%E3%80%8B-9e2a2b?style=flat&labelColor=454545" alt="期刊规范: 《历史研究》 · 《史星》"> <img src="https://img.shields.io/badge/%E8%84%9A%E6%B3%A8-%E2%91%A0%20%E7%BC%96%E5%8F%B7%E6%AF%8F%E9%A1%B5%E9%87%8D%E6%8E%92-9e2a2b?style=flat&labelColor=454545" alt="脚注: ① 编号每页重排"> <a href="https://github.com/Haoo-7/Historical-Research-Format/blob/main/LICENSE"><img src="https://img.shields.io/badge/MIT-9e2a2b?style=flat" alt="MIT"></a>
</p>

把写好的 docx（Word / WPS 原生稿件）**原位改造**成《历史研究》期刊格式：原文一字不改，只换版面。

不写 Markdown 也能投——作者在 Word 里怼完稿子，一条命令换回期刊版式。

仓库：https://github.com/Haoo-7/Historical-Research-Format

## 30 秒上手

```bash
npx skills add Haoo-7/Historical-Research-Format
```

装好后对 Agent 说一句「把这篇 word 稿子排成《历史研究》格式」就行。也可以把仓库地址直接发给 Agent，让它装。

不想装 skill，直接跑脚本：

```bash
python3 scripts/format_docx.py 稿子.docx
# → 稿子_历史研究格式.docx（源文件只读，永不覆盖）

python3 scripts/verify_docx.py 稿子_历史研究格式.docx --expect-footnotes 36
```

## 改什么，不改什么

<p align="center">
  <img src="./assets/readme/scope@2x.png" width="100%" alt="左右两栏对照：左栏列出脚本会改的六项——中西文字体分治、字号、行距与缩进、脚注①编号与每页重排、A4 页面与页边距、页脚居中页码；右栏列出脚本不碰的六项——正文与脚注的每个字、图片、表格内容、批注与修订、段落顺序、源文件本身">
</p>

左边六项是脚本真正写进 docx 的参数，右边六项它碰都不碰。所以这是「排版」，不是「改稿」：

- **不动**：正文与脚注的每一个字、图片、表格内容与版式、批注与修订、段落切分与顺序；
- **只改**：中西文字体分治、字号、行距与缩进、标题层级、脚注编号与样式、页面设置、页脚页码。

## 怎么做的

<p align="center">
  <img src="./assets/readme/workflow@2x.png" width="100%" alt="四步流水线：01 盘点识别标题层级与脚注来源，02 XML 手术改字体行距脚注页码，03 20 项验证不通过不交付，04 交付新文件与引证缺口清单">
</p>

1. **盘点**——识别标题、摘要/关键词与各级标题，判定脚注是**真 Word 脚注**还是正文里的 `[n]` 夹注；
2. **XML 手术**——纯标准库解开 docx，按参数重写段落与 run 属性，重建脚注部件；
3. **20 项验证**——`verify_docx.py` 逐项检查，退出码非 0 就不交付；
4. **交付**——新 docx + 识别统计 + 脚注路径 + 引证缺口清单。

两种脚注路径自动分流：真脚注直接规范编号与字体，注释文字原样保留；`[1]` 夹注则先转真脚注（删文末注释节、按文档顺序建条目）再规范。找不到注释节时不动原文，把未匹配的编号列出来交给你。

## 识别规则

| 对象 | 规则 | 版式 |
|---|---|---|
| 标题 | 第一个非空段落（≤60 字） | 黑体三号 · 居中 |
| 摘要 / 关键词 | 以 摘要 / 提要 / 关键词 开头 | 楷体小四 |
| 一级标题 | `一、` 起头 | 黑体三号 · 居左 · 缩进 2 字符 |
| 二级标题 | `（一）` 起头 | 黑体小三 |
| 三级标题 | `1、` 起头 | 黑体四号 |
| 四级标题 | `（1）` 起头 | 宋体加粗小四 |
| 正文 | 其余段落 | 宋体 / Times New Roman 小四 · 1.5 倍行距 · 段前后 0.5 行 · 首行缩进 2 字符 |
| 脚注 | 真脚注，或 `[n]` 夹注转来的 | 宋体小五 · ① 编号 · 每页重排 |

## 配置

- **格式参数**：默认实现《历史研究》/《史星》审稿自检表体系，完整参数表见 `references/format-spec.md`。换目标期刊时改 `scripts/format_docx.py` 顶部常量区（集中在一处），或把该刊格式要求交给 Agent 重设。
- 无需密钥、无需初始化、不联网。

## v1.1.0 新增（2026-12）

- **真引文改楷体（`scripts/apply_kaiti_quotes.py`）**：严格区分「**真正的文献/档案直引**」（改 `楷体`，外层 `“` `”` 保持宋体，避免弯引号留白过宽）与「**非引文的双引号词**」（术语、行话、街区地名、表头栏目名、简短评价词与回指词，保持宋体）；提供 `--list-quotes` 导出上下文供甄别 + `--quotes <json>` 原位修改并强制断言全文文字与脚注引用 100% 一致。
- **OOXML 严格包级校验（`scripts/strict_check_docx.py`）**：拦截 Microsoft Word 严格校验但 LibreOffice/WPS 常放行的 `docProps/core.xml` 重复 `<dc:title>`、`CT_PPr`/`CT_RPr`/`CT_SectPr` 子元素顺序违规、缺失 `xmlns:r` 与脚注 `refs/ids` 不一致。
- **缺陷修复（`scripts/format_docx.py`）**：
  - 修复 `<w:pPr>` 子元素顺序缺陷（旧版 `jc + keepNext + spacing + ind` 违反 `CT_PPr` schema，现严格按 `keepNext → numPr/pBdr/shd/tabs → spacing → ind → jc → sectPr` 输出）；
  - 修复源稿 `<w:document>` 未声明 `xmlns:r` 时写入 `headerReference`/`footerReference` 导致非良构 XML 的问题；
  - 集成原稿楷体引文继承保留与 WPS `w:id="0"` 脚注兼容。
- **合册完整流水线**：并入 `history-forum-format` 的多篇论文合册工具链（`prep_collection.py`、`merge_collection.ps1`、`format_collection.py`、`preview_toc.py`、`export_preview_pdf.ps1`、`word_finalize.ps1`、`verify_collection.py`），支持满版封面/封底、超链接点线目录+凡例同节、双面印刷补白、奇偶页眉与三线表/浮动图规范化。

## 验证与排查

```bash
<python> tests/test_pipeline.py          # 离线回归：原有单篇双路径 fixture
<python> tests/test_format.py            # 离线回归：单篇/WPS/楷体引文/合册/真引文补标/严格校验
<python> scripts/verify_docx.py <docx> --expect-footnotes N --expect-images N --expect-tables N
<python> scripts/strict_check_docx.py <docx>
```

`tests/` 不依赖编辑器、不联网，装了 Python 就能跑。排查先读 `references/pitfalls.md`（OOXML 手术的实测坑与验证清单）。

## 与 md2docx-historypaper-skill 的分工

|  | 本仓库 | [md2docx-historypaper-skill](https://github.com/Haoo-7/md2docx-historypaper-skill) |
|---|---|---|
| 输入 | 已有的 docx | Markdown |
| 做法 | 原位改造现有 `document.xml` | 经 editor_sdk 从零重建 docx |
| 依赖 | 纯 Python 标准库 | WorkBuddy 宿主的 editor_sdk |
| 适合 | 在 Word / WPS 里直接写稿的人 | 在 Obsidian / 纯文本里写稿的人 |

两者互不依赖，可单独安装。

## 适用边界

- 只排格式，不改内容：不润色文字、不补页码、不改写引证——引证缺口只出清单（缺页码就列出来，不编造）。
- 表格内文字只统一字体，保留原字号与版式；图片段落整体跳过。
- 源文件页眉保留、在报告中提示；旧页脚引用替换为期刊页脚。
- 不用于：Markdown 源转 docx（走上面的兄弟 skill）、docx / PDF 转 md、非论文文档排版。
- 复杂文档（多级列表、域代码、主控文档、大型修订）未实测，报告里会如实说明。

## 依赖、平台与数据边界

- Python ≥ 3.10（仅标准库）。
- 已在 Windows + Git Bash 实测（含中文文件名）；macOS / Linux 未实测（纯标准库，预期可用）。
- 无凭据、不联网；只读源文件、只写用户指定的输出文件；不保存任何论文内容。

## 文件说明

| 文件 | 作用 |
|---|---|
| `SKILL.md` | Agent 执行主流程（触发词在 description 里） |
| `scripts/format_docx.py` | 原位改造：盘点 + 识别 + XML 手术 + 夹注转脚注 + 楷体引文保留 |
| `scripts/apply_kaiti_quotes.py` | 真引文改楷体（`--list-quotes` 导出候选 / `--quotes` 原位改字号字体且不改内容） |
| `scripts/verify_docx.py` | 交付前格式验证（退出码非 0 即有问题） |
| `scripts/strict_check_docx.py` | OOXML 包级严格校验（`core.xml` 单例、子元素顺序、良构性与脚注对应） |
| `scripts/prep_collection.py` 等 | 论坛论文集合册流水线（需 Windows + Word COM） |
| `tests/test_pipeline.py` / `tests/test_format.py` | 离线回归测试 |
| `references/format-spec.md` | 《历史研究》格式与注释体例参数表 |
| `references/pitfalls.md` | OOXML 手术踩坑与验证清单 |
| `assets/readme/hero@2x.png`<br>`assets/readme/scope@2x.png`<br>`assets/readme/workflow@2x.png` | README 实际引用的配图（2 倍图，跨平台渲染一致） |
| `assets/readme/*.svg` | 上述配图的矢量源文件，改图后需重新导出 |

## 配图重新导出

改过 SVG 后用 Chrome / Edge 无头渲染导出 2 倍图（`--window-size` 与 SVG 的 viewBox 一致）：

```bash
chrome --headless=new --default-background-color=00000000 --force-device-scale-factor=2 --window-size=1200,470 --screenshot=assets/readme/hero@2x.png "file://$PWD/assets/readme/hero.svg"
chrome --headless=new --default-background-color=00000000 --force-device-scale-factor=2 --window-size=1200,420 --screenshot=assets/readme/scope@2x.png "file://$PWD/assets/readme/scope.svg"
chrome --headless=new --default-background-color=00000000 --force-device-scale-factor=2 --window-size=1200,190 --screenshot=assets/readme/workflow@2x.png "file://$PWD/assets/readme/workflow.svg"
```

`--default-background-color=00000000` 保留圆角外的透明通道，避免深色模式下露出白色方角。

## 许可

MIT，见 [LICENSE](LICENSE)。
