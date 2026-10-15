# Historical-Research-Format

把写好的 docx（Word 原生稿件）**原位改造**成《历史研究》期刊格式：原文一字不改（图片、表格、批注全保留），只改版面——自动识别标题/摘要/各级标题，统一字体行距缩进，脚注规范为当页下①编号每页重排，补页脚页码；正文 [n] 夹注可自动转真脚注。

仓库：https://github.com/Haoo-7/Historical-Research-Format

## 价值

不是人人都写 Markdown——更多作者是在 Word/WPS 里直接怼稿子。没有本 skill，Agent 要么劝用户「先转 md」（内容损耗）要么逐段手改（几百次调用还容易漏）。本 skill 用一次确定性的 XML 手术完成全套改造，并用 20 项检查验收。

与 [md2docx-historypaper-skill](https://github.com/Haoo-7/md2docx-historypaper-skill) 的分工：那个从 Markdown **重建** docx；本 skill 直接**改造**现有 docx。两者互不依赖。

最终得到：一份期刊格式的输出 docx（新文件，源文件不动），外加识别统计、脚注路径、引证缺口清单。

## 安装

方式一（推荐）：把仓库地址发给 Agent——"请帮我安装这个 Skill：`https://github.com/Haoo-7/Historical-Research-Format`"。

方式二（命令行）：

```bash
npx skills add Haoo-7/Historical-Research-Format
```

手动安装：克隆或下载仓库，将目录放到 Agent 的 skills 目录（WorkBuddy 用户级为 `~/.workbuddy/skills/`）。

## 配置

- **格式参数**：默认实现《历史研究》/《史星》体系（见 `references/format-spec.md`）。换目标期刊时改 `scripts/format_docx.py` 顶部常量区，或把该刊格式要求提供给 Agent 重设。
- 无需密钥、无需初始化配置、不联网。

## 使用

安装后对 Agent 说自然语言即可触发，例如：

- "把这篇 word 稿子排成《历史研究》格式"
- "按期刊格式规范这篇 docx"
- "这篇稿子的注释是 [1] [2] 夹注，帮我转成脚注再排版"

源文件须为 .docx（.doc 先另存为 .docx）；默认输出 `<原名>_历史研究格式.docx`，可指定输出路径。

## 测试与排查

```bash
<python> tests/test_pipeline.py        # 离线回归：真脚注路径 + 夹注转换路径 + 内容保全
<python> scripts/verify_docx.py <docx> --expect-footnotes N --expect-images N --expect-tables N
```

`tests/` 不依赖 editor_sdk 与网络。排查先看 `references/pitfalls.md`。

## 依赖、平台与数据边界

- Python ≥ 3.10（仅标准库）。
- 已在 Windows + Git Bash 实测（含中文文件名）；macOS/Linux 未实测。
- 无凭据、不联网；只读源文件、写用户指定的输出文件；不保存任何论文内容。

## 适用边界

只排格式，不改内容：不润色文字、不补页码、不改写引证——引证缺口只出清单。表格内文字只统一字体、保留原字号版式；图片段落整体跳过。不用于 Markdown 源转换（走 md2docx-historypaper-skill）、docx/PDF 转 md、非论文文档排版。

## 文件说明

| 文件 | 作用 |
|---|---|
| `SKILL.md` | Agent 执行主流程（触发词在工作流的 description 中） |
| `scripts/format_docx.py` | 原位改造：盘点 + 识别 + XML 手术 + 夹注转脚注 |
| `scripts/verify_docx.py` | 交付前验证（退出码非 0 即有问题） |
| `tests/test_pipeline.py` | 离线回归测试（双路径 fixture） |
| `references/format-spec.md` | 《历史研究》格式与注释体例参数表 |
| `references/pitfalls.md` | OOXML 手术踩坑与验证清单 |

## 许可

MIT，见 [LICENSE](LICENSE)。
