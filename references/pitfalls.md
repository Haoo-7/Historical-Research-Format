# 踩坑记录（docx-to-historypaper）

## OOXML 手术的坑

1. **CT_RPr 子元素有严格顺序**：rFonts → b → i → color → sz → szCs → u → vertAlign。乱序 Word 可能报「内容有问题」。`make_rpr()` 按此顺序重建，只保留源 run 的 b/i/u/color/vertAlign，其余（spacing/kern/position/highlight）丢弃——这是有意的格式归一。
2. **段落标记也带字体**：pPr 里的 `<w:rPr>`（段落标记格式）同样会残留旧字体，重排 pPr 时必须一并清掉，否则「正文无 SimSun 残留」检查不过。
3. **脚注引用 run 不能整条跳过**：它带着源文档的 rFonts（常见 SimSun），只换字体、保留 `vertAlign=superscript` 上标。
4. **表格内段落要单独处理**：统一字体但**保留原字号**（窄表格强行小四会挤爆），用 `swap_fonts_in_table()`，不碰版式。
5. **含 `<w:drawing>` 的段落整体跳过**：图片锚 run 的 rPr 动了有移位风险；无文本段落（图片段常见）也跳过。
6. **一个 docx 可有多个 sectPr**（分节）：页面设置、脚注编号、页脚引用对所有 sectPr 统一施加；旧 `footerReference` 先删再挂自己的，旧 footer 部件留作孤儿（无害）。
7. **页脚部件三件套**：`word/footer_lsyj.xml` + document.xml.rels 加 Relationship + [Content_Types].xml 加 Override，缺一不可。
8. **自建 footnotes.xml 时要先补 separator 条目**（id=-1/0），真实脚注 id 从 1 起；与 md2docx 管线「id 从 2 起」不同——这里不动已有 id，只新增。

## 检测的坑

9. **标题识别取「第一个非空段落」**：若源文档开头是空段/分页符/目录，会误判——盘点报告里核对 title 段文字是否正确。
10. **摘要识别按文本前缀**（摘要/提要/关键词）：作者写「内容提要」或「【摘要】」会漏，漏了就按正文排（楷体缺失），报告里提示。
11. **夹注转换只认 `[n]`/`[^n]`** 且要求文末有对应的 `[n] 文本` 段落；注释节标题（「注释」「参考文献」）不影响识别，但注释段落必须连续位于文档尾部区域。
12. **Word 原生稿的标题可能用了「标题 1」等样式而非文字编号**：本 skill 按文字模式识别，样式标题需用户先确认文字形态，或人工在报告里指出。

## 验证清单（verify_docx.py 已固化）

zip 完整性、docDefaults（TNR/宋体、sz24、1.5 倍、firstLineChars=200、两端对齐）、A4 与页边距、脚注①编号+每页重排、页脚 PAGE、无 SimSun 西文残留、标题黑体三号居中、一级标题黑体居左、脚注小五无 Arial、脚注/图片/表格数量与预期一致。退出码非 0 即有失败项。
