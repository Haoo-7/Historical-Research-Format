# 踩坑记录（history-forum-format）

## 一、源文件与合册前处理的坑

1. **假 `.docx` 真 `.doc`（OLE 魔数 `D0 CF 11 E0`）**：作者把 `.doc` 直接改扩展名为 `.docx`。Word COM 打开该文件会直接报错「文件格式与扩展名不匹配」。`prep_collection.py` 按前 8 字节魔数检测，凡属 OLE 文件一律先拷贝为临时 `.doc` 再由 Word COM `SaveAs(..., 16)` 转为真 `.docx`。
2. **`<mc:Fallback>` 内的 `<w:pict>`**：现代 Word 文档为向后兼容会在 `<mc:AlternateContent>` 里同时存放 `<mc:Choice><w:drawing>` 与 `<mc:Fallback><w:pict>`。合并前**只能转换裸 `<w:pict>`**（祖先节点不含 `mc:Fallback`），否则会重复插图。
3. **跨节空白页与 `InsertFile`**：源稿自带多余分节符会导致合册后凭空插空白页或丢失页眉定义。必须先剥离文档内部 `<w:pPr>/<w:sectPr>` 折叠为单节，再用 `Selection.InsertBreak(2)` + `Selection.InsertFile`。
4. **WPS 脚注 `w:id="0"` 坑**：WPS 生成的 `.docx` 常把 `separator` / `continuationSeparator` 放在 `w:id="220/221"`，而**真实第一条脚注使用 `w:id="0"`**！因此筛选真实脚注**绝不能用 `id > 0`**，必须按 `w:type not in ('separator', 'continuationSeparator', 'continuationNotice')` 且 `id >= 0` 判断。

## 二、Word COM 自动化坑（Windows 本机实测）

5. **`SaveAs2` 挂起**：`SaveAs2` 在无头 COM 下可能无限阻塞，**必须使用旧版 `SaveAs([ref]$dst, [ref]16)`**，且 `$dst` 需显式 `[string]`、`16` 需 `[int]`；`Close`/`GoTo` 等 `ref object` 参数同理显式类型转型或用无参 `$doc.Close($false)`。
6. **含图文档 `ExportAsFixedFormat` 挂起**：含 `<w:drawing>` 大图的全册调 `ExportAsFixedFormat` 极易挂起；应只从更新域后的定稿抽取静态目录页（剥离 `fldChar` 与附图），用独立 `powershell.exe -Sta -WindowStyle Hidden`（非 `Start-Job`）3~5 秒导出静态目录 PDF 抽检。
7. **`Headers.Item(2)` 不是偶数页**：Word COM `WdHeaderFooterIndex` 中 `1 = Primary(Odd)`、`2 = FirstPage`、`3 = EvenPages`！读取偶数页页眉/页脚必须用 `Item(3)`。
8. **安全清理超时 COM 进程**：超时排查切勿无差别杀 `WINWORD.EXE`（会误杀用户正打开的文档），应比对脚本前后 PID 或筛选 `CommandLine LIKE '%-Embedding%'`。
9. **PowerShell 脚本编码**：含中文路径或字面量的 `.ps1` 在 Windows PowerShell 5.1 必须带 UTF-8 BOM；通用工具脚本直接写纯 ASCII（用 `[char]0xXXXX` 构造固定汉字）最稳妥。

## 三、OOXML 排版与分类坑

10. **自动编号 `<w:numPr>` 与墓志/录文混用**：部分作者用自动编号 `decimal %1.` 排版**墓志行录/史料条目**（每段数十至百余字且句尾有句号），若盲目按三级标题处理会导致全文大黑体。必须结合样本长度与句末标点判定：仅全部为短无标点小标题时才归 `h3`，否则归 `body`。
11. **`japaneseCounting` / `chineseCountingThousand` 混用**：Word 中文自动编号常携带 `japaneseCounting` 或 `chineseCountingThousand`（含半角 `(%1)`）；`numbering.xml` 需统一转为 `chineseCounting` 与 `（%1）`。
12. **跨 `<w:t>` run 的 `页X` 与 `[日]` 保护**：很多脚注将 `页` 与 `79-82` 拆在两个 `<w:t>` 中，需跨 run 拼接修复为 `第79-82页`；同时去序号外 `[①]` 括号时不能误删 `[日]夫马进` 中的 `[日]`。
13. **内联公式与图片防裁剪**：正文固定值 20 磅行距（`line=400 exact`）会裁剪高于行高的图片与分式/根号 `oMath` 公式；含 `<w:drawing>` / `<w:pict>` / 独立行 `<m:oMath>` 及含大算子（`f/nary/rad/m/sSup`）段落必须切换为 `lineRule="auto"`。
14. **奇偶页不同页眉 + 目录/凡例完全静音**：启用 `<w:evenAndOddHeaders/>` 后，若仅删除目录/凡例的 `headerReference` 可能继承默认页眉或空白占位不足，必须为其奇（`default`）偶（`even`）页都显式绑定空部件 `header_empty.xml` / `footer_empty.xml`；且确保无 `<w:titlePg/>` 与无旧 `pBdr`。
15. **超长目录条目双行折行**：标题等效长度 `cjk_equiv >= 26.5` 时直接放 `标题 + Tab + 作者 + PAGEREF` 会把作者名推至下缘或缩进丢失；在标题末尾加入 `<w:tab/><w:br/><w:tab/>` 可使第 1 行保留尾部点线、第 2 行从左边起带前导点线紧贴右侧 `作者 页码`（`505.45pt`）。
16. **个人姓名提取与空格名字**：部分投稿署名为 `深圳大学赵紫涵`（无空格黏连）或 `蔡 嘉 樂`（字间加空格）或 `杨文倩 / （信阳师范大学……）`（学校在括弧第二行）；提取目录作者时需剥离单位词缀与括弧并合并单字空格，同时不改动正文显示文字。

## 四、楷体引文保留与成品装帧排版的坑

17. **楷体引文必须按源文东亚字体继承链解析，严禁按双引号或 `w:cs` 推断**：
    - 绝不可自动将宋体双引号内文字改为楷体，只能忠实保留原稿本来就是楷体的引文；
    - 绝不可读取 `w:rFonts/@w:cs`（许多宋体正文底层残留 `w:cs="楷体"`），须严格沿 `rPr → rStyle → pPr/rPr → pStyle → docDefaults` 解析 `eastAsia`（`eastAsia` 为空时才回退 `ascii`/`hAnsi`），并将 `楷体_GB2312` / `Kaiti SC*` / `方正楷体_GBK` / `STKaiti` 等变体统一归一为标准 `"楷体"`；
    - 楷体保留仅限于 `body` 角色（标题、署名、图表题、图注、表格、脚注等一律按规范转黑体/宋体）；
    - 原文整段楷体引文若原本带 `left >= 300 twips` 块缩进，须保留 `left="480"`（2 字符；原带 `right >= 300` 时一并保留 `right="480"`），并保留原段无首行缩进（`firstLine="0"`）或有首行缩进（`480`）设计。
18. **`lxml` 代理对象 `id(r)` 不可跨遍作为 run 键**：`lxml` 在多次遍历同一段落树（如先解析字体、后重排 `restyle_para`）时会临时重建并复用 Cython 代理对象地址；记录段落内楷体 run 集合**必须使用顺序下标 `ri`**（跳过 `m:oMath` 内 run，且不在计算与写入之间删除目标范围前的 `<w:r>`），绝不能把 `id(r)` 存进集合跨函数传递。
19. **Word COM 另存为会剥离与 `docDefaults` 相同的显式 `w:sz`**：`Word COM SaveAs(..., 16)` 会自动删除正文/目录/楷体引文 run 上等于 `<w:docDefaults>` 默认字号（如 `sz="24"`）的 `<w:sz>` 属性。因此 `format_collection.py` 必须确保补全 `docDefaults`（若原档缺少 `pPrDefault` / `rPrDefault` 须新建），而各类校对与对比脚本也必须允许 run 省略 `<w:sz>`（视为继承 `docDefaults`）。
20. **成品书籍双面装帧：封面、同节目录凡例、奇右页启始与无白页封底**：
    - 成品顺序应为：**封面**（`sect0`，`pgMar=0,0,0,0` + 相对 page 全幅 `<wp:anchor behindDoc="1">`）→ **封二空白**（`sect1`）→ **`目　录` + 超链接点线目录（`<w:hyperlink w:anchor="_PaperN">`）+ `凡例` 同节**（`sect2`，12 篇以上适度收紧为 `line=320/after=80`）→ **短目录自动第 4 页补白**（`--front-pad-blank auto` 按页高 twips `<= 13650` 判断是否 1 页）→ **第 1 篇论文固定在物理第 5 页右页、印刷页码 `1`** → 其余论文 → **封底**；
    - **防封底前多出一张空白页**：末篇论文结尾的 `<w:sectPr>` 必须直接嵌入末篇最后一个 `<w:p>` 的 `<w:pPr>`（若末尾是表格则补一个 1pt carrier 段落），不可单独悬空新起一段放 `<w:sectPr>`；
    - **空页眉与图像/书签审计**：`header_empty.xml` / `footer_empty.xml` 需带 `pBdr val="none"` 彻底压制样式底线，核验时需区分真实边框与 `val="none"` 静音边框，并剔除封面/封底全幅图后再校验正文图片上限（`<= 5,274,310 EMU`）；`word_finalize.ps1` 定位末篇书签应从 `Sections.Count` 向下匹配 `_Paper$b`，不可写死 `Sections.Count - 2`。
21. **先 3 秒预检目录页数，再跑长耗时全书 Word COM**：数百页合册在 Word COM 更新全书域耗时较长；调整目录/凡例/补白逻辑后，可先对预排版 `.docx` 跑 `preview_toc.py` + `export_preview_pdf.ps1` 在数秒内实测目录+凡例实际占 `1` 页还是 `2` 页，确认无奇数页错位风险后再启动全量 `word_finalize.ps1`。
22. **合册必须冻结论文内部 `SEQ` 域**：部分单篇作者用 `SEQ 图` / `SEQ 表` 自动编号图题（如 `图 1`）。合并成一集后一旦由 Word COM 统一 `Fields.Update()`，`SEQ` 会跨越分节全局递增，导致后篇独图莫名变成 `图 4`。须在排版前先将正文中 `SEQ` 域（含文本框内 `fldChar`/`fldSimple`）冻结为合册前的本篇静态数字，仅保留目录 `PAGEREF` 与页脚 `PAGE` 动态更新。
23. **四周绕排 / 衬底浮动图 + 浮动文本框图题在 `小四 20pt` 改排必崩**：部分源稿把小图设为 `wrapSquare`/`wrapNone` 并把图注放在高仅 `17pt`（`215900 EMU`）的 `<w:txbxContent>` 文本框中，再用大量空行占位定位。当合册清理空段、字号改为 `小四 20pt` 固定行距、且若 `restyle_para` 误入 `txbxContent` 时，必然引发：**图注文字变成 `12pt` 被裁剪截断、相邻文本框叠压到另一张图上、图片压住标题或脚注、正文被挤压或拦腰劈裂**。正确做法：`restyle_para` 跳过 `<w:txbxContent>`；对所有 `wrapSquare`/`wrapNone`（或附带 `<w:txbxContent>` 图题、或紧接标准 `图X` 题却插在段落内的 `wrapTopAndBottom`）的浮动组，按行桶与 X 坐标顺序拆成纯居中 `<wp:inline>` 独立图段 + 居中标准图题段，杜绝浮动重叠与文字夹缝。
24. **摘要与关键词统一不加粗**：不少投稿人自行把 `摘要：` / `关键词：` 甚至冒号加粗，若用 `bold_mode="keep"` 会造成同册内前几篇不加粗、后几篇加粗的不一致观感。合册与单篇 `abstract`/`en_abstract` 应统一设 `bold_mode="off"`。
25. **合册必须冻结失效交叉引用（孤立 `REF`/`NOTEREF`/`PAGEREF`），否则 Word `Fields.Update()` 会覆写为 `错误!未找到引用源。`**：部分作者单篇正文中保留着指向已删书签 `_Ref...` 的交叉引用域（尤其常见于 `footnotes.xml` 中连续多条 `REF _Ref... \h \* MERGEFORMAT`），原稿因未更新域而仍显示完整的引文缓存文本；一旦全书执行 `word_finalize.ps1` 的 `Fields.Update()`，Word 找不到目标书签就会将引文替换为 `错误!未找到引用源。`。`format_collection.py` 必须在首轮与 `fix_footnotes()` 前按 `(document.xml, footnotes.xml)` 存活书签集冻结所有失效 `REF`/`NOTEREF`/`PAGEREF`（保留非错缓存显示文本），同时保持有效 `_Toc...`/`_Ref...`/`_PaperN` 域动态更新；`verify_collection.py` 同步拦截遗留孤立引用与域错误文本。
26. **空 `<w:hyperlink>` 与空 `HYPERLINK` 域在 `Fields.Update()` 时会被 Word 自动展开成蓝色长 URL**：作者从网页/AI 工具复制文献时常在句中残存零可见文本的空 `{ HYPERLINK "url" }` 域，合册合并后变为无显示文字的 `<w:hyperlink r:id="..."/>`。一旦执行 `word_finalize.ps1` 的全书更新域，Word 会把整条 URL 填充成正文里的蓝色带下划线文字并严重破坏中文齐行间距与版心。须在 `format_collection.py` 排版前与 `fix_footnotes()` 前清理所有非书签空 `<w:hyperlink>` 与空 `HYPERLINK` 域，并同步清除知网复制残留私有区字符（`U+E5C0–U+E5FF`）及脚注尾随空白；`verify_collection.py` 同步拦截 `empty_hl=0` 与 `pua=0`。
27. **拆箱 `<w:txbxContent>` 时不可遗漏 `<w:sym>` 符号字符**：部分作者用 `Wingdings 2`（如 `00A3`）`<w:sym>` 充当印文/碑刻缺字方框 `□`。提取浮动文本框题注时若只读 `<w:t>` 会把 `“□夫人印”` 丢失成 `“夫人印”`，必须使用同时读取 `<w:t>` 与 `<w:sym>`（将已知方框符转为 `\u25a1`）的文本提取器。
28. **题注防跨页撕裂、误链与行内切图行距**：所有题注、`tbl_unit`、标题及图片段应启用 `<w:keepLines/>` 防止两行表/图题被分页腰斩；图下方题注（`prev_role == "image"`）不可再用 `keepNext` 链到紧跟其后的另一幅 `image`，避免把两组独立图表强绑导致前页大片留白；`<w:tbl>` 若因原稿把 `表X` 题注误置表下且表内无脚注，可先调回表上方以合“表题居上”；含行内 `<w:drawing>` / `<w:pict>` 的 `body` 段落须改用 `lineRule="atLeast"`（`400 twips`），兼顾普通行 20 磅并与高图版字形自动让行不叠压；英语题摘前的纯英文题名应取消中文两字首行缩进，`en_abstract` 用宋体而非楷体。
29. **「真引文」改楷体 vs「双引号词」保持宋体**：学术论文里大量双引号并非引文，而是术语、行话、街区地名、帮派/票据专名、表格/名册表头栏目名（如“住址”栏、“每月平均银数”）、两字评价词（如送汇“太缓”）以及结语中对前文观点的回指。若简单用正则把 `“[^”]+”` 批量改楷体，版面会花且不符合史学排印惯例。应先用 `apply_kaiti_quotes.py --list-quotes` 导出片段与上下文逐条甄别，仅将真正的文献/档案/调查/公文条款直引的**引号内文字**设为 `楷体`（保留外层 `“` `”` 为宋体，避免 Windows 楷体弯引号留白过宽），并断言全文可见文本与 `footnoteReference` 100% 不变。
30. **Word 弹「发现无法读取的内容」但 `verify_docx.py` 全过（OOXML schema 严格性）**：Microsoft Word（区别于 LibreOffice/WPS）会对包内每个部件执行严格 schema 校验，以下三类问题会直接导致文档被判为损坏：① **`docProps/core.xml` 重复 `<dc:title>`**：`python-docx` 默认模板自带空的自闭合 `<dc:title/>`，若代码用 `if "<dc:title>" in core` 判断会漏匹配并追加第二个 `<dc:title>`，违反 `CT_CoreProperties`（`maxOccurs="1"`）；② **子元素顺序违规**：`<w:pPr>` 中 `w:keepNext` 须在 `spacing/ind/jc` **之前**、`w:jc` 须在 `spacing/ind` **之后**、`w:sectPr` 须在末尾（历史版本 `format_docx.py` 曾写成 `jc + keepNext + spacing + ind`）；`<w:rPr>` 中 `w:i`/`w:iCs` 须位于 `w:rFonts` 与 `w:sz`/`w:szCs` **之间**；③ **缺失 `xmlns:r` 命名空间**：若源稿 `<w:document>` 未声明 `xmlns:r`，向 `<w:sectPr>` 写入 `footerReference`/`headerReference` 的 `r:id` 会产生非良构 XML。交付前务必运行 `scripts/strict_check_docx.py` 拦查。
31. **真引文内部还要区分「完整长引句/块引文」与「随文短引/部分引」**：按《历史研究》排印惯例，嵌入正文句子中、只节引片语或分句（未引全句/全段）的引文**保持宋体**；仅完整长引句（引号内文字改楷体、外层弯引号保持宋体）与独立成段引文才改楷体。`apply_kaiti_quotes.py` 导出清单审核时须同步做两层筛选。
32. **脚注精确页码核定、OCR 陷阱与无页码附录写法**：补核或审计脚注页码时，禁止以全文页码范围（如 `第57—66页`、`pp. 3-43`）替代具体引证页码；切忌将 PDF 页序直接当成印刷页码，须核对页眉/页脚偏移，并警惕 OCR **页脚反序数字**（如 `'5 7'`=`75`、`'8 5'`=`58`）和**数字间插入空格**（如 `75. 37%`）；原书附录确无印刷页码时直接写`附录一《……》`，**无需额外标注`（无页码）`**；仅存无页码 `.epub` 电子版时不臆造纸书页码。
33. **手术修改 `word/footnotes.xml`、锁文件与 Word COM 终检**：当用户已手动微调或通过 AI 检测、只要求修改脚注或页码时，严禁重建 `.docx`；直接编辑 `word/footnotes.xml`（注意 `w:id` 从 `2` 起算，`fn N` → `w:id = N+1`），并断言 `word/document.xml` SHA-256 字节完全一致；写入前检查 `~$*.docx` 锁文件，遇占用另存新文件而不强杀 Word；Windows 下补跑 Word COM 只读打开（`Documents.Open(..., $false, $true)` + `ComputeStatistics`）确认无损坏弹窗。
