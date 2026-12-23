#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""strict_check_docx.py — OOXML 包级严格校验（补齐 verify_docx.py 的盲区）。

检查 Microsoft Word 严格校验但 LibreOffice/WPS 常放行的四类问题：
1. ZIP 完整性与全部 `.xml` / `.rels` 部件的良构性；
2. `docProps/core.xml` 中 `maxOccurs="1"` 元素重复（如 python-docx 模板自带
   `<dc:title/>` 后误追加第二个 `<dc:title>`）；
3. `document/footnotes/endnotes/header/footer` 中 `<w:rPr>`、`<w:pPr>`、`<w:sectPr>`
   的子元素顺序是否严格符合 ECMA-376 CT_* schema（如 `w:keepNext` 须在 `spacing` 前，
   `w:jc` 须在 `spacing/ind` 后，`w:i` 须在 `sz` 前）；
4. 正文 `<w:footnoteReference>` 与 `word/footnotes.xml` 真实脚注 ID 一一对应
   （按 `w:type` 排除 separator/continuationSeparator，兼容 WPS `w:id="0"` 脚注）。

用法：
  python -X utf8 strict_check_docx.py <paper.docx>
"""
import re
import sys
import zipfile

try:
    from lxml import etree
except ImportError:
    sys.exit("需要安装 lxml：pip install lxml")

RPR_ORDER = [
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike",
    "dstrike", "outline", "shadow", "emboss", "imprint", "noProof", "snapToGrid",
    "vanish", "webHidden", "color", "spacing", "w", "kern", "position", "sz",
    "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign",
    "rtl", "cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath",
]
PPR_ORDER = [
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl",
    "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens",
    "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE",
    "autoSpaceDN", "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind",
    "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc", "textDirection",
    "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr",
    "sectPr", "pPrChange",
]
SECTPR_ORDER = [
    "headerReference", "footerReference", "footnotePr", "endnotePr", "type", "pgSz",
    "pgMar", "paperSrc", "pgBorders", "lnNumType", "pgNumType", "cols", "formProt",
    "vAlign", "noEndnote", "titlePg", "textDirection", "bidi", "rtlGutter",
    "docGrid", "printerSettings", "sectPrChange",
]
CORE_SINGLETON = [
    "title", "subject", "creator", "keywords", "description",
    "lastModifiedBy", "revision", "category", "contentStatus",
]
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = f"{{{W_NS}}}"


def _local(el):
    t = el.tag
    return t.split("}", 1)[1] if isinstance(t, str) and "}" in t else str(t)


def _check_order(tree, partname, problems):
    for tag, order in (("rPr", RPR_ORDER), ("pPr", PPR_ORDER), ("sectPr", SECTPR_ORDER)):
        for parent in tree.iter():
            if _local(parent) != tag:
                continue
            names = [_local(c) for c in parent if isinstance(c.tag, str)]
            idx = [order.index(n) for n in names if n in order]
            unknown = [n for n in names if n not in order]
            if idx != sorted(idx):
                problems.append(f"{partname}: <w:{tag}> 子元素顺序违规: {names}")
            if unknown:
                problems.append(f"{partname}: <w:{tag}> 未知子元素: {unknown}")


def strict_check(path):
    problems = []
    with zipfile.ZipFile(path, "r") as z:
        bad = z.testzip()
        if bad is not None:
            problems.append(f"ZIP 损坏成员: {bad}")
        names = z.namelist()

        # 1. XML well-formedness
        for n in names:
            if n.endswith((".xml", ".rels")):
                try:
                    etree.fromstring(z.read(n))
                except Exception as exc:
                    problems.append(f"{n}: XML 非良构: {exc}")

        # 2. core.xml duplicate singletons
        if "docProps/core.xml" in names:
            core = z.read("docProps/core.xml").decode("utf-8")
            for name in CORE_SINGLETON:
                cnt = len(re.findall(rf"<(?:dc|cp):{name}\b", core))
                if cnt > 1:
                    problems.append(f"docProps/core.xml: <{name}> 重复出现 {cnt} 次（规范上限 1）")

        # 3. OOXML child order
        for n in names:
            if re.match(r"word/(document|footnotes|endnotes|footer\d*|header\d*)\.xml$", n):
                _check_order(etree.fromstring(z.read(n)), n, problems)

        # 4. footnote refs <-> ids (compatible with WPS w:id="0" real footnotes)
        if "word/document.xml" in names:
            droot = etree.fromstring(z.read("word/document.xml"))
            refs = sorted(int(el.get(W + "id")) for el in droot.iter(W + "footnoteReference"))
            if "word/footnotes.xml" in names:
                froot = etree.fromstring(z.read("word/footnotes.xml"))
                ids = sorted(
                    int(el.get(W + "id"))
                    for el in froot.findall(W + "footnote")
                    if el.get(W + "type") not in ("separator", "continuationSeparator", "continuationNotice")
                    and el.get(W + "id") is not None
                    and int(el.get(W + "id")) >= 0
                )
            else:
                ids = []
            if refs != ids:
                problems.append(f"脚注引用与条目不匹配: refs={refs[:10]}({len(refs)}) ids={ids[:10]}({len(ids)})")
            ref_count = len(refs)
        else:
            ref_count = 0

    return problems, ref_count


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if len(sys.argv) < 2:
        sys.exit("用法：python -X utf8 strict_check_docx.py <paper.docx>")
    path = sys.argv[1]
    problems, ref_count = strict_check(path)
    print(f"strict check: {path}")
    if problems:
        for p in problems:
            print("  [FAIL]", p)
        print(f"\n结果：{len(problems)} 个问题")
        sys.exit(1)
    print("  [PASS] core.xml 无重复元素")
    print("  [PASS] OOXML 元素顺序全部合规")
    print("  [PASS] 全部 XML 部件格式良好")
    print(f"  [PASS] 脚注 refs/ids 一一对应 ({ref_count})")
    print("\n结果：0 个问题")


if __name__ == "__main__":
    main()
