#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""verify_docx.py — 《历史研究》体例交付前验证（基准 historical-research-format skill）

用法：
    python verify_docx.py <docx> [--header "页眉文字"] [--header-odd "..." --header-even "..."]
        [--expect-images N] [--expect-tables N] [--expect-footnotes N] [--expect-author] [--quiet]

全部通过 exit 0；任一失败 exit 1 并列出失败项。
"""
import argparse
import re
import sys
import zipfile

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

PARA_RE = re.compile(r"<w:p\b[^>]*>.*?</w:p>|<w:p\b[^>]*/>", re.S)
RE_FN_SEP_ATTR = re.compile(r'w:type="(?:separator|continuationSeparator|continuationNotice)"')


def ptext(p):
    return "".join(re.findall(r"<w:t[^>]*>([^<]*)</w:t>", p))


def count_real_footnotes(fn_xml):
    if not fn_xml:
        return 0
    cnt = 0
    for mo in re.finditer(r"<w:footnote\b([^>]*)>(.*?)</w:footnote>", fn_xml, re.S):
        attrs = mo.group(1)
        if RE_FN_SEP_ATTR.search(attrs):
            continue
        id_m = re.search(r'w:id="(-?\d+)"', attrs)
        fid = int(id_m.group(1)) if id_m else 0
        if fid < 0:
            continue
        cnt += 1
    return cnt


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("docx")
    ap.add_argument("--header", default=None)
    ap.add_argument("--header-odd", default=None)
    ap.add_argument("--header-even", default=None)
    ap.add_argument("--expect-images", type=int, default=None)
    ap.add_argument("--expect-tables", type=int, default=None)
    ap.add_argument("--expect-footnotes", type=int, default=None)
    ap.add_argument("--expect-kaiti-quotes", type=int, default=None)
    ap.add_argument("--expect-author", action="store_true")
    ap.add_argument("--quiet", action="store_true")
    args = ap.parse_args()
    fails, passes = [], []

    def check(name, ok, detail=""):
        (passes if ok else fails).append(name)
        if not args.quiet:
            print("%s %s%s" % ("[PASS]" if ok else "[FAIL]", name, (" — " + detail) if detail else ""))

    z = zipfile.ZipFile(args.docx)
    check("zip 完整性", z.testzip() is None)
    names = z.namelist()
    doc = z.read("word/document.xml").decode("utf-8")
    st = z.read("word/styles.xml").decode("utf-8")

    m = re.search(r"<w:docDefaults>.*?</w:docDefaults>", st, re.S)
    dd = m.group(0) if m else ""
    check("docDefaults 中西文字体（TNR/宋体）", 'w:ascii="Times New Roman"' in dd and 'w:eastAsia="宋体"' in dd)
    check("docDefaults 字号小四（sz=24）", '<w:sz w:val="24"/>' in dd)
    check("docDefaults 固定值20磅行距", 'w:line="400" w:lineRule="exact"' in dd)
    check("docDefaults 关闭网格对齐", 'w:snapToGrid w:val="0"' in dd)
    check("docDefaults 首行缩进 2 字符", 'firstLineChars="200"' in dd)
    check("docDefaults 两端对齐", 'w:val="both"' in dd)

    check("页面 A4", 'w:w="11906" w:h="16838"' in doc)
    check("页边距（上下 2.54/左右 3.17cm）", 'w:top="1440" w:right="1800"' in doc)
    check("脚注①编号 + 每页重排", "decimalEnclosedCircle" in doc and "eachPage" in doc)
    ftrs = [n for n in names if re.search(r"word/footer[^/]*\.xml$", n)]
    check("页脚引用存在", "footerReference" in doc and bool(ftrs))
    check("页脚 PAGE 字段", bool(ftrs) and any("PAGE" in z.read(n).decode("utf-8") for n in ftrs))
    if args.header_odd and args.header_even:
        hdrs = [z.read(n).decode("utf-8") for n in names if re.search(r"word/header[^/]*\.xml$", n)]
        settings = z.read("word/settings.xml").decode("utf-8") if "word/settings.xml" in names else ""
        check("启用奇偶页页眉（evenAndOddHeaders）", "evenAndOddHeaders" in settings)
        check("奇数页页眉文字正确", any(args.header_odd in h for h in hdrs))
        check("偶数页页眉文字正确", any(args.header_even in h for h in hdrs))
    elif args.header:
        hdrs = [n for n in names if re.search(r"word/header[^/]*\.xml$", n)]
        check("页眉文字正确", any(args.header in z.read(n).decode("utf-8") for n in hdrs))

    check("正文无 SimSun 西文字体残留", doc.count('w:ascii="SimSun"') == 0)
    check(
        "正文楷体已归一为标准楷体",
        not re.search(r'w:eastAsia="(?:楷体_|Kaiti\s*SC|方正楷体|STKaiti|DFKai|BiaoKai)[^"]*"', doc, re.I),
    )

    paras = PARA_RE.findall(doc)
    nonempty = [p for p in paras if ptext(p).strip()]
    if nonempty:
        first = nonempty[0]
        check(
            "标题黑体三号居中",
            'w:eastAsia="黑体"' in first and 'w:val="32"' in first and '<w:jc w:val="center"/>' in first,
            ptext(first)[:24],
        )
    if args.expect_author:
        check(
            "署名宋体小四居中",
            any(
                'w:eastAsia="宋体"' in p and 'w:val="24"' in p and '<w:jc w:val="center"/>' in p
                for p in nonempty[:6]
            ),
        )

    meta = next((p for p in nonempty if re.match(r"^[【\[]?\s*(摘\s*要|内容提要|提\s*要)", ptext(p).strip())), None)
    if meta:
        check(
            "摘要楷体小四无缩进",
            'w:eastAsia="楷体"' in meta and 'w:val="24"' in meta and ('w:firstLineChars="0"' in meta or 'w:firstLine="0"' in meta),
        )

    h1 = next(
        (
            p
            for p in nonempty
            if re.match(r"^[一二三四五六七八九十]+、", ptext(p).strip()) and not ptext(p).strip().startswith("一、本集")
        ),
        None,
    )
    if h1:
        check(
            "一级标题黑体三号居左缩进",
            'w:eastAsia="黑体"' in h1 and 'w:val="32"' in h1 and '<w:jc w:val="left"/>' in h1 and 'w:firstLineChars="200"' in h1,
            ptext(h1)[:20],
        )
    h2 = next((p for p in nonempty if re.match(r"^（[一二三四五六七八九十]+）", ptext(p).strip())), None)
    if h2:
        check(
            "二级标题黑体小三居左缩进",
            'w:eastAsia="黑体"' in h2 and 'w:val="30"' in h2 and '<w:jc w:val="left"/>' in h2 and 'w:firstLineChars="200"' in h2,
            ptext(h2)[:20],
        )
    body = next((p for p in nonempty if len(ptext(p).strip()) > 80 and 'w:eastAsia="楷体"' not in p), None)
    if body:
        check(
            "正文宋体小四缩进 2 字符固定值行距",
            'w:eastAsia="宋体"' in body and 'w:val="24"' in body and 'w:firstLineChars="200"' in body and 'w:line="400"' in body,
        )
    if args.expect_kaiti_quotes is not None:
        k_body = [
            p for p in nonempty
            if 'w:eastAsia="楷体"' in p
            and not re.match(r"^[【\[]?\s*(?:摘\s*要|内容提要|提\s*要|关键词|关\s*键\s*词)", ptext(p).strip())
            and not re.match(r"^(?:Abstract|Key\s*words?)\s*[:：]", ptext(p).strip(), re.I)
        ]
        check("正文原楷体引文保留", len(k_body) >= args.expect_kaiti_quotes, "doc=%d expect>=%d" % (len(k_body), args.expect_kaiti_quotes))

    if "word/footnotes.xml" in names:
        fn = z.read("word/footnotes.xml").decode("utf-8")
        n_fn = count_real_footnotes(fn)
        check("脚注小五（sz=18）", fn.count('w:val="18"') > 0)
        check("脚注无 Arial", "Arial" not in fn)
        if args.expect_footnotes is not None:
            check("脚注数量与预期一致", n_fn == args.expect_footnotes, "doc=%d expect=%d" % (n_fn, args.expect_footnotes))
    elif args.expect_footnotes:
        check("脚注数量与预期一致", False, "文档无脚注部件")

    if args.expect_images is not None:
        n_img = len(re.findall(r"<w:drawing\b", doc))
        check("图片数量保留", n_img == args.expect_images, "doc=%d expect=%d" % (n_img, args.expect_images))
    if args.expect_tables is not None:
        n_tbl = len(re.findall(r"<w:tbl\b", doc))
        check("表格数量保留", n_tbl == args.expect_tables, "doc=%d expect=%d" % (n_tbl, args.expect_tables))

    print()
    print("结果：%d 通过，%d 失败" % (len(passes), len(fails)))
    sys.exit(1 if fails else 0)


if __name__ == "__main__":
    main()
