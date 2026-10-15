#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""verify_docx.py — docx-to-historypaper 交付前验证（纯本地、无依赖）

用法：
    python3 verify_docx.py <docx> [--expect-images N] [--expect-tables N] [--expect-footnotes N] [--quiet]

全部通过 exit 0；任一失败 exit 1 并列出失败项。
"""
import argparse, re, sys, zipfile

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("docx")
    ap.add_argument("--expect-images", type=int, default=None)
    ap.add_argument("--expect-tables", type=int, default=None)
    ap.add_argument("--expect-footnotes", type=int, default=None)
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

    # docDefaults
    m = re.search(r"<w:docDefaults>.*?</w:docDefaults>", st, re.S)
    dd = m.group(0) if m else ""
    check("docDefaults 中西文字体（TNR/宋体）", 'w:ascii="Times New Roman"' in dd and 'w:eastAsia="宋体"' in dd)
    check("docDefaults 字号小四（sz=24）", '<w:sz w:val="24"/>' in dd)
    check("docDefaults 1.5 倍行距", 'w:line="360" w:lineRule="auto"' in dd)
    check("docDefaults 首行缩进 2 字符（Chars 自适应）", 'firstLineChars="200"' in dd)
    check("docDefaults 两端对齐", 'w:val="both"' in dd)

    # sectPr
    check("页面 A4", 'w:w="11906" w:h="16838"' in doc)
    check("页边距（上下 2.54/左右 3.17cm）", 'w:top="1440" w:right="1800"' in doc)
    check("脚注①编号 + 每页重排", "decimalEnclosedCircle" in doc and "eachPage" in doc)
    ftrs = [n for n in names if "footer" in n]
    check("页脚引用存在", "footerReference" in doc and bool(ftrs))
    check("页脚 PAGE 字段", ftrs and any("PAGE" in z.read(n).decode("utf-8") for n in ftrs))

    # 字体卫生
    check("正文无 SimSun 西文字体残留", doc.count('w:ascii="SimSun"') == 0)

    # 标题段（第一个非空段落）
    paras = re.findall(r"<w:p\b[^>]*>.*?</w:p>|<w:p\b[^>]*/>", doc, re.S)
    first = next((p for p in paras if "".join(re.findall(r"<w:t[^>]*>([^<]*)</w:t>", p)).strip()), None)
    if first:
        check("标题黑体三号居中", 'w:eastAsia="黑体"' in first and 'w:val="32"' in first
              and '<w:jc w:val="center"/>' in first, "".join(re.findall(r"<w:t[^>]*>([^<]*)</w:t>", first))[:24])
    # 一级标题抽验
    h1 = next((p for p in paras if re.match(r"^[一二三四五六七八九十]+、",
               "".join(re.findall(r"<w:t[^>]*>([^<]*)</w:t>", p)).strip())), None)
    if h1:
        check("一级标题黑体三号居左", 'w:eastAsia="黑体"' in h1 and 'w:val="32"' in h1
              and '<w:jc w:val="left"/>' in h1)

    # 脚注
    if "word/footnotes.xml" in names:
        fn = z.read("word/footnotes.xml").decode("utf-8")
        n_fn = len(re.findall(r'<w:footnote w:id="\d+">', fn))
        check("脚注小五（sz=18）", fn.count('w:val="18"') > 0)
        check("脚注无 Arial", "Arial" not in fn)
        if args.expect_footnotes is not None:
            check("脚注数量与预期一致", n_fn == args.expect_footnotes, "doc=%d expect=%d" % (n_fn, args.expect_footnotes))
    elif args.expect_footnotes:
        check("脚注数量与预期一致", False, "文档无脚注部件")

    # 内容保全
    if args.expect_images is not None:
        check("图片数量保留", doc.count("<w:drawing>") == args.expect_images,
              "doc=%d expect=%d" % (doc.count("<w:drawing>"), args.expect_images))
    if args.expect_tables is not None:
        check("表格数量保留", doc.count("<w:tbl>") == args.expect_tables,
              "doc=%d expect=%d" % (doc.count("<w:tbl>"), args.expect_tables))

    print()
    print("结果：%d 通过，%d 失败" % (len(passes), len(fails)))
    sys.exit(1 if fails else 0)

if __name__ == "__main__":
    main()
