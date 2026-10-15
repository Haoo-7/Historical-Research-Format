#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""format_docx.py — 把写好的 docx 原位改造成《历史研究》期刊格式

用法：
    python3 format_docx.py <源.docx> [输出.docx] [--report]

不修改源文件；输出默认写到源文件同目录（名后加 _历史研究格式）。
纯标准库、纯 XML 手术：保留原文全部内容（图片/表格/批注/修订不动），
只改版面字体、标题层级、脚注编号与脚注样式、页面设置，并补页脚页码。

识别规则（依据《历史研究》标题层级惯例）：
    标题        = 第一个非空段落
    摘要/关键词 = 以 摘要/提要/关键词 开头的段落
    一级标题    = ^[一二三四五六七八九十]+、
    二级标题    = ^（[一二三四五六七八九十]+）
    三级标题    = ^\\d+、
    四级标题    = ^（\\d+）
脚注两种来源：A 真 Word 脚注（直接规范编号与字体）；
B 正文 [n]/[^n] 夹注 + 文末注释节（转换真脚注后再规范）。
"""
import json, os, re, shutil, sys, zipfile

NS_W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'

# ---------- 格式常量（《历史研究》/《史星》体系） ----------
FONT_BODY_EA, FONT_BODY_ASCII = "宋体", "Times New Roman"
SZ_BODY = 24          # 小四
SZ_TITLE, SZ_H1, SZ_H2, SZ_H3, SZ_H4 = 32, 32, 30, 28, 24  # 三号/三号/小三/四号/小四加粗
SZ_FOOTNOTE = 18      # 小五
LINE_150 = 'w:line="360" w:lineRule="auto"'

RE_H1 = re.compile(r"^[一二三四五六七八九十]+、")
RE_H2 = re.compile(r"^（[一二三四五六七八九十]+）")
RE_H3 = re.compile(r"^\d+、")
RE_H4 = re.compile(r"^（\d+）")
RE_META = re.compile(r"^(摘要|提要|关键词|关 键 词)")
RE_INLINE = re.compile(r"\[(\d{1,2})\]|\[\^(\d{1,2})\]")


def esc(s):
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def para_text(p):
    return "".join(re.findall(r"<w:t[^>]*>([^<]*)</w:t>", p))


def make_rpr(font_ea, font_ascii, sz, keep=None, bold=None, italic=None):
    """按 CT_RPr 正确顺序重建 rPr；keep 保留源 run 的 b/i/u/color/vertAlign；sz=None 表示不动字号"""
    keep = keep or {}
    parts = ['<w:rFonts w:hint="eastAsia" w:ascii="%s" w:hAnsi="%s" w:eastAsia="%s" w:cs="%s"/>'
             % (font_ascii, font_ascii, font_ea, font_ascii)]
    b = bold if bold is not None else keep.get("b")
    i = italic if italic is not None else keep.get("i")
    if b:
        parts.append("<w:b/>")
    if i:
        parts.append("<w:i/>")
    if keep.get("color"):
        parts.append('<w:color w:val="%s"/>' % keep["color"])
    if sz is not None:
        parts.append('<w:sz w:val="%d"/><w:szCs w:val="%d"/>' % (sz, sz))
    if keep.get("u"):
        parts.append('<w:u w:val="%s"/>' % keep["u"])
    if keep.get("vertAlign"):
        parts.append('<w:vertAlign w:val="%s"/>' % keep["vertAlign"])
    return "<w:rPr>%s</w:rPr>" % "".join(parts)


def run_keep_flags(rpr_inner):
    """从源 rPr 提取要保留的旗标"""
    keep = {}
    for key, pat in [("b", r"<w:b/>"), ("i", r"<w:i/>"),
                     ("color", r'<w:color w:val="([0-9A-Fa-f]{6})"/>'),
                     ("u", r'<w:u w:val="(\w+)"/>'),
                     ("vertAlign", r'<w:vertAlign w:val="(\w+)"/>')]:
        m = re.search(pat, rpr_inner)
        if m:
            keep[key] = m.group(1) if m.groups() else True
    return keep


RUN_RE = re.compile(r"(<w:r\b[^>]*>)(.*?)(</w:r>)", re.S)


def restyle_paragraph(p, font_ea, font_ascii, sz, jc=None, indent_chars=None,
                      bold=None, italic=None, spacing=True):
    """重排一个段落的 pPr 与全部文本 run（图片锚 run 不动；脚注引用 run 只换字体保留上标）"""
    # pPr（丢弃旧的段落标记 rPr，避免旧字体残留）
    m = re.search(r"<w:pPr>(.*?)</w:pPr>", p, re.S)
    old_ppr = m.group(1) if m else ""
    new_ppr = re.sub(r"<w:jc [^/]*/>", "", old_ppr)
    new_ppr = re.sub(r"<w:ind [^/]*/>", "", new_ppr)
    new_ppr = re.sub(r"<w:spacing [^/]*/>", "", new_ppr)
    new_ppr = re.sub(r"<w:rPr>.*?</w:rPr>", "", new_ppr, flags=re.S)
    ind = '<w:ind w:firstLineChars="%d"/>' % indent_chars if indent_chars is not None else \
          ('<w:ind w:firstLine="0" w:firstLineChars="0"/>' if indent_chars == 0 else "")
    jc_x = '<w:jc w:val="%s"/>' % jc if jc else ""
    sp = ('<w:spacing w:before="120" w:after="120" %s/>' % LINE_150) if spacing else ""
    built = jc_x + sp + ind
    if m:
        p = p[:m.start()] + "<w:pPr>" + built + new_ppr + "</w:pPr>" + p[m.end():]
    else:
        p = re.sub(r"(<w:p\b[^>]*>)", r"\1<w:pPr>" + built + "</w:pPr>", p, count=1)
    # runs
    def fix_run(mo):
        head, inner, tail = mo.group(1), mo.group(2), mo.group(3)
        if "<w:drawing" in inner:
            return mo.group(0)
        rpr_m = re.search(r"<w:rPr>(.*?)</w:rPr>", inner, re.S)
        keep = run_keep_flags(rpr_m.group(1)) if rpr_m else {}
        new_inner = re.sub(r"<w:rPr>.*?</w:rPr>", "", inner, flags=re.S)
        new_rpr = make_rpr(font_ea, font_ascii, sz, keep=keep, bold=bold, italic=italic)
        return head + new_rpr + new_inner + tail
    return RUN_RE.sub(fix_run, p)


def swap_fonts_in_table(tbl, font_ea, font_ascii):
    """表格内只换字体、保留原字号与加粗斜体"""
    def fix_para(mo):
        p = mo.group(0)
        def fix_run(rmo):
            head, inner, tail = rmo.group(1), rmo.group(2), rmo.group(3)
            if "<w:drawing" in inner or "<w:t" not in inner:
                return rmo.group(0)
            rpr_m = re.search(r"<w:rPr>(.*?)</w:rPr>", inner, re.S)
            keep = run_keep_flags(rpr_m.group(1)) if rpr_m else {}
            sz = None
            if rpr_m:
                szm = re.search(r'<w:sz w:val="(\d+)"/>', rpr_m.group(1))
                if szm:
                    sz = int(szm.group(1))
            new_inner = re.sub(r"<w:rPr>.*?</w:rPr>", "", inner, flags=re.S)
            return head + make_rpr(font_ea, font_ascii, sz, keep=keep) + new_inner + tail
        return RUN_RE.sub(fix_run, p)
    return re.sub(r"<w:p\b[^>]*>.*?</w:p>|<w:p\b[^>]*/>", fix_para, tbl, flags=re.S)


def build_footer_part():
    rpr = make_rpr(FONT_BODY_EA, FONT_BODY_ASCII, SZ_FOOTNOTE)
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<w:ftr %s><w:p><w:pPr><w:jc w:val="center"/><w:rPr>%s</w:rPr></w:pPr>'
            '<w:r>%s<w:fldChar w:fldCharType="begin"/></w:r>'
            '<w:r>%s<w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
            '<w:r>%s<w:fldChar w:fldCharType="separate"/></w:r>'
            '<w:r>%s<w:t>1</w:t></w:r>'
            '<w:r>%s<w:fldChar w:fldCharType="end"/></w:r>'
            '</w:p></w:ftr>') % (NS_W, rpr, rpr, rpr, rpr, rpr, rpr)


def convert_inline_citations(doc, footnotes_xml, next_id):
    """模式 B：正文 [n]/[^n] + 文末注释节 → 真脚注。返回 (doc, footnotes_xml, 转换数, 未匹配数)"""
    # 1. 找文末注释节：最后一批以 [n] 开头的段落
    paras = list(re.finditer(r"<w:p\b[^>]*>.*?</w:p>|<w:p\b[^>]*/>", doc, re.S))
    notes = {}
    notes_para_idx = set()
    for i in range(len(paras) - 1, -1, -1):
        t = para_text(paras[i].group(0)).strip()
        m = re.match(r"^\[(\d{1,2})\]\s*(.+)$", t, re.S)
        if m:
            notes[int(m.group(1))] = m.group(2).strip()
            notes_para_idx.add(i)
        elif t and not RE_META.match(t) and i > len(paras) - 40 and not notes:
            break
        elif t:
            break
    if not notes:
        return doc, footnotes_xml, 0, 0
    # 2. 删除注释节段落（从后往前）
    for i in sorted(notes_para_idx, reverse=True):
        doc = doc[:paras[i].start()] + doc[paras[i].end():]
    # 3. 正文夹注 → 脚注引用（按文档顺序分配 id）
    new_entries, converted, unmatched = [], 0, []
    def fix_para(mo):
        nonlocal converted
        p = mo.group(0)
        if "<w:footnoteReference" in p or "<w:drawing" in p:
            return p
        text = para_text(p)
        if not RE_INLINE.search(text):
            return p
        segs, last, ok = [], 0, True
        for mm in RE_INLINE.finditer(text):
            n = int(mm.group(1) or mm.group(2))
            if n not in notes:
                unmatched.append(n); ok = False; continue
            segs.append((text[last:mm.start()], None))
            segs.append(("", n))
            last = mm.end()
        segs.append((text[last:], None))
        if not ok:
            return p
        # 重建段落 runs：文本 run 继承首 run 的保留旗标
        first_rpr = re.search(r"<w:rPr>(.*?)</w:rPr>", p, re.S)
        keep = run_keep_flags(first_rpr.group(1)) if first_rpr else {}
        runs = []
        for seg_text, fn_n in segs:
            if fn_n is not None:
                runs.append('<w:r><w:rPr><w:rFonts w:hint="eastAsia" w:ascii="%s" w:hAnsi="%s" w:eastAsia="%s"/>'
                            '<w:sz w:val="%d"/><w:szCs w:val="%d"/><w:vertAlign w:val="superscript"/></w:rPr>'
                            '<w:footnoteReference w:id="%d"/></w:r>'
                            % (FONT_BODY_ASCII, FONT_BODY_ASCII, FONT_BODY_EA, SZ_BODY, SZ_BODY, next_id + converted))
                new_entries.append((next_id + converted, notes[fn_n]))
                converted += 1
            elif seg_text:
                runs.append('<w:r>%s<w:t xml:space="preserve">%s</w:t></w:r>'
                            % (make_rpr(FONT_BODY_EA, FONT_BODY_ASCII, SZ_BODY, keep=keep), esc(seg_text)))
        m = re.search(r"<w:pPr>(.*?)</w:pPr>", p, re.S)
        ppr = m.group(0) if m else ""
        return p[:mo.start() - (mo.start() if False else 0)] if False else (p.split(">", 1)[0] + ">" + ppr + "".join(runs) + "</w:p>")
    doc = re.sub(r"<w:p\b[^>]*>.*?</w:p>|<w:p\b[^>]*/>", fix_para, doc, flags=re.S)
    # 4. 脚注条目
    entries = "".join(
        '<w:footnote w:id="%d"><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>'
        '<w:ind w:firstLine="0" w:firstLineChars="0"/><w:jc w:val="both"/></w:pPr>'
        '<w:r><w:rPr><w:rFonts w:hint="eastAsia" w:ascii="%s" w:hAnsi="%s" w:eastAsia="%s"/>'
        '<w:sz w:val="%d"/><w:szCs w:val="%d"/><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r>'
        '<w:r><w:rPr><w:rFonts w:hint="eastAsia" w:ascii="%s" w:hAnsi="%s" w:eastAsia="%s"/>'
        '<w:sz w:val="%d"/><w:szCs w:val="%d"/></w:rPr><w:t xml:space="preserve"> %s</w:t></w:r>'
        '</w:p></w:footnote>'
        % (fid, FONT_BODY_ASCII, FONT_BODY_ASCII, FONT_BODY_EA, SZ_FOOTNOTE, SZ_FOOTNOTE,
           FONT_BODY_ASCII, FONT_BODY_ASCII, FONT_BODY_EA, SZ_FOOTNOTE, SZ_FOOTNOTE, esc(text))
        for fid, text in new_entries)
    if entries:
        if "<w:footnote " not in footnotes_xml:
            footnotes_xml = footnotes_xml.replace("</w:footnotes>", entries + "</w:footnotes>")
        else:
            footnotes_xml = footnotes_xml.replace("</w:footnotes>", entries + "</w:footnotes>")
    return doc, footnotes_xml, converted, unmatched


def main():
    src = sys.argv[1]
    out = sys.argv[2] if len(sys.argv) > 2 and not sys.argv[2].startswith("--") else \
        os.path.splitext(src)[0] + "_历史研究格式.docx"
    shutil.copyfile(src, out)
    zin = zipfile.ZipFile(src, "r")
    names = zin.namelist()
    data = {n: zin.read(n) for n in names}
    zin.close()
    doc = data["word/document.xml"].decode("utf-8")
    report = {"source": src, "output": out, "images": doc.count("<w:drawing>"),
              "tables": doc.count("<w:tbl>"), "actions": []}

    # 表格区间（其中的段落不动）
    tbl_spans = [(m.start(), m.end()) for m in re.finditer(r"<w:tbl>.*?</w:tbl>", doc, re.S)]

    def in_table(pos):
        return any(a <= pos < b for a, b in tbl_spans)

    # ---------- 盘点 ----------
    n_real_fn = len(re.findall(r'<w:footnote w:id="\d+">',
                               data.get("word/footnotes.xml", b"").decode("utf-8") if "word/footnotes.xml" in data else ""))
    n_inline = len(RE_INLINE.findall(para_text(doc)))
    has_footnotes_part = "word/footnotes.xml" in data
    report["real_footnotes"] = n_real_fn
    report["inline_marks"] = n_inline

    # ---------- 模式 B：夹注转脚注 ----------
    if not has_footnotes_part or n_real_fn == 0:
        if n_inline:
            fn_xml = (data["word/footnotes.xml"].decode("utf-8") if has_footnotes_part
                      else '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:footnotes %s></w:footnotes>' % NS_W)
            if 'w:type="separator"' not in fn_xml:
                fn_xml = fn_xml.replace(">", '><w:footnote w:type="separator" w:id="-1"><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>', 1)
            doc, fn_xml, conv, unm = convert_inline_citations(doc, fn_xml, 1)
            data["word/footnotes.xml"] = fn_xml.encode("utf-8")
            report["converted_inline"] = conv
            report["unmatched_marks"] = sorted(set(unm))
            report["actions"].append("夹注转真脚注 %d 条" % conv)
            if "word/footnotes.xml" not in names:
                names.append("word/footnotes.xml")
                ct = data["[Content_Types].xml"].decode("utf-8")
                if "footnotes+xml" not in ct:
                    ct = ct.replace("</Types>", '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/></Types>')
                    data["[Content_Types].xml"] = ct.encode("utf-8")
                rels = data["word/_rels/document.xml.rels"].decode("utf-8")
                if "footnotes" not in rels:
                    rels = rels.replace("</Relationships>", '<Relationship Id="rIdFn1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/></Relationships>')
                    data["word/_rels/document.xml.rels"] = rels.encode("utf-8")

    # ---------- 逐段重排 ----------
    counts = {"title": 0, "meta": 0, "h1": 0, "h2": 0, "h3": 0, "h4": 0, "body": 0, "skipped_img": 0}
    title_done = False
    out_parts, last = [], 0
    for m in re.finditer(r"<w:p\b[^>]*>.*?</w:p>|<w:p\b[^>]*/>", doc, re.S):
        p = m.group(0)
        if in_table(m.start()):
            continue
        if "<w:drawing>" in p:
            counts["skipped_img"] += 1
            continue
        text = para_text(p).strip()
        if not text:
            continue
        if not title_done and not RE_META.match(text) and len(text) <= 60:
            p2 = restyle_paragraph(p, "黑体", "黑体", SZ_TITLE, jc="center", indent_chars=0)
            counts["title"] += 1; title_done = True
        elif RE_META.match(text):
            p2 = restyle_paragraph(p, "楷体", "楷体", SZ_BODY, indent_chars=0)
            counts["meta"] += 1
        elif RE_H1.match(text):
            p2 = restyle_paragraph(p, "黑体", "黑体", SZ_H1, jc="left", indent_chars=2)
            counts["h1"] += 1
        elif RE_H2.match(text):
            p2 = restyle_paragraph(p, "黑体", "黑体", SZ_H2, jc="left", indent_chars=2)
            counts["h2"] += 1
        elif RE_H3.match(text):
            p2 = restyle_paragraph(p, "黑体", "黑体", SZ_H3, jc="left", indent_chars=2)
            counts["h3"] += 1
        elif RE_H4.match(text):
            p2 = restyle_paragraph(p, "宋体", FONT_BODY_ASCII, SZ_H4, jc="left", indent_chars=2, bold=True)
            counts["h4"] += 1
        else:
            p2 = restyle_paragraph(p, FONT_BODY_EA, FONT_BODY_ASCII, SZ_BODY, indent_chars=2)
            counts["body"] += 1
        out_parts.append(doc[last:m.start()]); out_parts.append(p2); last = m.end()
    out_parts.append(doc[last:])
    doc = "".join(out_parts)
    # 表格内字体统一（保留原字号与加粗斜体，不碰版式）
    doc = re.sub(r"<w:tbl>.*?</w:tbl>",
                 lambda mo: swap_fonts_in_table(mo.group(0), FONT_BODY_EA, FONT_BODY_ASCII),
                 doc, flags=re.S)
    report["restyled"] = counts
    report["actions"].append("重排段落 %d" % sum(counts[k] for k in ("title", "meta", "h1", "h2", "h3", "h4", "body")))

    # ---------- 脚注样式（保留原文，只改字体字号版式） ----------
    if "word/footnotes.xml" in data:
        fn = data["word/footnotes.xml"].decode("utf-8")
        def fix_fn_para(mo):
            p = mo.group(0)
            if "<w:footnoteRef" in p and "<w:t" not in p:
                return p
            ppr = ('<w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>'
                   '<w:ind w:firstLine="0" w:firstLineChars="0"/><w:jc w:val="both"/></w:pPr>')
            if "<w:pPr>" in p:
                p = re.sub(r"<w:pPr>.*?</w:pPr>", ppr, p, flags=re.S)
            else:
                p = re.sub(r"(<w:p\b[^>]*>)", r"\1" + ppr, p, count=1)
            def fix_fn_run(rmo):
                head, inner, tail = rmo.group(1), rmo.group(2), rmo.group(3)
                if "<w:footnoteRef" in inner or "<w:t" not in inner:
                    return rmo.group(0)
                rpr_m = re.search(r"<w:rPr>(.*?)</w:rPr>", inner, re.S)
                keep = run_keep_flags(rpr_m.group(1)) if rpr_m else {}
                new_inner = re.sub(r"<w:rPr>.*?</w:rPr>", "", inner, flags=re.S)
                return head + make_rpr(FONT_BODY_EA, FONT_BODY_ASCII, SZ_FOOTNOTE, keep=keep) + new_inner + tail
            return RUN_RE.sub(fix_fn_run, p)
        fn = re.sub(r"<w:footnote w:id=\"\d+\">.*?</w:footnote>",
                    lambda mo: mo.group(0).replace("<w:p>", "<w:p>").replace("</w:footnote>", "</w:footnote>"),
                    fn, flags=re.S)  # 占位（下方逐段处理）
        fn = re.sub(r"(<w:footnote w:id=\"\d+\">)(.*?)(</w:footnote>)",
                    lambda mo: mo.group(1) + re.sub(r"<w:p\b[^>]*>.*?</w:p>|<w:p\b[^>]*/>", fix_fn_para, mo.group(2), flags=re.S) + mo.group(3),
                    fn, flags=re.S)
        data["word/footnotes.xml"] = fn.encode("utf-8")

    # ---------- sectPr：页面 + 脚注编号 + 页脚页码 ----------
    def fix_sectpr(mo):
        s = mo.group(0)
        s = re.sub(r"<w:pgSz [^/]*/>", '<w:pgSz w:w="11906" w:h="16838"/>', s)
        s = re.sub(r"<w:pgMar [^/]*/>", '<w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800"/>', s)
        s = re.sub(r"<w:footerReference [^/]*/>", "", s)
        s = re.sub(r"<w:footnotePr>.*?</w:footnotePr>", "", s, flags=re.S)
        fnpr = ('<w:footnotePr><w:numFmt w:val="decimalEnclosedCircle"/>'
                '<w:numRestart w:val="eachPage"/></w:footnotePr>')
        fref = '<w:footerReference w:type="default" r:id="rIdFtrLsyj"/>'
        return s.replace("<w:sectPr>", "<w:sectPr>" + fnpr + fref, 1)
    doc = re.sub(r"<w:sectPr>.*?</w:sectPr>|<w:sectPr[^>]*/>", fix_sectpr, doc, flags=re.S)
    # 页脚部件 + 关系 + 内容类型
    data["word/footer_lsyj.xml"] = build_footer_part().encode("utf-8")
    names = names + ["word/footer_lsyj.xml"]
    rels = data["word/_rels/document.xml.rels"].decode("utf-8")
    if "footer_lsyj" not in rels:
        rels = rels.replace("</Relationships>",
                            '<Relationship Id="rIdFtrLsyj" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer_lsyj.xml"/></Relationships>')
        data["word/_rels/document.xml.rels"] = rels.encode("utf-8")
    ct = data["[Content_Types].xml"].decode("utf-8")
    if "footer_lsyj" not in ct:
        ct = ct.replace("</Types>", '<Override PartName="/word/footer_lsyj.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>')
        data["[Content_Types].xml"] = ct.encode("utf-8")
    report["actions"].append("页面 A4 + 页脚居中页码 + 脚注①编号每页重排")

    # ---------- styles.xml / docDefaults ----------
    st = data["word/styles.xml"].decode("utf-8")
    dd_new = ('<w:docDefaults><w:rPrDefault><w:rPr>'
              '<w:rFonts w:ascii="%s" w:hAnsi="%s" w:eastAsia="%s" w:cs="%s"/>'
              '<w:sz w:val="%d"/><w:szCs w:val="%d"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr>'
              '<w:spacing w:before="120" w:after="120" %s/><w:ind w:firstLine="480" w:firstLineChars="200"/>'
              '<w:jc w:val="both"/></w:pPr></w:pPrDefault></w:docDefaults>'
              % (FONT_BODY_ASCII, FONT_BODY_ASCII, FONT_BODY_EA, FONT_BODY_ASCII, SZ_BODY, SZ_BODY, LINE_150))
    if re.search(r"<w:docDefaults>.*?</w:docDefaults>", st, re.S):
        st = re.sub(r"<w:docDefaults>.*?</w:docDefaults>", lambda mo: dd_new, st, flags=re.S)
    else:
        st = st.replace("<w:styles ", "<w:styles ", 1)
        st = re.sub(r"(<w:styles[^>]*>)", r"\1" + dd_new, st, count=1)
    data["word/styles.xml"] = st.encode("utf-8")
    report["actions"].append("docDefaults 重置为宋体/Times New Roman 小四、1.5 倍行距、首行缩进 2 字符")

    data["word/document.xml"] = doc.encode("utf-8")
    zout = zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED)
    for n in names:
        if n in data:
            zout.writestr(n, data[n])
    zout.close()
    print(json.dumps(report, ensure_ascii=False, indent=1))


if __name__ == "__main__":
    main()
