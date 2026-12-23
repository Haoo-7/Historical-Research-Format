#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""format_docx.py — 把写好的 docx 原位排成史学论坛会议论文集格式（单篇原位版）

用法：
    python format_docx.py <源.docx> [输出.docx] [--header "页眉文字"]
        [--header-odd "奇数页页眉" --header-even "偶数页页眉"]
        [--h1-text "整段文字"]... [--h2-text "整段文字"]...

不修改源文件；输出默认写到源文件同目录（名后加 _论坛格式）。
纯标准库、纯 XML 手术：正文内容一字不改（图片/表格/公式/批注/修订保留），
只改版面：标题层级、署名、摘要关键词、正文字体行距缩进、脚注编号与样式、
页面设置、页眉页脚。脚注引证格式按体例归一（去标记前缀、页码记法统一），
但不增删引证内容、不补页码、不改作者题名。
"""
import argparse
import json
import os
import re
import shutil
import sys
import xml.etree.ElementTree as ET
import zipfile

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

NS_W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
NS_R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'

# ---------- 格式常量（《历史研究》体例，权威基准 historical-research-format skill） ----------
FONT_BODY_EA, FONT_BODY_ASCII = "宋体", "Times New Roman"
FONT_TITLE, FONT_H1, FONT_META = "黑体", "黑体", "楷体"
SZ_BODY = 24          # 小四 12pt
SZ_TITLE = 32         # 三号 16pt
SZ_H1 = 32            # 一级标题 黑体三号
SZ_H2 = 30            # 二级标题 黑体小三 15pt
SZ_H3 = 28            # 三级标题 黑体四号 14pt
SZ_H4 = 24            # 四级标题 宋体加粗小四
SZ_FOOTNOTE = 18      # 小五 9pt
LINE_120 = 'w:line="400" w:lineRule="exact"'   # 固定值20磅行距（消除段间空隙）
SP_BODY = '<w:spacing w:before="0" w:after="0" %s/>' % LINE_120
SP_H1 = SP_BODY

RE_H1 = re.compile(r"^[一二三四五六七八九十]+、")
RE_H1_WORD = re.compile(r"^(引\s*言|前\s*言|绪\s*论|余\s*论|馀\s*论|结\s*语|结\s*论|参考文献|附\s*录|致\s*谢)\s*[:：]?\s*$")
RE_H2 = re.compile(r"^（[一二三四五六七八九十]+）")
RE_H3 = re.compile(r"^\d+\s*[、.．]")
RE_H4 = re.compile(r"^[（(]\d+[）)]")
RE_META = re.compile(r"^[【\[]?\s*(摘\s*要|内容提要|提\s*要|关键词|关\s*键\s*词)\s*[】\]]?\s*[:：]?")
RE_INLINE = re.compile(r"\[(\d{1,2})\]|\[\^(\d{1,2})\]")
RE_SENT_END = re.compile(r"[。！？；]")
RE_UNIT = re.compile(r"大学|学院|学校|研究院|研究所|研究中心|学系|历史系|书院|博物馆|图书馆|拔尖计划")
RE_NAME = re.compile(r"^[\u4e00-\u9fff·]{2,5}$")
RE_CAPTION = re.compile(r"^(图|表|附图|附表|表格)\s*[0-9一二三四五六七八九十]+")
RE_SUBCONT = re.compile(r"^(——|—|的|与|和|及|[（(][^）)]*[—–-][^）)]*[）)])")
RE_FN_SEP_ATTR = re.compile(r'w:type="(?:separator|continuationSeparator|continuationNotice)"')

RUN_RE = re.compile(r"(<w:r\b[^>]*>)(.*?)(</w:r>)", re.S)
PARA_RE = re.compile(r"<w:p\b[^>]*>.*?</w:p>|<w:p\b[^>]*/>", re.S)
RE_KAITI = re.compile(r"(?:楷|kaiti|stkaiti|dfkai|biaokai)", re.I)
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def _wattr(el, name):
    return el.get(f"{{{W_NS}}}{name}", "") if el is not None else ""


def parse_styles_for_kaiti(styles_xml):
    """解析 styles.xml 中各样式的继承字体 (eastAsia, ascii, hAnsi) 与缩进。"""
    if not styles_xml:
        return {}, {}, ("", "", ""), {}
    root = ET.fromstring(styles_xml)
    raw_fonts, raw_inds, based_on = {}, {}, {}
    dd_fonts, dd_ind = ("", "", ""), {}
    dd = root.find(f"{{{W_NS}}}docDefaults")
    if dd is not None:
        rf = dd.find(f"{{{W_NS}}}rPrDefault/{{{W_NS}}}rPr/{{{W_NS}}}rFonts")
        if rf is not None:
            dd_fonts = tuple(_wattr(rf, k) for k in ("eastAsia", "ascii", "hAnsi"))
        ind_el = dd.find(f"{{{W_NS}}}pPrDefault/{{{W_NS}}}pPr/{{{W_NS}}}ind")
        if ind_el is not None:
            dd_ind = {k.split("}")[-1]: v for k, v in ind_el.attrib.items()}
    for st in root.findall(f"{{{W_NS}}}style"):
        sid = _wattr(st, "styleId")
        if not sid:
            continue
        bo = st.find(f"{{{W_NS}}}basedOn")
        based_on[sid] = _wattr(bo, "val") or None
        rf = st.find(f"{{{W_NS}}}rPr/{{{W_NS}}}rFonts")
        raw_fonts[sid] = tuple(_wattr(rf, k) for k in ("eastAsia", "ascii", "hAnsi")) if rf is not None else ("", "", "")
        ind_el = st.find(f"{{{W_NS}}}pPr/{{{W_NS}}}ind")
        raw_inds[sid] = {k.split("}")[-1]: v for k, v in ind_el.attrib.items()} if ind_el is not None else {}

    font_cache, ind_cache = {}, {}

    def resolve(sid, seen=None):
        if not sid or sid not in raw_fonts:
            return dd_fonts, dd_ind
        if sid in font_cache:
            return font_cache[sid], ind_cache[sid]
        seen = set() if seen is None else seen
        if sid in seen:
            return dd_fonts, dd_ind
        seen.add(sid)
        bf, bind = resolve(based_on.get(sid), seen)
        f = raw_fonts[sid]
        mf = tuple(f[i] or bf[i] for i in range(3))
        mi = dict(bind)
        mi.update(raw_inds[sid])
        font_cache[sid] = mf
        ind_cache[sid] = mi
        return mf, mi

    for sid in raw_fonts:
        resolve(sid)
    return font_cache, ind_cache, dd_fonts, dd_ind


def _extract_attr(tag_xml, attr_name):
    m = re.search(r'\bw:%s="([^"]*)"' % attr_name, tag_xml)
    return m.group(1) if m else ""


def _resolve_p_style_context(p_xml, style_maps):
    font_map, ind_map, dd_fonts, dd_ind = style_maps or ({}, {}, ("", "", ""), {})
    m = re.search(r"<w:pPr\b[^>]*>(.*?)</w:pPr>", p_xml, re.S)
    old_ppr = m.group(1) if m else ""
    ps_m = re.search(r'<w:pStyle\b[^>]*\bw:val="([^"]*)"', old_ppr)
    ps = ps_m.group(1) if ps_m else None
    ps_fonts = font_map.get(ps, dd_fonts)
    ind = dict(dd_ind)
    if ps in ind_map:
        ind.update(ind_map[ps])
    ind_m = re.search(r"<w:ind\b([^>]*)/>", old_ppr)
    if ind_m:
        for am in re.finditer(r'\bw:([A-Za-z]+)="([^"]*)"', ind_m.group(1)):
            ind[am.group(1)] = am.group(2)
    ppr_rpr_m = re.search(r"<w:rPr\b[^>]*>(.*?)</w:rPr>", old_ppr, re.S)
    ppr_fonts = ("", "", "")
    if ppr_rpr_m:
        rf_m = re.search(r"<w:rFonts\b([^>]*)/>", ppr_rpr_m.group(1))
        if rf_m:
            attrs = rf_m.group(1)
            ppr_fonts = tuple(_extract_attr(attrs, k) for k in ("eastAsia", "ascii", "hAnsi"))
    return font_map, ps_fonts, ppr_fonts, ind


def _run_is_kaiti(r_inner, font_map, ps_fonts, ppr_fonts):
    rpr_m = re.search(r"<w:rPr\b[^>]*>(.*?)</w:rPr>", r_inner, re.S)
    rpr_in = rpr_m.group(1) if rpr_m else ""
    rs_m = re.search(r'<w:rStyle\b[^>]*\bw:val="([^"]*)"', rpr_in)
    rs_fonts = font_map.get(rs_m.group(1), ("", "", "")) if rs_m else ("", "", "")
    rf_m = re.search(r"<w:rFonts\b([^>]*)/>", rpr_in)
    rrf = tuple(_extract_attr(rf_m.group(1), k) for k in ("eastAsia", "ascii", "hAnsi")) if rf_m else ("", "", "")
    eff_ea = rrf[0] or rs_fonts[0] or ppr_fonts[0] or ps_fonts[0]
    eff_a = rrf[1] or rs_fonts[1] or ppr_fonts[1] or ps_fonts[1]
    eff_h = rrf[2] or rs_fonts[2] or ppr_fonts[2] or ps_fonts[2]
    if eff_ea:
        return bool(RE_KAITI.search(eff_ea))
    return any(RE_KAITI.search(x) for x in (eff_a, eff_h) if x)


def _ind_twips(ind_dict, tw_key, ch_key, char_twips=240):
    if tw_key in ind_dict:
        return int(float(ind_dict[tw_key]))
    if ch_key in ind_dict:
        return round(int(float(ind_dict[ch_key])) * char_twips / 100)
    return 0


def is_author_line(t):
    if len(t) > 45 or RE_SENT_END.search(t):
        return False
    if RE_META.match(t) or RE_H1.match(t) or RE_H1_WORD.match(t) or RE_H2.match(t):
        return False
    compact = re.sub(r"\s+", "", t)
    return bool(RE_UNIT.search(t) or RE_NAME.match(compact))


# 脚注引证格式归一（只改记法，不增删引证内容、不补页码）
RE_FN_LEAD = re.compile(r"^(\s*)(?:\[\s*\d*\s*\]|\[\^\d+\]|【\s*\d*\s*】)\s*")
RE_FN_PAGE = re.compile(r"(?<![第\d])页\s*(\d+(?:\s*[-–—~至]\s*\d+)?)")


def normalize_fn_text(t):
    t = RE_FN_LEAD.sub("", t)                 # 去 [] / [n] / [^n] / 【n】 标记前缀及前导空格
    t = RE_FN_PAGE.sub(r"第\1页", t)          # 页79-82 → 第79-82页（藏经「347页中栏」等不动）
    return t


def strip_bracket_around_ref(p):
    """作者把脚注号包成 [①]：去掉紧贴 footnoteRef 前后的纯括号 run（不动正文里的[日]等）"""
    runs = list(RUN_RE.finditer(p))
    ref_idx = next((i for i, r in enumerate(runs) if "<w:footnoteRef" in r.group(0)), None)
    if ref_idx is None:
        return p

    def is_bracket(r):
        txt = "".join(re.findall(r"<w:t[^>]*>([^<]*)</w:t>", r.group(0)))
        return bool(re.fullmatch(r"[\[\]【】\s]+", txt)) and bool(re.search(r"[\[\]【】]", txt))

    drop = set()
    if ref_idx > 0 and is_bracket(runs[ref_idx - 1]):
        drop.add(ref_idx - 1)
    if ref_idx + 1 < len(runs) and is_bracket(runs[ref_idx + 1]):
        drop.add(ref_idx + 1)
    if not drop:
        return p
    out, last = [], 0
    for i, r in enumerate(runs):
        if i in drop:
            out.append(p[last:r.start()])
            last = r.end()
    out.append(p[last:])
    return "".join(out)


def fix_image_spacing(doc):
    """含图片或公式的段落改单倍行距——固定值行距会把高于行高的内联图/公式裁剪成一条线"""
    sp = '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>'

    def fix_para(mo):
        p = mo.group(0)
        if "<w:drawing" not in p and "<w:pict" not in p and "<m:oMath" not in p:
            return p
        if "<w:pPr>" in p:
            if re.search(r"<w:spacing[^/]*/>", p):
                p = re.sub(r"<w:spacing[^/]*/>", sp, p, count=1)
            else:
                p = p.replace("<w:pPr>", "<w:pPr>" + sp, 1)
        else:
            p = re.sub(r"(<w:p\b[^>]*>)", r"\1<w:pPr>" + sp + "</w:pPr>", p, count=1)
        return p

    return PARA_RE.sub(fix_para, doc)


def esc(s):
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def para_text(p):
    return "".join(re.findall(r"<w:t[^>]*>([^<]*)</w:t>", p))


def make_rpr(font_ea, font_ascii, sz, keep=None, bold=None, italic=None, keep_color=False):
    """按 CT_RPr 正确顺序重建 rPr；默认清除红/蓝颜色泄漏，保留源 run 的 b/i/u/vertAlign"""
    keep = keep or {}
    parts = [
        '<w:rFonts w:hint="eastAsia" w:ascii="%s" w:hAnsi="%s" w:eastAsia="%s" w:cs="%s"/>'
        % (font_ascii, font_ascii, font_ea, font_ascii)
    ]
    b = bold if bold is not None else keep.get("b")
    i = italic if italic is not None else keep.get("i")
    if b:
        parts.append("<w:b/>")
    if i:
        parts.append("<w:i/>")
    if keep_color and keep.get("color"):
        parts.append('<w:color w:val="%s"/>' % keep["color"])
    if sz is not None:
        parts.append('<w:sz w:val="%d"/><w:szCs w:val="%d"/>' % (sz, sz))
    if keep.get("u"):
        parts.append('<w:u w:val="%s"/>' % keep["u"])
    if keep.get("vertAlign"):
        parts.append('<w:vertAlign w:val="%s"/>' % keep["vertAlign"])
    return "<w:rPr>%s</w:rPr>" % "".join(parts)


def run_keep_flags(rpr_inner):
    keep = {}
    for key, pat in [
        ("b", r"<w:b\s*/>"),
        ("i", r"<w:i\s*/>"),
        ("color", r'<w:color w:val="([0-9A-Fa-f]{6})"\s*/>'),
        ("u", r'<w:u w:val="(\w+)"\s*/>'),
        ("vertAlign", r'<w:vertAlign w:val="(\w+)"\s*/>'),
    ]:
        m = re.search(pat, rpr_inner)
        if m:
            keep[key] = m.group(1) if m.groups() else True
    return keep


def restyle_paragraph(p, font_ea, font_ascii, sz, jc=None, indent_chars=None,
                      bold=None, italic=None, spacing_xml=SP_BODY, keep_next=False,
                      preserve_kaiti=False, style_maps=None):
    """重排一个段落的 pPr 与全部文本 run（图片锚 run 不动；脚注引用 run 只换字体保留上标；可选保留原楷体引文）"""
    runs = list(RUN_RE.finditer(p))
    kaiti_flags = []
    is_whole_kaiti = False
    orig_ind = {}
    if preserve_kaiti:
        font_map, ps_fonts, ppr_fonts, orig_ind = _resolve_p_style_context(p, style_maps)
        k_txt, nk_txt = 0, 0
        for rmo in runs:
            r_in = rmo.group(2)
            is_fn = "<w:footnoteReference" in r_in or "<w:footnoteRef" in r_in
            is_k = (not is_fn) and _run_is_kaiti(r_in, font_map, ps_fonts, ppr_fonts)
            kaiti_flags.append(is_k)
            txt = "".join(re.findall(r"<w:t[^>]*>([^<]*)</w:t>", r_in))
            if txt.strip() and not is_fn:
                if is_k:
                    k_txt += 1
                else:
                    nk_txt += 1
        is_whole_kaiti = k_txt > 0 and nk_txt == 0

    m = re.search(r"<w:pPr>(.*?)</w:pPr>", p, re.S)
    old_ppr = m.group(1) if m else ""
    new_ppr = re.sub(r"<w:jc [^/]*/>", "", old_ppr)
    new_ppr = re.sub(r"<w:ind [^/]*/>", "", new_ppr)
    new_ppr = re.sub(r"<w:spacing [^/]*/>", "", new_ppr)
    new_ppr = re.sub(r"<w:keepNext\s*/>", "", new_ppr)
    new_ppr = re.sub(r"<w:outlineLvl [^/]*/>", "", new_ppr)
    new_ppr = re.sub(r"<w:rPr>.*?</w:rPr>", "", new_ppr, flags=re.S)
    new_ppr = re.sub(r'<w:pStyle w:val="[^"]*"/>', "", new_ppr)  # 剥 heading/List 样式，防颜色/缩进/大纲级别泄漏

    char_tw = 240 if (sz or 24) >= 24 else 210
    if preserve_kaiti and is_whole_kaiti and _ind_twips(orig_ind, "left", "leftChars", char_tw) >= 300:
        bq = 2 * char_tw
        right_attr = (' w:rightChars="200" w:right="%d"' % bq) if _ind_twips(orig_ind, "right", "rightChars", char_tw) >= 300 else ' w:right="0"'
        orig_first = _ind_twips(orig_ind, "firstLine", "firstLineChars", char_tw)
        orig_hang = _ind_twips(orig_ind, "hanging", "hangingChars", char_tw)
        if orig_first == 0 and orig_hang == 0:
            first_attr = ' w:firstLineChars="0" w:firstLine="0"'
        else:
            first_attr = ' w:firstLineChars="200" w:firstLine="%d"' % bq
        ind = '<w:ind w:leftChars="200" w:left="%d"%s%s/>' % (bq, right_attr, first_attr)
    elif indent_chars is not None:
        ind = (
            '<w:ind w:firstLineChars="%d" w:firstLine="%d"/>' % (indent_chars * 100, indent_chars * char_tw)
            if indent_chars
            else '<w:ind w:firstLine="0" w:firstLineChars="0"/>'
        )
    else:
        ind = ""
    jc_x = '<w:jc w:val="%s"/>' % jc if jc else ""
    kn_x = "<w:keepNext/>" if keep_next else ""
    # Extract sectPr (must be last in CT_PPr) and numPr/tabs (must precede spacing/ind/jc)
    sect_m = re.search(r"<w:sectPr\b.*?</w:sectPr>", new_ppr, flags=re.S)
    sect_x = sect_m.group(0) if sect_m else ""
    if sect_m:
        new_ppr = new_ppr[:sect_m.start()] + new_ppr[sect_m.end():]
    pre_parts = []
    for tag_pat in (r"<w:numPr\b.*?</w:numPr>", r"<w:pBdr\b.*?</w:pBdr>", r"<w:shd\b[^/]*/>", r"<w:tabs\b.*?</w:tabs>"):
        for tm in re.finditer(tag_pat, new_ppr, flags=re.S):
            pre_parts.append(tm.group(0))
        new_ppr = re.sub(tag_pat, "", new_ppr, flags=re.S)
    # CT_PPr schema order: keepNext → numPr/pBdr/shd/tabs → spacing → ind → jc → (other) → sectPr
    built = kn_x + "".join(pre_parts) + spacing_xml + ind + jc_x + new_ppr + sect_x
    if m:
        p = p[:m.start()] + "<w:pPr>" + built + "</w:pPr>" + p[m.end():]
    else:
        p = re.sub(r"(<w:p\b[^>]*>)", r"\1<w:pPr>" + built + "</w:pPr>", p, count=1)

    idx_box = [0]

    def fix_run(mo):
        ri = idx_box[0]
        idx_box[0] += 1
        head, inner, tail = mo.group(1), mo.group(2), mo.group(3)
        if "<w:drawing" in inner:
            return mo.group(0)
        rpr_m = re.search(r"<w:rPr>(.*?)</w:rPr>", inner, re.S)
        keep = run_keep_flags(rpr_m.group(1)) if rpr_m else {}
        if "<w:footnoteReference" in inner:
            keep["vertAlign"] = "superscript"   # 脚注引用强制上标
            r_ea = FONT_BODY_EA
        else:
            r_ea = FONT_META if (preserve_kaiti and ri < len(kaiti_flags) and kaiti_flags[ri]) else font_ea
        new_inner = re.sub(r"<w:rPr>.*?</w:rPr>", "", inner, flags=re.S)
        new_rpr = make_rpr(r_ea, font_ascii, sz, keep=keep, bold=bold, italic=italic)
        return head + new_rpr + new_inner + tail

    return RUN_RE.sub(fix_run, p)


def restyle_meta(p, sz=SZ_BODY):
    """摘要/关键词：整段楷体（与正文字号一致），统一不加粗、无首行缩进（《历史研究》体例）。"""
    return restyle_paragraph(p, FONT_META, FONT_META, sz, indent_chars=0, bold=False), True


def swap_fonts_in_table(tbl, font_ea, font_ascii):
    """表格内统一字体（保留原字号与加粗斜体），并强制表格内脚注引用保持上标"""
    def fix_para(mo):
        p = mo.group(0)

        def fix_run(rmo):
            head, inner, tail = rmo.group(1), rmo.group(2), rmo.group(3)
            if "<w:drawing" in inner:
                return rmo.group(0)
            if "<w:t" not in inner and "<w:footnoteReference" not in inner:
                return rmo.group(0)
            rpr_m = re.search(r"<w:rPr>(.*?)</w:rPr>", inner, re.S)
            keep = run_keep_flags(rpr_m.group(1)) if rpr_m else {}
            if "<w:footnoteReference" in inner:
                keep["vertAlign"] = "superscript"
            sz = None
            if rpr_m:
                szm = re.search(r'<w:sz w:val="(\d+)"/>', rpr_m.group(1))
                if szm:
                    sz = int(szm.group(1))
            new_inner = re.sub(r"<w:rPr>.*?</w:rPr>", "", inner, flags=re.S)
            return head + make_rpr(font_ea, font_ascii, sz, keep=keep) + new_inner + tail

        return RUN_RE.sub(fix_run, p)

    return PARA_RE.sub(fix_para, tbl)


def build_footer_part():
    rpr = make_rpr(FONT_BODY_EA, FONT_BODY_ASCII, SZ_FOOTNOTE)
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<w:ftr %s><w:p><w:pPr><w:jc w:val="center"/><w:rPr>%s</w:rPr></w:pPr>'
        '<w:r>%s<w:fldChar w:fldCharType="begin"/></w:r>'
        '<w:r>%s<w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
        '<w:r>%s<w:fldChar w:fldCharType="separate"/></w:r>'
        '<w:r>%s<w:t>1</w:t></w:r>'
        '<w:r>%s<w:fldChar w:fldCharType="end"/></w:r>'
        '</w:p></w:ftr>'
    ) % (NS_W, rpr, rpr, rpr, rpr, rpr, rpr)


def build_header_part(text):
    rpr = make_rpr(FONT_BODY_EA, FONT_BODY_ASCII, SZ_FOOTNOTE)
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<w:hdr %s><w:p><w:pPr><w:jc w:val="center"/><w:rPr>%s</w:rPr></w:pPr>'
        '<w:r>%s<w:t xml:space="preserve">%s</w:t></w:r>'
        '</w:p></w:hdr>'
    ) % (NS_W, rpr, rpr, esc(text))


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


def convert_inline_citations(doc, footnotes_xml, next_id, sz_body=SZ_BODY, style_maps=None):
    """模式 B：正文 [n]/[^n] + 文末注释节 → 真脚注。保留各片段原本的楷体/宋体属性。返回 (doc, footnotes_xml, 转换数, 未匹配编号)"""
    paras = list(PARA_RE.finditer(doc))
    notes, notes_para_idx = {}, set()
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
        return doc, footnotes_xml, 0, []
    for i in sorted(notes_para_idx, reverse=True):
        doc = doc[:paras[i].start()] + doc[paras[i].end():]
    new_entries, converted, unmatched = [], 0, []

    def fix_para(mo):
        nonlocal converted
        p = mo.group(0)
        if "<w:footnoteReference" in p or "<w:drawing" in p:
            return p
        font_map, ps_fonts, ppr_fonts, _ = _resolve_p_style_context(p, style_maps)
        char_kaiti = []
        char_texts = []
        for rmo in RUN_RE.finditer(p):
            rt = "".join(re.findall(r"<w:t[^>]*>([^<]*)</w:t>", rmo.group(2)))
            if not rt:
                continue
            rk = _run_is_kaiti(rmo.group(2), font_map, ps_fonts, ppr_fonts)
            char_texts.append(rt)
            char_kaiti.extend([rk] * len(rt))
        text = "".join(char_texts)
        if not RE_INLINE.search(text):
            return p
        segs, last, ok = [], 0, True
        for mm in RE_INLINE.finditer(text):
            n = int(mm.group(1) or mm.group(2))
            if n not in notes:
                unmatched.append(n)
                ok = False
                continue
            segs.append((last, mm.start(), None))
            segs.append((mm.start(), mm.end(), n))
            last = mm.end()
        segs.append((last, len(text), None))
        if not ok:
            return p
        first_rpr = re.search(r"<w:rPr>(.*?)</w:rPr>", p, re.S)
        keep = run_keep_flags(first_rpr.group(1)) if first_rpr else {}
        runs = []
        for a, b, fn_n in segs:
            if fn_n is not None:
                runs.append(
                    '<w:r><w:rPr><w:rFonts w:hint="eastAsia" w:ascii="%s" w:hAnsi="%s" w:eastAsia="%s"/>'
                    '<w:sz w:val="%d"/><w:szCs w:val="%d"/><w:vertAlign w:val="superscript"/></w:rPr>'
                    '<w:footnoteReference w:id="%d"/></w:r>'
                    % (FONT_BODY_ASCII, FONT_BODY_ASCII, FONT_BODY_EA, sz_body, sz_body, next_id + converted)
                )
                new_entries.append((next_id + converted, notes[fn_n]))
                converted += 1
            elif b > a:
                cur_k = char_kaiti[a]
                seg_start = a
                for pos in range(a + 1, b + 1):
                    if pos == b or char_kaiti[pos] != cur_k:
                        ea_f = FONT_META if cur_k else FONT_BODY_EA
                        runs.append(
                            '<w:r>%s<w:t xml:space="preserve">%s</w:t></w:r>'
                            % (make_rpr(ea_f, FONT_BODY_ASCII, sz_body, keep=keep), esc(text[seg_start:pos]))
                        )
                        if pos < b:
                            cur_k = char_kaiti[pos]
                            seg_start = pos
        m = re.search(r"<w:pPr>.*?</w:pPr>", p, re.S)
        ppr = m.group(0) if m else ""
        return p.split(">", 1)[0] + ">" + ppr + "".join(runs) + "</w:p>"

    doc = PARA_RE.sub(fix_para, doc)
    entries = "".join(
        '<w:footnote w:id="%d"><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>'
        '<w:ind w:firstLine="0" w:firstLineChars="0"/><w:jc w:val="both"/></w:pPr>'
        '<w:r><w:rPr><w:rFonts w:hint="eastAsia" w:ascii="%s" w:hAnsi="%s" w:eastAsia="%s"/>'
        '<w:sz w:val="%d"/><w:szCs w:val="%d"/><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r>'
        '<w:r><w:rPr><w:rFonts w:hint="eastAsia" w:ascii="%s" w:hAnsi="%s" w:eastAsia="%s"/>'
        '<w:sz w:val="%d"/><w:szCs w:val="%d"/></w:rPr><w:t xml:space="preserve">%s</w:t></w:r>'
        '</w:p></w:footnote>'
        % (
            fid,
            FONT_BODY_ASCII, FONT_BODY_ASCII, FONT_BODY_EA, SZ_FOOTNOTE, SZ_FOOTNOTE,
            FONT_BODY_ASCII, FONT_BODY_ASCII, FONT_BODY_EA, SZ_FOOTNOTE, SZ_FOOTNOTE,
            esc(text),
        )
        for fid, text in new_entries
    )
    if entries:
        footnotes_xml = footnotes_xml.replace("</w:footnotes>", entries + "</w:footnotes>")
    return doc, footnotes_xml, converted, unmatched


def add_part(data, names, part_name, content, rel_type, rel_id):
    """页眉/页脚部件三件套：部件 + rels + Content_Types"""
    data[part_name] = content.encode("utf-8")
    if part_name not in names:
        names.append(part_name)
    rels = data["word/_rels/document.xml.rels"].decode("utf-8")
    if os.path.basename(part_name) not in rels:
        rels = rels.replace(
            "</Relationships>",
            '<Relationship Id="%s" Type="%s" Target="%s"/></Relationships>'
            % (rel_id, rel_type, os.path.basename(part_name)),
        )
        data["word/_rels/document.xml.rels"] = rels.encode("utf-8")
    ct = data["[Content_Types].xml"].decode("utf-8")
    if part_name not in ct:
        kind = "header" if "header" in part_name else ("footer" if "footer" in part_name else "footnotes")
        ct = ct.replace(
            "</Types>",
            '<Override PartName="/%s" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.%s+xml"/></Types>'
            % (part_name, kind),
        )
        data["[Content_Types].xml"] = ct.encode("utf-8")


def enable_even_odd_headers(settings_xml):
    if "<w:evenAndOddHeaders" in settings_xml:
        return settings_xml
    if "</w:settings>" in settings_xml:
        return settings_xml.replace("</w:settings>", "<w:evenAndOddHeaders/></w:settings>", 1)
    return re.sub(r"(<w:settings\b[^>]*?)\s*/>", r"\1><w:evenAndOddHeaders/></w:settings>", settings_xml, count=1)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("src")
    ap.add_argument("out", nargs="?", default=None)
    ap.add_argument("--header", default=None, help="单一页眉文字（如论坛名）；不给则不加页眉")
    ap.add_argument("--header-odd", default=None, help="奇数页页眉文字（如文集名称，配合 --header-even）")
    ap.add_argument("--header-even", default=None, help="偶数页页眉文字（如暨南大学第三届本科生史学论坛）")
    ap.add_argument("--body-sz", type=int, default=SZ_BODY, help="正文字号半磅值，默认 24（小四 12pt）")
    ap.add_argument("--line-twips", type=int, default=400, help="固定行距 twips，默认 400（20磅）")
    ap.add_argument("--h1-text", action="append", default=[], help="指定整段文字按一级标题排（可重复）")
    ap.add_argument("--h2-text", action="append", default=[], help="指定整段文字按二级标题排（可重复）")
    ap.add_argument("--h3-text", action="append", default=[], help="指定整段文字按三级标题排（可重复）")
    args = ap.parse_args()

    sz_body = args.body_sz
    sp_body = '<w:spacing w:before="0" w:after="0" w:line="%d" w:lineRule="exact"/>' % args.line_twips

    h1_set = {t.strip() for t in args.h1_text}
    h2_set = {t.strip() for t in args.h2_text}
    h3_set = {t.strip() for t in args.h3_text}
    src = args.src
    out = args.out or os.path.splitext(src)[0] + "_论坛格式.docx"
    if os.path.abspath(src) == os.path.abspath(out):
        sys.exit("输出路径不能与源文件相同（本 skill 不改源文件）")
    shutil.copyfile(src, out)
    zin = zipfile.ZipFile(src, "r")
    names = zin.namelist()
    data = {n: zin.read(n) for n in names}
    zin.close()
    doc = data["word/document.xml"].decode("utf-8")
    style_maps = parse_styles_for_kaiti(data["word/styles.xml"].decode("utf-8") if "word/styles.xml" in data else "")
    report = {
        "source": src,
        "output": out,
        "images": len(re.findall(r"<w:drawing\b", doc)),
        "tables": len(re.findall(r"<w:tbl\b", doc)),
        "actions": [],
    }

    tbl_spans = [(m.start(), m.end()) for m in re.finditer(r"<w:tbl\b.*?</w:tbl>", doc, re.S)]

    def in_table(pos):
        return any(a <= pos < b for a, b in tbl_spans)

    # ---------- 盘点 ----------
    fn_xml = data["word/footnotes.xml"].decode("utf-8") if "word/footnotes.xml" in data else ""
    n_real_fn = count_real_footnotes(fn_xml)
    n_inline = len(RE_INLINE.findall(para_text(doc)))
    report["real_footnotes"] = n_real_fn
    report["inline_marks"] = n_inline

    # ---------- 模式 B：夹注转脚注 ----------
    if n_real_fn == 0 and n_inline:
        if not fn_xml:
            fn_xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:footnotes %s></w:footnotes>' % NS_W
        if 'w:type="separator"' not in fn_xml:
            fn_xml = fn_xml.replace(
                ">",
                '><w:footnote w:type="separator" w:id="-1"><w:p><w:pPr>'
                '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
                '<w:r><w:separator/></w:r></w:p></w:footnote>'
                '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:pPr>'
                '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
                '<w:r><w:continuationSeparator/></w:r></w:p></w:footnote>',
                1,
            )
        doc, fn_xml, conv, unm = convert_inline_citations(doc, fn_xml, 1, sz_body=sz_body, style_maps=style_maps)
        data["word/footnotes.xml"] = fn_xml.encode("utf-8")
        report["converted_inline"] = conv
        report["unmatched_marks"] = sorted(set(unm))
        report["actions"].append("夹注转真脚注 %d 条" % conv)
        add_part(
            data,
            names,
            "word/footnotes.xml",
            data["word/footnotes.xml"].decode("utf-8"),
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes",
            "rIdFnForum",
        )

    # ---------- 逐段重排 ----------
    counts = {
        "title": 0, "subtitle": 0, "author": 0, "meta": 0, "meta_nosplit": 0,
        "meta_content": 0, "h1": 0, "h2": 0, "h3": 0, "h4": 0, "caption": 0,
        "body": 0, "skipped_img": 0,
    }
    title_done = False
    front_done = False
    author_count = 0
    pending_meta = 0
    report["author_texts"] = []
    out_parts, last = [], 0
    for m in PARA_RE.finditer(doc):
        p = m.group(0)
        if in_table(m.start()):
            continue
        if "<w:drawing" in p or "<m:oMath" in p:
            counts["skipped_img"] += 1
            continue
        text = para_text(p).strip()
        if not text:
            continue
        if not title_done and not RE_META.match(text) and len(text) <= 70:
            p2 = restyle_paragraph(p, FONT_TITLE, FONT_TITLE, SZ_TITLE, jc="center", indent_chars=0, bold=False, spacing_xml=sp_body, keep_next=True)
            counts["title"] += 1
            title_done = True
            report["title_text"] = text
        elif text in h1_set:
            p2 = restyle_paragraph(p, FONT_H1, FONT_H1, SZ_H1, jc="left", indent_chars=2, bold=False, spacing_xml=sp_body, keep_next=True)
            counts["h1"] += 1
            pending_meta = 0
            front_done = True
        elif text in h2_set:
            p2 = restyle_paragraph(p, FONT_H1, FONT_H1, SZ_H2, jc="left", indent_chars=2, bold=False, spacing_xml=sp_body, keep_next=True)
            counts["h2"] += 1
            pending_meta = 0
            front_done = True
        elif text in h3_set:
            p2 = restyle_paragraph(p, FONT_H1, FONT_H1, SZ_H3, jc="left", indent_chars=2, bold=False, spacing_xml=sp_body, keep_next=True)
            counts["h3"] += 1
            pending_meta = 0
            front_done = True
        elif (
            title_done
            and not front_done
            and author_count == 0
            and len(text) <= 70
            and not RE_SENT_END.search(text)
            and (RE_SUBCONT.match(text) or report.get("title_text", "").endswith(("：", ":", "的")))
        ):
            p2 = restyle_paragraph(p, FONT_TITLE, FONT_TITLE, SZ_TITLE, jc="center", indent_chars=0, bold=False, spacing_xml=sp_body, keep_next=True)
            counts["subtitle"] += 1
        elif title_done and not front_done and author_count < 3 and is_author_line(text):
            p2 = restyle_paragraph(p, FONT_BODY_EA, FONT_BODY_ASCII, sz_body, jc="center", indent_chars=0, spacing_xml=sp_body)
            counts["author"] += 1
            author_count += 1
            report["author_texts"].append(text)
        elif RE_META.match(text):
            front_done = True
            p2, split = restyle_meta(p, sz=sz_body)
            counts["meta"] += 1
            if not split:
                counts["meta_nosplit"] += 1
            pending_meta = 3 if not text[RE_META.match(text).end():].strip() else 0
        elif pending_meta and not RE_H1.match(text) and not RE_H1_WORD.match(text) and not RE_H2.match(text) and not RE_CAPTION.match(text):
            p2 = restyle_paragraph(p, FONT_META, FONT_META, sz_body, indent_chars=0, spacing_xml=sp_body)
            counts["meta_content"] += 1
            pending_meta -= 1
            front_done = True
        elif RE_H1.match(text) or RE_H1_WORD.match(text):
            p2 = restyle_paragraph(p, FONT_H1, FONT_H1, SZ_H1, jc="left", indent_chars=2, bold=False, spacing_xml=sp_body, keep_next=True)
            counts["h1"] += 1
            pending_meta = 0
            front_done = True
        elif RE_H2.match(text):
            p2 = restyle_paragraph(p, FONT_H1, FONT_H1, SZ_H2, jc="left", indent_chars=2, bold=False, spacing_xml=sp_body, keep_next=True)
            counts["h2"] += 1
            pending_meta = 0
            front_done = True
        elif RE_H3.match(text) and len(text) <= 40 and not RE_SENT_END.search(text[-1:]):
            p2 = restyle_paragraph(p, FONT_H1, FONT_H1, SZ_H3, jc="left", indent_chars=2, bold=False, spacing_xml=sp_body, keep_next=True)
            counts["h3"] += 1
            pending_meta = 0
            front_done = True
        elif RE_H4.match(text) and len(text) <= 40:
            p2 = restyle_paragraph(p, FONT_BODY_EA, FONT_BODY_ASCII, SZ_H4, jc="left", indent_chars=2, bold=True, spacing_xml=sp_body, keep_next=True)
            counts["h4"] += 1
            pending_meta = 0
            front_done = True
        elif RE_CAPTION.match(text) and len(text) <= 55:
            p2 = restyle_paragraph(p, FONT_BODY_EA, FONT_BODY_ASCII, sz_body, jc="center", indent_chars=0, spacing_xml=sp_body, keep_next=True)
            counts["caption"] += 1
            pending_meta = 0
            front_done = True
        else:
            p2 = restyle_paragraph(p, FONT_BODY_EA, FONT_BODY_ASCII, sz_body, indent_chars=2, spacing_xml=sp_body,
                                   preserve_kaiti=True, style_maps=style_maps)
            counts["body"] += 1
            pending_meta = 0
            front_done = True
        out_parts.append(doc[last:m.start()])
        out_parts.append(p2)
        last = m.end()
    out_parts.append(doc[last:])
    doc = "".join(out_parts)
    doc = re.sub(
        r"<w:tbl\b.*?</w:tbl>",
        lambda mo: swap_fonts_in_table(mo.group(0), FONT_BODY_EA, FONT_BODY_ASCII),
        doc,
        flags=re.S,
    )
    report["restyled"] = counts
    report["actions"].append(
        "重排段落 %d"
        % sum(
            counts[k]
            for k in ("title", "subtitle", "author", "meta", "meta_content", "h1", "h2", "h3", "h4", "caption", "body")
        )
    )

    # ---------- 脚注样式（兼容 WPS id=0 脚注；保留原文，只改字体字号版式与记法） ----------
    if "word/footnotes.xml" in data:
        fn = data["word/footnotes.xml"].decode("utf-8")

        def fix_fn_para(mo):
            p = mo.group(0)
            if "<w:footnoteRef" in p and "<w:t" not in p:
                return p
            ppr = (
                '<w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>'
                '<w:ind w:firstLine="0" w:firstLineChars="0"/><w:jc w:val="both"/></w:pPr>'
            )
            if "<w:pPr>" in p:
                p = re.sub(r"<w:pPr>.*?</w:pPr>", ppr, p, flags=re.S)
            else:
                p = re.sub(r"(<w:p\b[^>]*>)", r"\1" + ppr, p, count=1)

            state = {"ref": False, "first_text": False}

            def fix_fn_run(rmo):
                head, inner, tail = rmo.group(1), rmo.group(2), rmo.group(3)
                if "<w:footnoteRef" in inner:
                    state["ref"] = True
                    rpr_fn = make_rpr(FONT_BODY_EA, FONT_BODY_ASCII, SZ_FOOTNOTE, keep={"vertAlign": "superscript"})
                    new_inner = re.sub(r"<w:rPr>.*?</w:rPr>", "", inner, flags=re.S)
                    return head + rpr_fn + new_inner + tail
                if "<w:t" not in inner:
                    return rmo.group(0)
                rpr_m = re.search(r"<w:rPr>(.*?)</w:rPr>", inner, re.S)
                keep = run_keep_flags(rpr_m.group(1)) if rpr_m else {}
                new_inner = re.sub(r"<w:rPr>.*?</w:rPr>", "", inner, flags=re.S)

                def norm_t(tm):
                    txt = normalize_fn_text(tm.group(2))
                    if state["ref"] and not state["first_text"]:
                        txt = txt.lstrip(" \t\u3000\xa0")
                        if txt:
                            state["first_text"] = True
                    return tm.group(1) + txt + tm.group(3)

                new_inner = re.sub(r"(<w:t[^>]*>)([^<]*)(</w:t>)", norm_t, new_inner)
                return head + make_rpr(FONT_BODY_EA, FONT_BODY_ASCII, SZ_FOOTNOTE, keep=keep) + new_inner + tail

            return strip_bracket_around_ref(RUN_RE.sub(fix_fn_run, p))

        fn_norm = [0]

        def proc_fn(mo):
            attrs, inner_xml = mo.group(1), mo.group(2)
            if RE_FN_SEP_ATTR.search(attrs):
                return mo.group(0)
            id_m = re.search(r'w:id="(-?\d+)"', attrs)
            if id_m and int(id_m.group(1)) < 0:
                return mo.group(0)
            new_inner = PARA_RE.sub(fix_fn_para, inner_xml)
            if para_text(new_inner) != para_text(inner_xml):
                fn_norm[0] += 1
            return "<w:footnote" + attrs + ">" + new_inner + "</w:footnote>"

        fn = re.sub(r'<w:footnote\b([^>]*)>(.*?)</w:footnote>', proc_fn, fn, flags=re.S)
        data["word/footnotes.xml"] = fn.encode("utf-8")
        report["fn_format_normalized"] = fn_norm[0]

    # ---------- sectPr：页面 + 网格 + 脚注编号 + 页眉页脚 ----------
    use_even_odd = bool(args.header_odd and args.header_even)

    def fix_sectpr(mo):
        s = mo.group(0)
        if s.endswith("/>"):
            s = s[:-2] + "></w:sectPr>"
        s = re.sub(r"<w:pgSz [^/]*/>", '<w:pgSz w:w="11906" w:h="16838"/>', s)
        s = re.sub(
            r"<w:pgMar [^/]*/>",
            '<w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800" w:header="851" w:footer="992" w:gutter="0"/>',
            s,
        )
        s = re.sub(r"<w:headerReference [^/]*/>", "", s)
        s = re.sub(r"<w:footerReference [^/]*/>", "", s)
        s = re.sub(r"<w:footnotePr>.*?</w:footnotePr>", "", s, flags=re.S)
        s = re.sub(r"<w:titlePg\s*/>", "", s)
        s = re.sub(r"<w:docGrid [^/]*/>", "", s)
        refs = '<w:footerReference w:type="default" r:id="rIdFtrForum"/>'
        if use_even_odd:
            refs = (
                '<w:headerReference w:type="even" r:id="rIdHdrForumEven"/>'
                '<w:headerReference w:type="default" r:id="rIdHdrForumOdd"/>'
                '<w:footerReference w:type="even" r:id="rIdFtrForum"/>'
                + refs
            )
        elif args.header:
            refs = '<w:headerReference w:type="default" r:id="rIdHdrForum"/>' + refs
        fnpr = (
            '<w:footnotePr><w:numFmt w:val="decimalEnclosedCircleChinese"/>'
            '<w:numRestart w:val="eachPage"/></w:footnotePr>'
        )
        grid = '<w:docGrid w:type="lines" w:linePitch="312"/>'
        s = re.sub(r"(<w:sectPr\b[^>]*>)", r"\1" + refs + fnpr, s, count=1)
        if "<w:pgSz" not in s:
            s = s.replace(
                "</w:sectPr>",
                '<w:pgSz w:w="11906" w:h="16838"/>'
                '<w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800" w:header="851" w:footer="992" w:gutter="0"/></w:sectPr>',
                1,
            )
        if "<w:printerSettings" in s:
            s = s.replace("<w:printerSettings", grid + "<w:printerSettings", 1)
        else:
            s = s.replace("</w:sectPr>", grid + "</w:sectPr>", 1)
        return s

    doc = re.sub(r"<w:sectPr\b[^>]*>.*?</w:sectPr>|<w:sectPr\b[^>]*/>", fix_sectpr, doc, flags=re.S)
    # Ensure xmlns:r is declared on <w:document> whenever footerReference/headerReference adds r:id
    if "r:id=" in doc and "xmlns:r=" not in doc:
        doc = re.sub(r"(<w:document\b)([^>]*>)", r"\1 " + NS_R + r"\2", doc, count=1)
    add_part(
        data,
        names,
        "word/footer_forum.xml",
        build_footer_part(),
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer",
        "rIdFtrForum",
    )
    if use_even_odd:
        if "word/settings.xml" in data:
            data["word/settings.xml"] = enable_even_odd_headers(data["word/settings.xml"].decode("utf-8")).encode("utf-8")
        add_part(
            data,
            names,
            "word/header_forum_odd.xml",
            build_header_part(args.header_odd),
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header",
            "rIdHdrForumOdd",
        )
        add_part(
            data,
            names,
            "word/header_forum_even.xml",
            build_header_part(args.header_even),
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header",
            "rIdHdrForumEven",
        )
        report["header_odd"] = args.header_odd
        report["header_even"] = args.header_even
    elif args.header:
        add_part(
            data,
            names,
            "word/header_forum.xml",
            build_header_part(args.header),
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header",
            "rIdHdrForum",
        )
        report["header_text"] = args.header
    report["actions"].append(
        "页面 A4 + 页脚居中页码 + 脚注①编号每页重排"
        + (" + 奇偶页页眉「%s / %s」" % (args.header_odd, args.header_even) if use_even_odd else (" + 页眉「%s」" % args.header if args.header else ""))
    )

    # ---------- styles.xml / docDefaults ----------
    st = data["word/styles.xml"].decode("utf-8")
    dd_new = (
        '<w:docDefaults><w:rPrDefault><w:rPr>'
        '<w:rFonts w:ascii="%s" w:hAnsi="%s" w:eastAsia="%s" w:cs="%s"/>'
        '<w:sz w:val="%d"/><w:szCs w:val="%d"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr>'
        '<w:snapToGrid w:val="0"/><w:spacing w:before="0" w:after="0" w:line="%d" w:lineRule="exact"/>'
        '<w:ind w:firstLine="480" w:firstLineChars="200"/>'
        '<w:jc w:val="both"/></w:pPr></w:pPrDefault></w:docDefaults>'
        % (FONT_BODY_ASCII, FONT_BODY_ASCII, FONT_BODY_EA, FONT_BODY_ASCII, sz_body, sz_body, args.line_twips)
    )
    if re.search(r"<w:docDefaults>.*?</w:docDefaults>", st, re.S):
        st = re.sub(r"<w:docDefaults>.*?</w:docDefaults>", lambda mo: dd_new, st, flags=re.S)
    else:
        st = re.sub(r"(<w:styles[^>]*>)", r"\1" + dd_new, st, count=1)
    data["word/styles.xml"] = st.encode("utf-8")
    report["actions"].append("docDefaults 重置为宋体/Times New Roman、固定值 %d 磅行距、两端对齐" % (args.line_twips // 20))

    doc = fix_image_spacing(doc)
    data["word/document.xml"] = doc.encode("utf-8")
    zout = zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED)
    for n in names:
        if n in data:
            zout.writestr(n, data[n])
    zout.close()
    print(json.dumps(report, ensure_ascii=False, indent=1))


if __name__ == "__main__":
    main()
