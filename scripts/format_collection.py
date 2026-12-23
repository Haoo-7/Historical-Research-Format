#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""format_collection.py — 史学论坛论文集合册统一排版与静态目录生成脚本

把由 Word COM (Selection.InsertFile) 合并好的合册 docx（凡例 + N 篇分节论文）统一重排为
《历史研究》规范版式（默认正文/摘要小四 sz=24，固定值 20 磅），插入统一小四目录（带点前导符、
超长条目双行折行 + PAGEREF 域），启用奇偶页不同页眉（目录与凡例静音无页眉页脚，正文奇偶交替），
统一三线表/全框表与图形尺寸，并规范脚注（兼容 WPS id=0 脚注）。

用法：
    python -X utf8 format_collection.py --src <merged.docx> --out <staged.docx>
        --odd-header "考古文博论文集" [--even-header "暨南大学第三届本科生史学论坛"]
        [--body-sz 24] [--line-twips 400] [--overrides <overrides.json>]
"""
import argparse
import copy
import json
import os
import re
import zipfile
from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
PIC = "http://schemas.openxmlformats.org/drawingml/2006/picture"
PIC_URI = "http://schemas.openxmlformats.org/drawingml/2006/picture"
XML = "http://www.w3.org/XML/1998/namespace"

PRINT_TWIPS = 8306      # 11906 - 1800 - 1800
MAX_IMG_EMU = 5274310   # 415.3 pt * 12700

DEFAULT_EVEN_HEADER = "暨南大学第三届本科生史学论坛"

NS_HDR_FTR = (
    'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
    'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"'
)

RE_H1_NUM = re.compile(r"^[一二三四五六七八九十]+、\s*\S+")
RE_H1_SPACE = re.compile(r"^[一二三四五六七八九十]+\s+\S+")
RE_H1_WORD = re.compile(
    r"^(?:引[\s\u3000]*言|前[\s\u3000]*言|绪[\s\u3000]*论(?:\s+\S.{0,22})?|"
    r"余[\s\u3000]*论|馀[\s\u3000]*论(?:[:：]\S.{0,25})?|"
    r"结[\s\u3000]*语[:：]?|结[\s\u3000]*论[:：]?|参考文献|附[\s\u3000]*录(?:[:：].{0,35})?|致[\s\u3000]*谢)$"
)
RE_H2 = re.compile(r"^（[一二三四五六七八九十]+）\s*\S+")
RE_H2_MIXED = re.compile(r"^\([一二三四五六七八九十]+）\s*\S+")
RE_H3 = re.compile(r"^\d+\s*[、.．]\s*\S+")
RE_H4 = re.compile(r"^[（(]\d+[）)]\s*\S+")
RE_ABSTRACT = re.compile(r"^(?:摘[\s\u3000]*要|【摘[\s\u3000]*要】|内容提要|提[\s\u3000]*要|关键词|关[\s\u3000]*键[\s\u3000]*词|【关键词】)(?:[:：\s]|$)")
RE_META_EXACT = re.compile(r"^(?:摘[\s\u3000]*要|【摘[\s\u3000]*要】|内容提要|提[\s\u3000]*要|关键词|关[\s\u3000]*键[\s\u3000]*词|【关键词】)[:：]?\s*$")
RE_EN_META = re.compile(r"^(?:Abstract|Key\s*words?)\s*[:：]", re.I)
RE_CAPTION = re.compile(r"^(?:（\s*)?(?:附图|附表|表格|图|表)\s*(?:[一二三四五六七八九十\d]+[：:.\s　）]?|[:：]\s*\S)")
RE_TBL_UNIT = re.compile(r"^单位[:：]")
RE_FIG_NOTE = re.compile(r"^(?:说明|注|资料来源|数据来源|图片来源|图像来源|来源|图注|表注|备注)[:：]|^(?:改绘自|引自)")
RE_FIG_LEGEND = re.compile(r"^\d+[\.．]\S+")
RE_UNIT_HINT = re.compile(r"大学|学院|学校|研究院|研究所|研究中心|学系|系|书院|博物馆|图书馆|计划")
RE_KAITI = re.compile(r"(?:楷|kaiti|stkaiti|dfkai|biaokai)", re.I)


def build_style_font_and_ind_maps(styles_root):
    """Resolve effective (eastAsia, ascii, hAnsi) fonts and paragraph indents per styleId."""
    if styles_root is None:
        return {}, {}, ("", "", ""), {}
    raw_fonts, raw_inds, based_on = {}, {}, {}
    dd_fonts, dd_ind = ("", "", ""), {}
    dd = styles_root.find(wtag("docDefaults"))
    if dd is not None:
        rf = dd.find(f"{wtag('rPrDefault')}/{wtag('rPr')}/{wtag('rFonts')}")
        if rf is not None:
            dd_fonts = tuple(rf.get(wtag(k)) or "" for k in ("eastAsia", "ascii", "hAnsi"))
        ind_el = dd.find(f"{wtag('pPrDefault')}/{wtag('pPr')}/{wtag('ind')}")
        if ind_el is not None:
            dd_ind = {k.split("}")[-1]: v for k, v in ind_el.attrib.items()}

    for st in styles_root.findall(wtag("style")):
        sid = st.get(wtag("styleId"))
        if not sid:
            continue
        bo = st.find(wtag("basedOn"))
        based_on[sid] = bo.get(wtag("val")) if bo is not None else None
        rf = st.find(f"{wtag('rPr')}/{wtag('rFonts')}")
        raw_fonts[sid] = (
            tuple(rf.get(wtag(k)) or "" for k in ("eastAsia", "ascii", "hAnsi"))
            if rf is not None else ("", "", "")
        )
        ind_el = st.find(f"{wtag('pPr')}/{wtag('ind')}")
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
        merged_f = tuple(f[i] or bf[i] for i in range(3))
        merged_ind = dict(bind)
        merged_ind.update(raw_inds[sid])
        font_cache[sid] = merged_f
        ind_cache[sid] = merged_ind
        return merged_f, merged_ind

    for sid in raw_fonts:
        resolve(sid)
    return font_cache, ind_cache, dd_fonts, dd_ind


def resolve_para_kaiti_state(p, style_maps=None):
    """Inspect original paragraph/run fonts & indents BEFORE pPr/rPr replacement.

    Returns (kaiti_run_indices_set, is_whole_kaiti, resolved_ind_dict).
    Never inspects w:cs so SongTi text with cs='楷体' is not misclassified.
    """
    font_map, ind_map, dd_fonts, dd_ind = style_maps or ({}, {}, ("", "", ""), {})
    pPr = p.find(wtag("pPr"))
    ps = None
    ppr_fonts = ("", "", "")
    ind = dict(dd_ind)
    if pPr is not None:
        ps_el = pPr.find(wtag("pStyle"))
        if ps_el is not None:
            ps = ps_el.get(wtag("val"))
        if ps in ind_map:
            ind.update(ind_map[ps])
        ind_el = pPr.find(wtag("ind"))
        if ind_el is not None:
            for k, v in ind_el.attrib.items():
                ind[k.split("}")[-1]] = v
        rf = pPr.find(f"{wtag('rPr')}/{wtag('rFonts')}")
        if rf is not None:
            ppr_fonts = tuple(rf.get(wtag(k)) or "" for k in ("eastAsia", "ascii", "hAnsi"))
    ps_fonts = font_map.get(ps, dd_fonts)

    kaiti_runs = set()
    non_kaiti_text_runs = 0
    kaiti_text_runs = 0
    ri = -1
    for r in p.iter(wtag("r")):
        anc = r.getparent()
        in_skip = False
        while anc is not None and anc is not p:
            if anc.tag.startswith(f"{{{M}}}") or anc.tag == wtag("txbxContent"):
                in_skip = True
                break
            anc = anc.getparent()
        if in_skip:
            continue
        ri += 1
        if r.find(wtag("footnoteReference")) is not None or r.find(wtag("footnoteRef")) is not None:
            continue
        rPr = r.find(wtag("rPr"))
        rs = None
        rrf = ("", "", "")
        if rPr is not None:
            rs_el = rPr.find(wtag("rStyle"))
            if rs_el is not None:
                rs = rs_el.get(wtag("val"))
            rf = rPr.find(wtag("rFonts"))
            if rf is not None:
                rrf = tuple(rf.get(wtag(k)) or "" for k in ("eastAsia", "ascii", "hAnsi"))
        rs_fonts = font_map.get(rs, ("", "", ""))
        eff_ea = rrf[0] or rs_fonts[0] or ppr_fonts[0] or ps_fonts[0]
        eff_a = rrf[1] or rs_fonts[1] or ppr_fonts[1] or ps_fonts[1]
        eff_h = rrf[2] or rs_fonts[2] or ppr_fonts[2] or ps_fonts[2]
        is_k = bool(RE_KAITI.search(eff_ea)) if eff_ea else any(RE_KAITI.search(x) for x in (eff_a, eff_h) if x)
        if is_k:
            kaiti_runs.add(ri)
        txt = "".join(t.text or "" for t in r.findall(wtag("t")))
        if txt.strip():
            if is_k:
                kaiti_text_runs += 1
            else:
                non_kaiti_text_runs += 1
    is_whole_kaiti = kaiti_text_runs > 0 and non_kaiti_text_runs == 0
    return kaiti_runs, is_whole_kaiti, ind


def wtag(n):
    return f"{{{W}}}{n}"


def ptext(p):
    return "".join(t.text or "" for t in p.findall(f".//{wtag('t')}"))


def strip_children(el, names):
    targets = {wtag(n) for n in names}
    for c in list(el):
        if c.tag in targets:
            el.remove(c)


def build_rpr(font_ea="宋体", font_ascii="Times New Roman", sz="24",
              bold=False, italic=False, u_val=None, vert_align=None, hint_ea=True):
    rPr = etree.Element(wtag("rPr"))
    rf = etree.SubElement(rPr, wtag("rFonts"))
    rf.set(wtag("ascii"), font_ascii)
    rf.set(wtag("eastAsia"), font_ea)
    rf.set(wtag("hAnsi"), font_ascii)
    rf.set(wtag("cs"), font_ascii)
    if hint_ea:
        rf.set(wtag("hint"), "eastAsia")
    if bold:
        etree.SubElement(rPr, wtag("b"))
    if italic:
        etree.SubElement(rPr, wtag("i"))
    etree.SubElement(rPr, wtag("sz")).set(wtag("val"), str(sz))
    etree.SubElement(rPr, wtag("szCs")).set(wtag("val"), str(sz))
    if u_val is not None:
        etree.SubElement(rPr, wtag("u")).set(wtag("val"), u_val)
    if vert_align is not None:
        etree.SubElement(rPr, wtag("vertAlign")).set(wtag("val"), vert_align)
    return rPr


def extract_run_flags(rPr):
    if rPr is None:
        return False, False, None, None
    b_el = rPr.find(wtag("b"))
    b = b_el is not None and b_el.get(wtag("val"), "1") not in ("0", "false")
    i_el = rPr.find(wtag("i"))
    i = i_el is not None and i_el.get(wtag("val"), "1") not in ("0", "false")
    u_el = rPr.find(wtag("u"))
    u_val = u_el.get(wtag("val")) if (u_el is not None and u_el.get(wtag("val")) not in (None, "none")) else None
    va_el = rPr.find(wtag("vertAlign"))
    va_val = va_el.get(wtag("val")) if va_el is not None else None
    return b, i, u_val, va_val


def make_ppr(jc="both", line="400", line_rule="exact", first_chars=None, first_dxa=None,
             keep_next=False, keep_lines=False, outline_lvl=None, num_pr=None, sect_pr=None,
             before="0", after="0", tabs_el=None,
             left_chars=None, left_dxa=0, right_chars=None, right_dxa=0):
    pPr = etree.Element(wtag("pPr"))
    if keep_next:
        etree.SubElement(pPr, wtag("keepNext"))
    if keep_lines:
        etree.SubElement(pPr, wtag("keepLines"))
    if num_pr is not None:
        pPr.append(copy.deepcopy(num_pr))
    if tabs_el is not None:
        pPr.append(copy.deepcopy(tabs_el))
    etree.SubElement(pPr, wtag("snapToGrid")).set(wtag("val"), "0")
    sp = etree.SubElement(pPr, wtag("spacing"))
    sp.set(wtag("before"), str(before))
    sp.set(wtag("after"), str(after))
    sp.set(wtag("line"), str(line))
    sp.set(wtag("lineRule"), line_rule)
    ind = etree.SubElement(pPr, wtag("ind"))
    if left_chars is not None:
        ind.set(wtag("leftChars"), str(left_chars))
    ind.set(wtag("left"), str(left_dxa if left_dxa is not None else 0))
    if right_chars is not None:
        ind.set(wtag("rightChars"), str(right_chars))
    ind.set(wtag("right"), str(right_dxa if right_dxa is not None else 0))
    ind.set(wtag("firstLineChars"), str(first_chars if (first_chars is not None and first_chars != 0) else 0))
    ind.set(wtag("firstLine"), str(first_dxa if (first_dxa is not None and first_dxa != 0) else 0))
    if jc is not None:
        etree.SubElement(pPr, wtag("jc")).set(wtag("val"), jc)
    if outline_lvl is not None:
        etree.SubElement(pPr, wtag("outlineLvl")).set(wtag("val"), str(outline_lvl))
    if sect_pr is not None:
        pPr.append(sect_pr)
    return pPr


def _ind_twips(ind_dict, tw_key, ch_key):
    if tw_key in ind_dict:
        return int(float(ind_dict[tw_key]))
    if ch_key in ind_dict:
        return round(int(float(ind_dict[ch_key])) * 240 / 100)
    return 0


def restyle_para(p, font_ea="宋体", font_ascii="Times New Roman", sz="24",
                 jc="both", line="400", line_rule="exact", first_chars=None, first_dxa=None,
                 bold_mode="off", keep_next=False, keep_lines=False, outline_lvl=None,
                 strip_leading_ws=False, fn_sz="24",
                 preserve_kaiti=False, style_maps=None, blockquote_indent=480):
    kaiti_runs, is_whole_kaiti, orig_ind = (
        resolve_para_kaiti_state(p, style_maps=style_maps) if preserve_kaiti else (set(), False, {})
    )
    eff_first_chars, eff_first_dxa = first_chars, first_dxa
    eff_left_chars, eff_left_dxa = None, 0
    eff_right_chars, eff_right_dxa = None, 0
    pmark_ea = font_ea
    if preserve_kaiti and is_whole_kaiti:
        pmark_ea = "楷体"
        if _ind_twips(orig_ind, "left", "leftChars") >= 300:
            eff_left_chars, eff_left_dxa = 200, int(blockquote_indent)
            if _ind_twips(orig_ind, "right", "rightChars") >= 300:
                eff_right_chars, eff_right_dxa = 200, int(blockquote_indent)
            orig_first = _ind_twips(orig_ind, "firstLine", "firstLineChars")
            orig_hang = _ind_twips(orig_ind, "hanging", "hangingChars")
            if orig_first == 0 and orig_hang == 0:
                eff_first_chars, eff_first_dxa = 0, 0

    old_pPr = p.find(wtag("pPr"))
    num_pr = old_pPr.find(wtag("numPr")) if old_pPr is not None else None
    sect_pr = old_pPr.find(wtag("sectPr")) if old_pPr is not None else None
    if old_pPr is not None:
        p.remove(old_pPr)
    new_pPr = make_ppr(
        jc=jc, line=line, line_rule=line_rule,
        first_chars=eff_first_chars, first_dxa=eff_first_dxa,
        keep_next=keep_next, keep_lines=keep_lines, outline_lvl=outline_lvl,
        num_pr=num_pr, sect_pr=None,
        left_chars=eff_left_chars, left_dxa=eff_left_dxa,
        right_chars=eff_right_chars, right_dxa=eff_right_dxa,
    )
    new_pPr.append(build_rpr(pmark_ea, font_ascii, sz, bold=(bold_mode == "on")))
    if sect_pr is not None:
        new_pPr.append(sect_pr)
    p.insert(0, new_pPr)

    stripping = strip_leading_ws
    ri = -1
    for r in list(p.iter(wtag("r"))):
        anc = r.getparent()
        in_skip = False
        while anc is not None and anc is not p:
            if anc.tag.startswith(f"{{{M}}}") or anc.tag == wtag("txbxContent"):
                in_skip = True
                break
            anc = anc.getparent()
        if in_skip:
            continue
        ri += 1

        if stripping:
            for t_el in r.findall(wtag("t")):
                txt = t_el.text or ""
                if txt:
                    stripped = txt.lstrip(" \t\u3000\xa0")
                    t_el.text = stripped
                    if stripped:
                        stripping = False
                        if stripped != stripped.rstrip() and t_el.get(f"{{{XML}}}space") != "preserve":
                            t_el.set(f"{{{XML}}}space", "preserve")
                        break
            else:
                if (
                    r.find(wtag("drawing")) is not None
                    or r.find(wtag("footnoteReference")) is not None
                    or r.find(wtag("footnoteRef")) is not None
                ):
                    stripping = False

        old_rPr = r.find(wtag("rPr"))
        old_b, old_i, old_u, old_va = extract_run_flags(old_rPr)
        has_fn_ref = r.find(wtag("footnoteReference")) is not None or r.find(wtag("footnoteRef")) is not None

        if has_fn_ref:
            run_b, run_i, run_u, run_va = False, False, None, "superscript"
            run_sz = fn_sz
            r_ea, r_ascii = "宋体", "Times New Roman"
        else:
            r_ea = "楷体" if (preserve_kaiti and ri in kaiti_runs) else font_ea
            r_ascii = font_ascii
            run_sz = sz
            run_i, run_u, run_va = old_i, old_u, old_va
            run_b = True if bold_mode == "on" else (old_b if bold_mode == "keep" else False)

        if old_rPr is not None:
            r.remove(old_rPr)
        r.insert(0, build_rpr(r_ea, r_ascii, run_sz, bold=run_b, italic=run_i, u_val=run_u, vert_align=run_va))

    return ("whole" if (preserve_kaiti and is_whole_kaiti) else ("inline" if (preserve_kaiti and kaiti_runs) else None))


_ERR_FIELD_TEXT_RE = re.compile(
    r"错误!|Error!|未找到引用源|未定义书签|Reference source not found|Bookmark not defined"
)


def _extract_ref_target(instr):
    """Return (ftype, bookmark_name) for REF/NOTEREF/PAGEREF fields, else (None, None)."""
    s = (instr or "").strip()
    m = re.match(r"^(REF|NOTEREF|PAGEREF)\b(.*)$", s, re.I | re.S)
    if not m:
        return None, None
    ftype = m.group(1).upper()
    rest = m.group(2).strip()
    tokens = re.findall(r'"[^"]*"|\S+', rest)
    skip_next = False
    for tok in tokens:
        if skip_next:
            skip_next = False
            continue
        if tok.startswith("\\"):
            if tok in ("\\*", "\\#", "\\@", "\\d"):
                skip_next = True
            continue
        return ftype, tok.strip('"')
    return ftype, None


def _collect_bookmarks(*roots):
    bms = set()
    for r in roots:
        if r is None:
            continue
        for bm in r.iter(wtag("bookmarkStart")):
            nm = bm.get(wtag("name"))
            if nm:
                bms.add(nm)
    return bms


def _should_freeze_field(instr, cached_text, valid_bookmarks, ref_enabled=True):
    if re.search(r"\bSEQ\b", instr or "", re.I):
        return "seq"
    if not ref_enabled:
        return None
    ftype, bm = _extract_ref_target(instr)
    if ftype is None:
        return None
    if ftype == "PAGEREF" and bm and bm.startswith("_Paper"):
        return None
    if valid_bookmarks is not None and bm and bm in valid_bookmarks:
        return None
    cached = (cached_text or "").strip()
    if cached and not _ERR_FIELD_TEXT_RE.search(cached):
        return "ref"
    return None


def freeze_static_fields(root, valid_bookmarks=None, ref_enabled=True):
    """Freeze SEQ fields and orphaned REF/NOTEREF/PAGEREF fields (missing target bookmark) to cached display text."""
    if root is None:
        return 0, 0
    seq_frozen = 0
    ref_frozen = 0
    for fs in reversed(list(root.iter(wtag("fldSimple")))):
        instr = fs.get(wtag("instr")) or ""
        cached_t = "".join(t.text or "" for t in fs.iter(wtag("t")))
        kind = _should_freeze_field(instr, cached_t, valid_bookmarks, ref_enabled=ref_enabled)
        if not kind:
            continue
        parent = fs.getparent()
        if parent is None:
            continue
        idx = list(parent).index(fs)
        for ch in list(fs):
            parent.insert(idx, ch)
            idx += 1
        parent.remove(fs)
        if kind == "seq":
            seq_frozen += 1
        else:
            ref_frozen += 1

    for p in list(root.iter(wtag("p"))):
        containers = [el for el in [p] + list(p.iter()) if any(ch.tag == wtag("r") and ch.find(wtag("fldChar")) is not None for ch in el)]
        for container in containers:
            stack = []
            to_remove = []
            for ch in list(container):
                if ch.tag != wtag("r"):
                    if stack and stack[-1]["sep_idx"] is not None:
                        for t in ch.iter(wtag("t")):
                            stack[-1]["disp"].append(t.text or "")
                    continue
                fc = ch.find(wtag("fldChar"))
                if fc is not None:
                    ft = fc.get(wtag("fldCharType"))
                    if ft == "begin":
                        stack.append({"runs": [ch], "instr": [], "disp": [], "sep_idx": None})
                    elif ft == "separate":
                        if stack:
                            stack[-1]["sep_idx"] = len(stack[-1]["runs"])
                            stack[-1]["runs"].append(ch)
                    elif ft == "end":
                        if stack:
                            st = stack.pop()
                            st["runs"].append(ch)
                            kind = _should_freeze_field("".join(st["instr"]), "".join(st["disp"]), valid_bookmarks, ref_enabled=ref_enabled)
                            if kind and st["sep_idx"] is not None:
                                for ri, rr in enumerate(st["runs"]):
                                    if ri <= st["sep_idx"] or ri == len(st["runs"]) - 1:
                                        to_remove.append(rr)
                                if kind == "seq":
                                    seq_frozen += 1
                                else:
                                    ref_frozen += 1
                    continue
                if stack:
                    stack[-1]["runs"].append(ch)
                    if stack[-1]["sep_idx"] is None:
                        for it in ch.findall(wtag("instrText")):
                            stack[-1]["instr"].append(it.text or "")
                    else:
                        for t in ch.findall(wtag("t")):
                            stack[-1]["disp"].append(t.text or "")
            for rr in to_remove:
                if rr.getparent() is container:
                    container.remove(rr)
    return seq_frozen, ref_frozen


def freeze_seq_fields(body):
    """Freeze Word SEQ fields (e.g. 'SEQ 图') to their cached per-paper text before global Fields.Update()."""
    return freeze_static_fields(body, valid_bookmarks=None, ref_enabled=False)[0]


def _is_in_fallback(el):
    anc = el.getparent()
    while anc is not None:
        if anc.tag == f"{{{MC}}}Fallback":
            return True
        anc = anc.getparent()
    return False


def _direct_prose_text(p_el):
    out = []
    for ch in p_el:
        if ch.tag != wtag("r"):
            continue
        if (
            ch.find(wtag("drawing")) is not None
            or ch.find(wtag("pict")) is not None
            or ch.find(f"{{{MC}}}AlternateContent") is not None
        ):
            continue
        out.append("".join(t.text or "" for t in ch.findall(wtag("t"))))
    return "".join(out).strip()


_SYM_SQUARE_FONTS = {"wingdings", "wingdings 2", "wingdings 3", "webdings"}
_SYM_SQUARE_CHARS = {"00A3", "F0A3", "006F", "F06F", "00A8", "F0A8", "0052", "F052"}
_CNKI_PUA_RE = re.compile(r"[\ue5c0-\ue5ff]+")


def _sym_to_text(sym_el):
    font = (sym_el.get(wtag("font")) or "").strip().lower()
    ch = (sym_el.get(wtag("char")) or "").strip().upper()
    if font in _SYM_SQUARE_FONTS and (not ch or ch in _SYM_SQUARE_CHARS):
        return "\u25a1"
    return "\u25a1" if ch in _SYM_SQUARE_CHARS else ""


def _para_text_with_sym(p_el):
    parts = []
    for node in p_el.iter():
        if node.tag == wtag("t"):
            parts.append(node.text or "")
        elif node.tag == wtag("sym"):
            parts.append(_sym_to_text(node))
    return " ".join("".join(parts).split())


def clean_hyperlinks_and_pua(root):
    """Remove empty non-bookmark <w:hyperlink> / empty HYPERLINK fields (preventing Word URL expansion) and strip CNKI PUA chars."""
    if root is None:
        return 0, 0
    hl_removed, pua_stripped = 0, 0
    keep_content_tags = {
        wtag("drawing"), wtag("pict"), wtag("object"), wtag("sym"),
        wtag("footnoteReference"), wtag("footnoteRef"), wtag("fldChar"),
    }
    for hl in list(root.iter(wtag("hyperlink"))):
        anchor = hl.get(wtag("anchor")) or ""
        if anchor.startswith(("_Paper", "_Toc")):
            continue
        vis_txt = "".join(t.text or "" for t in hl.iter(wtag("t"))).strip()
        has_media = any(el.tag in keep_content_tags or el.tag.startswith(f"{{{M}}}") for el in hl.iter())
        if not vis_txt and not has_media:
            par = hl.getparent()
            if par is not None:
                par.remove(hl)
                hl_removed += 1

    # Also remove empty complex { HYPERLINK "..." } fields (no visible text in separate..end)
    for p in list(root.iter(wtag("p"))):
        stk = []
        to_del = []
        for ch in list(p):
            if ch.tag != wtag("r"):
                continue
            fc = ch.find(wtag("fldChar"))
            if fc is not None:
                ft = fc.get(wtag("fldCharType"))
                if ft == "begin":
                    stk.append({"runs": [ch], "instr": [], "disp": [], "sep": False, "media": False})
                elif ft == "separate":
                    if stk:
                        stk[-1]["sep"] = True
                        stk[-1]["runs"].append(ch)
                elif ft == "end":
                    if stk:
                        st = stk.pop()
                        st["runs"].append(ch)
                        if re.match(r"^\s*HYPERLINK\b", "".join(st["instr"]), re.I):
                            if not "".join(st["disp"]).strip() and not st["media"]:
                                to_del.extend(st["runs"])
                continue
            if stk:
                stk[-1]["runs"].append(ch)
                if not stk[-1]["sep"]:
                    for it in ch.findall(wtag("instrText")):
                        stk[-1]["instr"].append(it.text or "")
                else:
                    for t in ch.findall(wtag("t")):
                        stk[-1]["disp"].append(t.text or "")
                    if any(el.tag in keep_content_tags or el.tag.startswith(f"{{{M}}}") for el in ch.iter()):
                        stk[-1]["media"] = True
        for rr in to_del:
            if rr.getparent() is p:
                p.remove(rr)
                hl_removed += 1

    for t in root.iter(wtag("t")):
        if t.text and _CNKI_PUA_RE.search(t.text):
            t.text, n = _CNKI_PUA_RE.subn("", t.text)
            pua_stripped += n
    return hl_removed, pua_stripped


def _extract_anchor_meta(anc):
    wrap = next((etree.QName(c).localname for c in anc if etree.QName(c).localname.startswith("wrap")), "?")
    ph = anc.find(f"{{{WP}}}positionH")
    pos_h = 0
    if ph is not None and len(ph):
        t = (ph[0].text or "").strip()
        if re.match(r"^-?\d+$", t):
            pos_h = int(t)
        elif t == "center":
            pos_h = 2500000
        elif t == "right":
            pos_h = 5000000
    pv = anc.find(f"{{{WP}}}positionV")
    pos_v = 0
    if pv is not None and len(pv):
        t = (pv[0].text or "").strip()
        if re.match(r"^-?\d+$", t):
            pos_v = int(t)
    gd = anc.find(f".//{{{A}}}graphicData")
    uri = gd.get("uri") if gd is not None else ""
    has_blip = bool(anc.findall(f".//{{{A}}}blip")) and not uri.endswith("/diagram")
    tbx_lines = []
    for tb in anc.findall(f".//{wtag('txbxContent')}"):
        for tp in tb.findall(wtag("p")):
            s = _para_text_with_sym(tp)
            if s:
                tbx_lines.append(s)
    return wrap, pos_h, pos_v, has_blip, tbx_lines


def _anchor_container_in_p(anc, p_el):
    node = anc
    alt = None
    drw = None
    while node is not None and node is not p_el:
        if node.tag == f"{{{MC}}}AlternateContent":
            alt = node
        elif node.tag == wtag("drawing"):
            drw = node
        node = node.getparent()
    return alt if alt is not None else drw


def _strip_converted_containers(p_el, containers):
    keep_tags = {
        wtag("t"), wtag("drawing"), wtag("pict"), wtag("footnoteReference"),
        wtag("footnoteRef"), wtag("br"), wtag("tab"), wtag("fldChar"),
        wtag("instrText"), wtag("sym"), f"{{{MC}}}AlternateContent",
    }
    for c in containers:
        par = c.getparent()
        if par is not None:
            par.remove(c)
            if par.tag == wtag("r") and not any(ch.tag in keep_tags or ch.tag.startswith(f"{{{M}}}") for ch in par):
                par_p = par.getparent()
                if par_p is not None:
                    par_p.remove(par)


def _make_inline_drawing_para(anc):
    p = etree.Element(wtag("p"))
    r = etree.SubElement(p, wtag("r"))
    drw = etree.SubElement(r, wtag("drawing"))
    inl = etree.SubElement(drw, f"{{{WP}}}inline", {
        "distT": "0", "distB": "0", "distL": "0", "distR": "0",
    })
    for tag in ("extent", "effectExtent", "docPr", "cNvGraphicFramePr"):
        el = anc.find(f"{{{WP}}}{tag}")
        if el is not None:
            inl.append(copy.deepcopy(el))
    gr = anc.find(f"{{{A}}}graphic")
    if gr is not None:
        inl.append(copy.deepcopy(gr))
    return p


def _make_caption_para(text):
    p = etree.Element(wtag("p"))
    r = etree.SubElement(p, wtag("r"))
    t = etree.SubElement(r, wtag("t"))
    t.set(f"{{{XML}}}space", "preserve")
    t.text = text
    return p


def normalize_floating_figures(body):
    """Convert wrapSquare/wrapNone or textbox-caption anchors into centered inline images + standard captions."""
    converted = 0
    skip_ps = set()
    for p in list(body):
        if p.tag != wtag("p") or p in skip_ps:
            continue
        ancs = [a for a in p.findall(f".//{{{WP}}}anchor") if not _is_in_fallback(a)]
        if not ancs:
            continue
        items = []
        for idx_a, a in enumerate(ancs):
            wrap, ph, pv, has_blip, tbx_lines = _extract_anchor_meta(a)
            cont = _anchor_container_in_p(a, p)
            items.append((idx_a, a, cont, wrap, ph, pv, has_blip, tbx_lines))

        # Look ahead to check whether next non-empty paragraph is a figure caption
        cur_siblings = list(body)
        pos_p = cur_siblings.index(p)
        next_ne = None
        for nxt in cur_siblings[pos_p + 1:]:
            if nxt.tag != wtag("p"):
                break
            nt = "".join(t.text or "" for t in nxt.iter(wtag("t"))).strip()
            has_n_drw = any(not _is_in_fallback(x) for x in nxt.findall(f".//{wtag('drawing')}"))
            if nt or has_n_drw:
                next_ne = nxt
                break
        next_txt = "".join(t.text or "" for t in next_ne.iter(wtag("t"))).strip() if next_ne is not None else ""
        next_is_cap = bool(re.match(r"^(?:图|附图)\s*\d+", next_txt))

        need_convert = any(
            it[7]
            or (it[6] and it[3] in ("wrapSquare", "wrapTight", "wrapThrough", "wrapNone"))
            or (it[6] and it[3] == "wrapTopAndBottom" and next_is_cap)
            for it in items
        )
        if not need_convert:
            continue

        prose_before = _direct_prose_text(p)
        if not prose_before and next_ne is not None and not _direct_prose_text(next_ne):
            nxt_ancs = [a for a in next_ne.findall(f".//{{{WP}}}anchor") if not _is_in_fallback(a)]
            nxt_metas = [(_extract_anchor_meta(a), a) for a in nxt_ancs]
            if nxt_metas and all(m[4] and not m[3] for m, _ in nxt_metas):
                nxt_conts = []
                for idx_n, ((w2, ph2, pv2, hb2, tb2), a2) in enumerate(nxt_metas):
                    c2 = _anchor_container_in_p(a2, next_ne)
                    items.append((len(items) + idx_n, a2, c2, w2, ph2, pv2, hb2, tb2))
                    if c2 is not None:
                        nxt_conts.append(c2)
                _strip_converted_containers(next_ne, nxt_conts)
                skip_ps.add(next_ne)

        pics = []
        caps = []
        target_conts = []
        for idx_a, a, cont, wrap, ph, pv, has_blip, tbx_lines in items:
            if has_blip:
                pics.append((pv // 500000, ph, idx_a, a))
                if cont is not None:
                    target_conts.append(cont)
            if tbx_lines:
                for line in tbx_lines:
                    m_num = re.match(r"^(?:图|附图)\s*(\d+)", line)
                    num_k = int(m_num.group(1)) if m_num else 10**6
                    caps.append((num_k, pv // 500000, ph, idx_a, line))
                if cont is not None:
                    target_conts.append(cont)

        if not pics and not caps:
            continue
        pics.sort(key=lambda x: (x[0], x[1], x[2]))
        caps.sort(key=lambda x: (x[0], x[1], x[2], x[3]))

        emitted = []
        if len(pics) == len(caps) and pics:
            for (_, _, _, a), (_, _, _, _, txt) in zip(pics, caps):
                emitted.append(_make_inline_drawing_para(a))
                emitted.append(_make_caption_para(txt))
        else:
            for _, _, _, a in pics:
                emitted.append(_make_inline_drawing_para(a))
            for _, _, _, _, txt in caps:
                emitted.append(_make_caption_para(txt))

        _strip_converted_containers(p, target_conts)
        after_prose = _direct_prose_text(p)
        has_sect = p.find(f"{wtag('pPr')}/{wtag('sectPr')}") is not None
        has_rem_math = p.find(f".//{{{M}}}oMath") is not None or p.find(f".//{{{M}}}oMathPara") is not None
        has_rem_draw = p.find(f".//{wtag('drawing')}") is not None

        ins_idx = list(body).index(p)
        if not after_prose and not has_sect and not has_rem_math and not has_rem_draw:
            for k, ep in enumerate(emitted):
                body.insert(ins_idx + k, ep)
            body.remove(p)
        elif after_prose.endswith(("：", ":")) and not re.search(r"[如见]图\s*\d", after_prose):
            for k, ep in enumerate(emitted):
                body.insert(ins_idx + k, ep)
        else:
            for k, ep in enumerate(emitted):
                body.insert(ins_idx + 1 + k, ep)
        converted += len(pics) or len(caps)
    return converted


def scale_drawings(body):
    scaled = 0
    for drw in body.iter(wtag("drawing")):
        box = drw.find(f"{{{WP}}}inline")
        if box is None:
            box = drw.find(f"{{{WP}}}anchor")
        if box is None:
            continue
        ext = box.find(f"{{{WP}}}extent")
        if ext is None:
            continue
        cx = int(ext.get("cx") or 0)
        cy = int(ext.get("cy") or 0)
        if cx > MAX_IMG_EMU:
            new_cy = round(cy * MAX_IMG_EMU / cx)
            ext.set("cx", str(MAX_IMG_EMU))
            ext.set("cy", str(new_cy))
            for a_ext in box.findall(f".//{{{A}}}xfrm/{{{A}}}ext"):
                old_acx = int(a_ext.get("cx") or 0)
                if old_acx == cx or old_acx > MAX_IMG_EMU:
                    old_acy = int(a_ext.get("cy") or cy)
                    a_ext.set("cx", str(MAX_IMG_EMU))
                    a_ext.set("cy", str(round(old_acy * MAX_IMG_EMU / old_acx) if old_acx else new_cy))
            eff = box.find(f"{{{WP}}}effectExtent")
            if eff is not None:
                for side in ("l", "t", "r", "b"):
                    eff.set(side, "0")
            scaled += 1
    return scaled


def is_empty_nonessential_p(p):
    pPr = p.find(wtag("pPr"))
    if pPr is not None and pPr.find(wtag("sectPr")) is not None:
        return False
    if ptext(p).strip():
        return False
    for tag in (wtag("drawing"), wtag("pict"), f"{{{M}}}oMath", f"{{{M}}}oMathPara", wtag("object"), wtag("fldChar")):
        if p.find(f".//{tag}") is not None:
            return False
    return True


def has_tall_math(p):
    for tag in ("f", "nary", "rad", "limLow", "limUpp", "m", "eqArr", "sSup", "sSub", "sSubSup"):
        if p.find(f".//{{{M}}}{tag}") is not None:
            return True
    return False


def detect_and_fix_numbering(body, num_root, body_sz="24", style_maps=None):
    """Classify each used numId semantically by numFmt/lvlText + paragraph text and normalize numbering.xml."""
    if num_root is None:
        return {}
    samples = {}
    sample_paras = {}
    for p in body.findall(wtag("p")):
        np = p.find(f"{wtag('pPr')}/{wtag('numPr')}/{wtag('numId')}")
        if np is not None:
            nid = np.get(wtag("val"))
            if nid and nid != "0":
                samples.setdefault(nid, []).append(ptext(p).strip())
                sample_paras.setdefault(nid, []).append(p)

    abs_by_id = {an.get(wtag("abstractNumId")): an for an in num_root.findall(wtag("abstractNum"))}
    num_role_map = {}

    for n in num_root.findall(wtag("num")):
        nid = n.get(wtag("numId"))
        if nid not in samples:
            continue
        aid_el = n.find(wtag("abstractNumId"))
        if aid_el is None:
            continue
        an = abs_by_id.get(aid_el.get(wtag("val")))
        if an is None:
            continue
        lvl0 = next((l for l in an.findall(wtag("lvl")) if l.get(wtag("ilvl")) == "0"), None)
        if lvl0 is None:
            continue

        nf_el = lvl0.find(wtag("numFmt"))
        lt_el = lvl0.find(wtag("lvlText"))
        nfmt = nf_el.get(wtag("val")) if nf_el is not None else ""
        lt = lt_el.get(wtag("val")) if lt_el is not None else ""
        st_texts = [s for s in samples[nid] if s]

        if lt == "%1、":
            role = "h1"
            fmt, new_lt, suff, ea, asc, sz, bold = "chineseCounting", "%1、", "nothing", "黑体", "黑体", "32", False
        elif lt in ("（%1）", "(%1)") and nfmt in ("chineseCounting", "chineseCountingThousand", "japaneseCounting"):
            role = "h2"
            fmt, new_lt, suff, ea, asc, sz, bold = "chineseCounting", "（%1）", "nothing", "黑体", "黑体", "30", False
        elif lt in ("（%1）", "(%1)") and nfmt == "decimal":
            role = "h4"
            fmt, new_lt, suff, ea, asc, sz, bold = "decimal", "（%1）", "nothing", "宋体", "Times New Roman", "24", True
        elif lt == "%1.":
            if all(re.match(r"^(S\.|P\.|BD|台|Дх)", s) and len(s) <= 18 for s in st_texts):
                role = "h4"
                fmt, new_lt, suff, ea, asc, sz, bold = "decimal", "%1.", "space", "宋体", "Times New Roman", "24", True
            elif st_texts and all(len(s) <= 40 and not s.endswith(("。", "？", "！", "；", "：")) for s in st_texts):
                role = "h3"
                fmt, new_lt, suff, ea, asc, sz, bold = "decimal", "%1.", "space", "黑体", "黑体", "28", False
            else:
                role = "body"
                fmt, new_lt, suff, ea, asc, sz, bold = "decimal", "%1.", "space", "宋体", "Times New Roman", body_sz, False
        elif lt == "[%1]":
            role = "ref"
            fmt, new_lt, suff, ea, asc, sz, bold = "decimal", "[%1]", "space", "宋体", "Times New Roman", body_sz, False
        elif lt == "第%1，":
            role = "body"
            fmt, new_lt, suff, ea, asc, sz, bold = "chineseCounting", "第%1，", "nothing", "宋体", "Times New Roman", body_sz, False
        else:
            continue

        num_role_map[nid] = role
        if role == "body" and style_maps is not None:
            ps_list = [p for p in sample_paras.get(nid, []) if ptext(p).strip()]
            if ps_list and all(resolve_para_kaiti_state(p, style_maps=style_maps)[1] for p in ps_list):
                ea = "楷体"
        start_el = lvl0.find(wtag("start"))
        start_val = start_el.get(wtag("val")) if start_el is not None else "1"
        for c in list(lvl0):
            lvl0.remove(c)
        etree.SubElement(lvl0, wtag("start")).set(wtag("val"), start_val)
        etree.SubElement(lvl0, wtag("numFmt")).set(wtag("val"), fmt)
        etree.SubElement(lvl0, wtag("lvlText")).set(wtag("val"), new_lt)
        etree.SubElement(lvl0, wtag("lvlJc")).set(wtag("val"), "left")
        etree.SubElement(lvl0, wtag("suff")).set(wtag("val"), suff)
        lvl0.append(build_rpr(ea, asc, sz, bold=bold))

    # Strip any remaining japaneseCounting in unused abstractNum levels
    for an in num_root.findall(wtag("abstractNum")):
        for l in an.findall(wtag("lvl")):
            nf = l.find(wtag("numFmt"))
            if nf is not None and nf.get(wtag("val")) == "japaneseCounting":
                nf.set(wtag("val"), "chineseCounting")

    return num_role_map


def make_bdr_tag(tag, val, sz=None, space="0", color="auto"):
    el = etree.Element(wtag(tag))
    el.set(wtag("val"), val)
    if sz is not None:
        el.set(wtag("sz"), str(sz))
    if val not in ("nil", "none"):
        el.set(wtag("space"), str(space))
        el.set(wtag("color"), color)
    return el


def is_three_line_table(tbl, style_borders=None):
    tblPr = tbl.find(wtag("tblPr"))
    tb = tblPr.find(wtag("tblBorders")) if tblPr is not None else None
    tbd = {etree.QName(x).localname: x.get(wtag("val")) for x in tb} if tb is not None else {}
    if not tbd and style_borders:
        st_el = tblPr.find(wtag("tblStyle")) if tblPr is not None else None
        if st_el is not None:
            tbd = style_borders.get(st_el.get(wtag("val")), {})
    cb0 = tbl.find(f".//{wtag('tc')}/{wtag('tcPr')}/{wtag('tcBorders')}")
    cbd = {etree.QName(x).localname: x.get(wtag("val")) for x in cb0} if cb0 is not None else {}
    if tbd.get("left") in ("none", "nil") or cbd.get("left") in ("none", "nil"):
        return True
    if cbd and ("top" in cbd or "bottom" in cbd) and "left" not in cbd:
        return True
    return False


def collect_table_style_borders(styles_root):
    res = {}
    if styles_root is None:
        return res
    for st in styles_root.findall(wtag("style")):
        if st.get(wtag("type")) != "table":
            continue
        sid = st.get(wtag("styleId"))
        tb = st.find(f"{wtag('tblPr')}/{wtag('tblBorders')}")
        if tb is not None and sid:
            res[sid] = {etree.QName(x).localname: x.get(wtag("val")) for x in tb}
    return res


def format_table(tbl, style_borders=None):
    tblGrid = tbl.find(wtag("tblGrid"))
    cols = [int(gc.get(wtag("w")) or 0) for gc in tblGrid.findall(wtag("gridCol"))] if tblGrid is not None else []
    orig_sum = sum(cols)
    if orig_sum > PRINT_TWIPS:
        target_sum = PRINT_TWIPS
    elif cols and cols[0] < 500 and orig_sum < 7000 and len(cols) >= 3:
        target_sum = 7800
    else:
        target_sum = orig_sum

    if orig_sum > 0 and target_sum != orig_sum:
        new_cols = [round(c * target_sum / orig_sum) for c in cols]
        new_cols[-1] += target_sum - sum(new_cols)
    else:
        new_cols = cols
    if tblGrid is not None:
        for gc, w in zip(tblGrid.findall(wtag("gridCol")), new_cols):
            gc.set(wtag("w"), str(w))
    total_w = sum(new_cols)

    three_line = is_three_line_table(tbl, style_borders=style_borders)
    old_tblPr = tbl.find(wtag("tblPr"))
    tblPr = etree.Element(wtag("tblPr"))
    tblW = etree.SubElement(tblPr, wtag("tblW"))
    tblW.set(wtag("w"), str(total_w if total_w > 0 else PRINT_TWIPS))
    tblW.set(wtag("type"), "dxa")
    etree.SubElement(tblPr, wtag("jc")).set(wtag("val"), "center")
    bdrs = etree.SubElement(tblPr, wtag("tblBorders"))
    if three_line:
        bdrs.append(make_bdr_tag("top", "single", "12"))
        bdrs.append(make_bdr_tag("left", "nil"))
        bdrs.append(make_bdr_tag("bottom", "single", "12"))
        bdrs.append(make_bdr_tag("right", "nil"))
        bdrs.append(make_bdr_tag("insideH", "nil"))
        bdrs.append(make_bdr_tag("insideV", "nil"))
    else:
        for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
            bdrs.append(make_bdr_tag(side, "single", "4"))
    etree.SubElement(tblPr, wtag("tblLayout")).set(wtag("type"), "fixed")
    cellMar = etree.SubElement(tblPr, wtag("tblCellMar"))
    for side, wv in (("top", "40"), ("left", "80"), ("bottom", "40"), ("right", "80")):
        m = etree.SubElement(cellMar, wtag(side))
        m.set(wtag("w"), wv)
        m.set(wtag("type"), "dxa")
    if old_tblPr is not None:
        tbl.remove(old_tblPr)
    tbl.insert(0, tblPr)

    rows = tbl.findall(wtag("tr"))
    n_rows = len(rows)
    first_col_txt = ptext(rows[0].find(wtag("tc"))).strip() if rows and rows[0].find(wtag("tc")) is not None else ""
    is_two_system_tbl = n_rows == 2 and first_col_txt == "系统一"

    for ri, tr in enumerate(rows):
        trPr = tr.find(wtag("trPr"))
        if trPr is None:
            trPr = etree.Element(wtag("trPr"))
            tr.insert(0, trPr)
        strip_children(trPr, {"tblHeader", "cantSplit"})
        row_txt_len = sum(len(ptext(tc)) for tc in tr.findall(wtag("tc")))
        if row_txt_len < 450:
            etree.SubElement(trPr, wtag("cantSplit"))
        if ri == 0 and n_rows >= 3:
            etree.SubElement(trPr, wtag("tblHeader"))

        col_cursor = 0
        for tc in tr.findall(wtag("tc")):
            old_tcPr = tc.find(wtag("tcPr"))
            span, vmerge, tl2br = 1, None, None
            if old_tcPr is not None:
                gs = old_tcPr.find(wtag("gridSpan"))
                if gs is not None:
                    span = int(gs.get(wtag("val")) or 1)
                vm = old_tcPr.find(wtag("vMerge"))
                if vm is not None:
                    vmerge = copy.deepcopy(vm)
                old_tc_bdrs = old_tcPr.find(wtag("tcBorders"))
                if old_tc_bdrs is not None:
                    tl = old_tc_bdrs.find(wtag("tl2br"))
                    if tl is not None:
                        tl2br = copy.deepcopy(tl)

            if new_cols:
                tc_w = sum(new_cols[col_cursor:col_cursor + span]) if col_cursor + span <= len(new_cols) else new_cols[-1]
            else:
                tc_w = 0
            col_cursor += span

            new_tcPr = etree.Element(wtag("tcPr"))
            if tc_w > 0:
                tcW_el = etree.SubElement(new_tcPr, wtag("tcW"))
                tcW_el.set(wtag("w"), str(tc_w))
                tcW_el.set(wtag("type"), "dxa")
            if span > 1:
                etree.SubElement(new_tcPr, wtag("gridSpan")).set(wtag("val"), str(span))
            if vmerge is not None:
                new_tcPr.append(vmerge)

            tcBdrs = etree.SubElement(new_tcPr, wtag("tcBorders"))
            if three_line:
                top_b = make_bdr_tag("top", "single", "12") if ri == 0 else (make_bdr_tag("top", "single", "4") if ri == 1 else make_bdr_tag("top", "nil"))
                bot_b = make_bdr_tag("bottom", "single", "4") if (ri == 0 and n_rows > 1) else (make_bdr_tag("bottom", "single", "12") if ri == n_rows - 1 else make_bdr_tag("bottom", "nil"))
                tcBdrs.append(top_b)
                tcBdrs.append(make_bdr_tag("left", "nil"))
                tcBdrs.append(bot_b)
                tcBdrs.append(make_bdr_tag("right", "nil"))
                if tl2br is not None:
                    tcBdrs.append(tl2br)
            else:
                for side in ("top", "left", "bottom", "right"):
                    tcBdrs.append(make_bdr_tag(side, "single", "4"))

            etree.SubElement(new_tcPr, wtag("vAlign")).set(wtag("val"), "center")
            if old_tcPr is not None:
                tc.remove(old_tcPr)
            tc.insert(0, new_tcPr)

            for cp in tc.findall(wtag("p")):
                has_img = cp.find(f".//{wtag('drawing')}") is not None or cp.find(f".//{wtag('pict')}") is not None
                ct = ptext(cp).strip()
                cpPr = cp.find(wtag("pPr"))
                orig_jc = cpPr.find(wtag("jc")).get(wtag("val")) if (cpPr is not None and cpPr.find(wtag("jc")) is not None) else None
                if has_img and not ct:
                    c_jc = "center"
                elif ri == 0 or (len(ct) <= 12 and n_rows > 2 and not is_two_system_tbl):
                    if orig_jc in ("center", "left", "right") and ri > 0:
                        c_jc = orig_jc if orig_jc != "right" else "left"
                    elif ri == 0 and row_txt_len < 120:
                        c_jc = "center"
                    elif len(ct) <= 10 and "\n" not in ct and not is_two_system_tbl:
                        c_jc = orig_jc or "center"
                    else:
                        c_jc = "left"
                else:
                    c_jc = "both" if len(ct) > 60 else (orig_jc if orig_jc in ("center", "left") else "left")
                bmode = "on" if (ri == 0 and n_rows >= 3) else "keep"
                restyle_para(
                    cp, font_ea="宋体", font_ascii="Times New Roman", sz="18",
                    jc=c_jc, line="240", line_rule="auto",
                    first_chars=0, first_dxa=0, bold_mode=bmode,
                    strip_leading_ws=True, fn_sz="18",
                )
    return n_rows


def normalize_cross_run_pages(p):
    t_els = p.findall(f".//{wtag('t')}")
    if not t_els:
        return 0
    fixes = 0
    pat_single = re.compile(r"(?<![第\d])页\s*(\d+(?:\s*[-–—~至]\s*\d+)?[a-cA-C]?)")
    for t in t_els:
        if t.text and "页" in t.text:
            new_s, n = pat_single.subn(lambda m: f"第{m.group(1).strip()}页", t.text)
            if n:
                t.text = new_s
                fixes += n
    for idx in range(len(t_els) - 1):
        s0 = t_els[idx].text or ""
        s1 = t_els[idx + 1].text or ""
        if s0.endswith("页") and not s0.endswith("第页") and (len(s0) < 2 or not s0[-2].isdigit()) and s1:
            m = re.match(r"^(\s*\d+(?:\s*[-–—~至]\s*\d+)?[a-cA-C]?)(.*)$", s1, re.S)
            if m:
                t_els[idx].text = s0[:-1] + "第"
                t_els[idx + 1].text = m.group(1).lstrip() + "页" + m.group(2)
                fixes += 1
    return fixes


def fix_footnotes(fn_root):
    if fn_root is None:
        return 0, 0
    lead_fixed, page_fixed = 0, 0
    for fn in fn_root.findall(wtag("footnote")):
        if fn.get(wtag("type")) in ("separator", "continuationSeparator", "continuationNotice"):
            continue
        fid = int(fn.get(wtag("id")) or "0")
        if fid < 0:
            continue
        for pi, p in enumerate(fn.findall(wtag("p"))):
            runs = p.findall(wtag("r"))
            ref_idx = next((ri for ri, r in enumerate(runs) if r.find(wtag("footnoteRef")) is not None), None)
            if ref_idx is not None and ref_idx > 0:
                for ri in range(ref_idx):
                    prev_r = runs[ri]
                    if (
                        prev_r.find(wtag("drawing")) is None
                        and prev_r.find(wtag("pict")) is None
                        and prev_r.find(wtag("fldChar")) is None
                    ):
                        prev_t = "".join(x.text or "" for x in prev_r.findall(wtag("t")))
                        if prev_t.strip() in ("", "[", "［", "(", "（", "【"):
                            for x in prev_r.findall(wtag("t")):
                                if x.text:
                                    lead_fixed += 1
                                x.text = ""
                            if not any(ch.tag not in (wtag("rPr"), wtag("t")) for ch in prev_r):
                                p.remove(prev_r)
                runs = p.findall(wtag("r"))
                ref_idx = next((ri for ri, r in enumerate(runs) if r.find(wtag("footnoteRef")) is not None), None)
            if pi == 0:
                start_ri = (ref_idx + 1) if ref_idx is not None else 0
                for ri in range(start_ri, len(runs)):
                    done = False
                    for t_el in runs[ri].findall(wtag("t")):
                        txt = t_el.text or ""
                        if txt:
                            new_t = txt.lstrip(" \t\u3000\xa0]】")
                            if new_t != txt:
                                t_el.text = new_t
                                lead_fixed += 1
                            if new_t:
                                done = True
                                break
                    if done:
                        break
            for rr in reversed(runs):
                done_r = False
                for t_el in reversed(rr.findall(wtag("t"))):
                    txt = t_el.text or ""
                    if txt:
                        new_t = txt.rstrip(" \t\u3000\xa0")
                        if new_t != txt:
                            t_el.text = new_t
                            lead_fixed += 1
                        if new_t:
                            done_r = True
                            break
                if done_r or rr.find(wtag("drawing")) is not None or rr.find(wtag("pict")) is not None:
                    break
            page_fixed += normalize_cross_run_pages(p)
            restyle_para(
                p, font_ea="宋体", font_ascii="Times New Roman", sz="18",
                jc="both", line="240", line_rule="auto",
                first_chars=0, first_dxa=0, bold_mode="off", fn_sz="18",
            )
    return lead_fixed, page_fixed


def build_bookmark_pair(bm_id, name):
    bs = etree.Element(wtag("bookmarkStart"))
    bs.set(wtag("id"), str(bm_id))
    bs.set(wtag("name"), name)
    be = etree.Element(wtag("bookmarkEnd"))
    be.set(wtag("id"), str(bm_id))
    return bs, be


def build_sect_pr(hdr_default, hdr_even, ftr_default, ftr_even, pg_start=None, is_first=False,
                  hdr_first=None, ftr_first=None, pg_mar=None):
    sp = etree.Element(wtag("sectPr"))
    if hdr_first:
        hr = etree.SubElement(sp, wtag("headerReference"))
        hr.set(wtag("type"), "first")
        hr.set(f"{{{R}}}id", hdr_first)
    if hdr_default:
        hr = etree.SubElement(sp, wtag("headerReference"))
        hr.set(wtag("type"), "default")
        hr.set(f"{{{R}}}id", hdr_default)
    if hdr_even:
        hr = etree.SubElement(sp, wtag("headerReference"))
        hr.set(wtag("type"), "even")
        hr.set(f"{{{R}}}id", hdr_even)
    if ftr_first:
        fr = etree.SubElement(sp, wtag("footerReference"))
        fr.set(wtag("type"), "first")
        fr.set(f"{{{R}}}id", ftr_first)
    if ftr_default:
        fr = etree.SubElement(sp, wtag("footerReference"))
        fr.set(wtag("type"), "default")
        fr.set(f"{{{R}}}id", ftr_default)
    if ftr_even:
        fr = etree.SubElement(sp, wtag("footerReference"))
        fr.set(wtag("type"), "even")
        fr.set(f"{{{R}}}id", ftr_even)

    fpr = etree.SubElement(sp, wtag("footnotePr"))
    etree.SubElement(fpr, wtag("numFmt")).set(wtag("val"), "decimalEnclosedCircleChinese")
    etree.SubElement(fpr, wtag("numRestart")).set(wtag("val"), "eachPage")

    if not is_first:
        etree.SubElement(sp, wtag("type")).set(wtag("val"), "nextPage")

    pgSz = etree.SubElement(sp, wtag("pgSz"))
    pgSz.set(wtag("w"), "11906")
    pgSz.set(wtag("h"), "16838")
    top_m, right_m, bot_m, left_m = pg_mar or ("1440", "1800", "1440", "1800")
    pgMar = etree.SubElement(sp, wtag("pgMar"))
    pgMar.set(wtag("top"), top_m)
    pgMar.set(wtag("right"), right_m)
    pgMar.set(wtag("bottom"), bot_m)
    pgMar.set(wtag("left"), left_m)
    pgMar.set(wtag("header"), "850")
    pgMar.set(wtag("footer"), "992")
    pgMar.set(wtag("gutter"), "0")
    if pg_start is not None:
        etree.SubElement(sp, wtag("pgNumType")).set(wtag("start"), str(pg_start))
    etree.SubElement(sp, wtag("cols")).set(wtag("space"), "425")
    dg = etree.SubElement(sp, wtag("docGrid"))
    dg.set(wtag("type"), "lines")
    dg.set(wtag("linePitch"), "312")
    return sp


def build_anchor_pic_para(rid, cx, cy, pos_y, docpr_id, sect_pr=None, rel_height="251658240"):
    p = etree.Element(wtag("p"))
    pPr = etree.SubElement(p, wtag("pPr"))
    sp = etree.SubElement(pPr, wtag("spacing"))
    sp.set(wtag("before"), "0")
    sp.set(wtag("after"), "0")
    sp.set(wtag("line"), "240")
    sp.set(wtag("lineRule"), "auto")
    ind = etree.SubElement(pPr, wtag("ind"))
    ind.set(wtag("left"), "0")
    ind.set(wtag("firstLine"), "0")
    etree.SubElement(pPr, wtag("jc")).set(wtag("val"), "center")
    if sect_pr is not None:
        pPr.append(sect_pr)

    r = etree.SubElement(p, wtag("r"))
    drw = etree.SubElement(r, wtag("drawing"))
    anc = etree.SubElement(drw, f"{{{WP}}}anchor", {
        "distT": "0", "distB": "0", "distL": "0", "distR": "0",
        "simplePos": "0", "relativeHeight": str(rel_height),
        "behindDoc": "1", "locked": "0", "layoutInCell": "1", "allowOverlap": "1",
    })
    etree.SubElement(anc, f"{{{WP}}}simplePos", x="0", y="0")
    ph = etree.SubElement(anc, f"{{{WP}}}positionH", relativeFrom="page")
    etree.SubElement(ph, f"{{{WP}}}posOffset").text = "0"
    pv = etree.SubElement(anc, f"{{{WP}}}positionV", relativeFrom="page")
    etree.SubElement(pv, f"{{{WP}}}posOffset").text = str(pos_y)
    etree.SubElement(anc, f"{{{WP}}}extent", cx=str(cx), cy=str(cy))
    etree.SubElement(anc, f"{{{WP}}}effectExtent", l="0", t="0", r="0", b="0")
    etree.SubElement(anc, f"{{{WP}}}wrapNone")
    etree.SubElement(anc, f"{{{WP}}}docPr", id=str(docpr_id), name="picture")
    cnv = etree.SubElement(anc, f"{{{WP}}}cNvGraphicFramePr")
    etree.SubElement(cnv, f"{{{A}}}graphicFrameLocks", noChangeAspect="1")
    gr = etree.SubElement(anc, f"{{{A}}}graphic")
    gd = etree.SubElement(gr, f"{{{A}}}graphicData", uri=PIC_URI)
    pic = etree.SubElement(gd, f"{{{PIC}}}pic")
    nv = etree.SubElement(pic, f"{{{PIC}}}nvPicPr")
    etree.SubElement(nv, f"{{{PIC}}}cNvPr", id=str(docpr_id + 1), name="picture")
    etree.SubElement(nv, f"{{{PIC}}}cNvPicPr")
    bf = etree.SubElement(pic, f"{{{PIC}}}blipFill", rotWithShape="1")
    etree.SubElement(bf, f"{{{A}}}blip").set(f"{{{R}}}embed", rid)
    etree.SubElement(etree.SubElement(bf, f"{{{A}}}stretch"), f"{{{A}}}fillRect")
    spPr = etree.SubElement(pic, f"{{{PIC}}}spPr")
    xfrm = etree.SubElement(spPr, f"{{{A}}}xfrm")
    etree.SubElement(xfrm, f"{{{A}}}off", x="0", y="0")
    etree.SubElement(xfrm, f"{{{A}}}ext", cx=str(cx), cy=str(cy))
    pg = etree.SubElement(spPr, f"{{{A}}}prstGeom", prst="rect")
    etree.SubElement(pg, f"{{{A}}}avLst")
    return p


def build_blank_sect_para(hdr_default="rIdHdrEmpty", hdr_even="rIdHdrEmpty",
                          ftr_default="rIdFtrEmpty", ftr_even="rIdFtrEmpty", is_first=False):
    p = etree.Element(wtag("p"))
    pPr = make_ppr(jc="left", line="20", line_rule="exact", first_chars=0, first_dxa=0)
    pPr.append(build_rpr("宋体", "Times New Roman", "2", bold=False))
    pPr.append(build_sect_pr(
        hdr_default=hdr_default, hdr_even=hdr_even,
        ftr_default=ftr_default, ftr_even=ftr_even,
        pg_start=None, is_first=is_first,
    ))
    p.append(pPr)
    return p


def embed_media_image(files, rels_root, ct_root, img_path, rid, media_name):
    with open(img_path, "rb") as f:
        data = f.read()
    files[f"word/media/{media_name}"] = data
    ext = os.path.splitext(media_name)[1].lstrip(".").lower() or "png"
    ctype_map = {"png": "image/png", "jpg": "image/jpeg", "jpeg": "image/jpeg"}
    ct_ns = ct_root.tag.split("}")[0][1:]
    has_def = any(
        etree.QName(x).localname == "Default" and (x.get("Extension") or "").lower() == ext
        for x in ct_root
    )
    if not has_def:
        d = etree.SubElement(ct_root, f"{{{ct_ns}}}Default")
        d.set("Extension", ext)
        d.set("ContentType", ctype_map.get(ext, "image/png"))
    rel_ns = rels_root.tag.split("}")[0][1:]
    for rel in list(rels_root):
        if rel.get("Id") == rid:
            rels_root.remove(rel)
    rel = etree.SubElement(rels_root, f"{{{rel_ns}}}Relationship")
    rel.set("Id", rid)
    rel.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image")
    rel.set("Target", f"media/{media_name}")


def estimate_toc_fanli_single_page(entries, fanli_items=0):
    n = len(entries)
    line_sp = 320 if n >= 12 else 360
    after_sp = 80 if n >= 12 else 120
    row_h = round(240 * (line_sp / 240.0) * 1.3)
    total = 864
    for title, _author, _ in entries:
        cjk_equiv = sum(1.0 if ord(c) > 127 else 0.55 for c in title)
        rows = 2 if cjk_equiv >= 26.5 else 1
        total += rows * row_h + after_sp
    if isinstance(fanli_items, int):
        has_fanli = fanli_items > 0
        fanli_rows = max(0, fanli_items * 2)
    else:
        has_fanli = bool(fanli_items)
        fanli_rows = sum(
            max(1, (len(ptext(p).strip()) + 33) // 34)
            for p in fanli_items[1:]
        ) if len(fanli_items) > 1 else 0
    if has_fanli:
        fanli_before = 240 if 9 <= n <= 16 else 360
        total += fanli_before + 368 + 120 + fanli_rows * 400
    return total <= 13650


def build_toc_block(entries, fanli_nodes=None, is_first_sect=True):
    out = []
    p_title = etree.Element(wtag("p"))
    p_title.append(make_ppr(jc="center", line="276", line_rule="auto",
                            first_chars=0, first_dxa=0, keep_next=True, before="0", after="240"))
    p_title[0].append(build_rpr("黑体", "黑体", "32", bold=False))
    r = etree.SubElement(p_title, wtag("r"))
    r.append(build_rpr("黑体", "黑体", "32", bold=False))
    etree.SubElement(r, wtag("t")).text = "目\u3000录"
    out.append(p_title)

    tabs = etree.Element(wtag("tabs"))
    tab = etree.SubElement(tabs, wtag("tab"))
    tab.set(wtag("val"), "right")
    tab.set(wtag("leader"), "dot")
    tab.set(wtag("pos"), str(PRINT_TWIPS))

    # Slightly tighter spacing when TOC has >= 12 items so 12-paper TOC+Fanli fits cleanly on 1 page
    after_sp = "80" if len(entries) >= 12 else "120"
    line_sp = "320" if len(entries) >= 12 else "360"

    for title, author, bm in entries:
        p = etree.Element(wtag("p"))
        p.append(make_ppr(jc="left", line=line_sp, line_rule="auto",
                          first_chars=0, first_dxa=0, keep_lines=True,
                          before="0", after=after_sp, tabs_el=tabs))
        hl = etree.SubElement(p, wtag("hyperlink"))
        hl.set(wtag("anchor"), bm)
        hl.set(wtag("history"), "1")

        rt = etree.SubElement(hl, wtag("r"))
        rt.append(build_rpr("宋体", "Times New Roman", "24", bold=False))
        etree.SubElement(rt, wtag("t")).text = title

        rtab = etree.SubElement(hl, wtag("r"))
        rtab.append(build_rpr("宋体", "Times New Roman", "24", bold=False))
        etree.SubElement(rtab, wtag("tab"))

        cjk_equiv = sum(1.0 if ord(c) > 127 else 0.55 for c in title)
        if 26.5 <= cjk_equiv < 34.5:
            rbr = etree.SubElement(hl, wtag("r"))
            rbr.append(build_rpr("宋体", "Times New Roman", "24", bold=False))
            etree.SubElement(rbr, wtag("br"))
            rtab2 = etree.SubElement(hl, wtag("r"))
            rtab2.append(build_rpr("宋体", "Times New Roman", "24", bold=False))
            etree.SubElement(rtab2, wtag("tab"))

        ra = etree.SubElement(hl, wtag("r"))
        ra.append(build_rpr("宋体", "Times New Roman", "24", bold=False))
        ta = etree.SubElement(ra, wtag("t"))
        ta.set(f"{{{XML}}}space", "preserve")
        ta.text = f" {author} "

        for kind, val in (("begin", None), ("instr", f" PAGEREF {bm} \\h "), ("separate", None), ("txt", "1"), ("end", None)):
            rf = etree.SubElement(hl, wtag("r"))
            rf.append(build_rpr("宋体", "Times New Roman", "24", bold=False))
            if kind in ("begin", "separate", "end"):
                etree.SubElement(rf, wtag("fldChar")).set(wtag("fldCharType"), kind)
            elif kind == "instr":
                it = etree.SubElement(rf, wtag("instrText"))
                it.set(f"{{{XML}}}space", "preserve")
                it.text = val
            else:
                etree.SubElement(rf, wtag("t")).text = val
        out.append(p)

    if fanli_nodes:
        out.extend(fanli_nodes)

    out.append(build_blank_sect_para(is_first=is_first_sect))
    return out


def build_header_xml(text):
    xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f"<w:hdr {NS_HDR_FTR}>"
        "<w:p><w:pPr>"
        '<w:pBdr><w:bottom w:val="single" w:sz="4" w:space="1" w:color="auto"/></w:pBdr>'
        '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>'
        '<w:ind w:firstLine="0" w:firstLineChars="0" w:left="0" w:right="0"/>'
        '<w:jc w:val="center"/>'
        "</w:pPr><w:r>"
        '<w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="宋体" w:hAnsi="Times New Roman" w:cs="Times New Roman" w:hint="eastAsia"/>'
        '<w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr>'
        f"<w:t>{text}</w:t>"
        "</w:r></w:p></w:hdr>"
    )
    return xml.encode("utf-8")


def build_empty_hdr_ftr_xml(tag):
    bdr_side = "bottom" if tag == "hdr" else "top"
    xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f"<w:{tag} {NS_HDR_FTR}>"
        '<w:p><w:pPr>'
        f'<w:pBdr><w:{bdr_side} w:val="none" w:color="auto" w:sz="0" w:space="0"/></w:pBdr>'
        '<w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/>'
        '<w:ind w:firstLine="0" w:firstLineChars="0" w:left="0" w:right="0"/></w:pPr></w:p>'
        f"</w:{tag}>"
    )
    return xml.encode("utf-8")


def build_footer_xml():
    rpr = '<w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="宋体" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr>'
    xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f"<w:ftr {NS_HDR_FTR}>"
        "<w:p><w:pPr>"
        '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>'
        '<w:ind w:firstLine="0" w:firstLineChars="0" w:left="0" w:right="0"/>'
        '<w:jc w:val="center"/>'
        "</w:pPr>"
        f'<w:r>{rpr}<w:fldChar w:fldCharType="begin"/></w:r>'
        f'<w:r>{rpr}<w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
        f'<w:r>{rpr}<w:fldChar w:fldCharType="separate"/></w:r>'
        f'<w:r>{rpr}<w:t>1</w:t></w:r>'
        f'<w:r>{rpr}<w:fldChar w:fldCharType="end"/></w:r>'
        "</w:p></w:ftr>"
    )
    return xml.encode("utf-8")


def clean_author_for_toc(author_lines):
    """Extract personal name cleanly from 1-2 author lines (stripping university/affiliation and spaces)."""
    joined = " ".join(author_lines).strip()
    candidates = [ln for ln in author_lines if not re.match(r"^[（(].*[）)]$", ln.strip())]
    if not candidates:
        candidates = author_lines
    non_unit = [ln for ln in candidates if not RE_UNIT_HINT.search(ln)]
    raw = non_unit[-1] if non_unit else candidates[-1]
    raw = re.sub(r"[（(][^）)]*[）)]", "", raw).strip()
    tokens = raw.split()
    if len(tokens) > 1:
        if all(len(x) == 1 for x in tokens) and 2 <= len(tokens) <= 4:
            return "".join(tokens)
        # Handle trailing single-char separated name after unit, e.g. '兰州大学 蔡 嘉 樂'
        for split_i in range(len(tokens)):
            if RE_UNIT_HINT.search(tokens[split_i]):
                tail = tokens[split_i + 1 :]
                if tail and all(len(x) == 1 for x in tail):
                    return "".join(tail)
        for tok in reversed(tokens):
            if not RE_UNIT_HINT.search(tok):
                return tok
    # Single token possibly fused like '深圳大学赵紫涵'
    stripped = re.sub(r"^.*?(?:大学|学院|学校|研究院|研究所|研究中心|历史文化学院|历史学院|历史系|历史学系|文学院|学系|书院|博物馆|图书馆)", "", raw).strip()
    return re.sub(r"\s+", "", stripped or raw or joined)


def merge_title_subtitle(title_txt, sub_txt):
    if not sub_txt:
        return title_txt
    if sub_txt.startswith(("——", "（", "的", "与", "和", "及", "《")) or title_txt.endswith(("：", ":", "的")):
        return title_txt + sub_txt
    return title_txt + " " + sub_txt


def match_paper_override(title_txt, overrides):
    for item in overrides.get("papers", []):
        key = item.get("match", "")
        if key and key in title_txt:
            return item
    return {}


def classify_body_paragraphs(body, num_role_map, overrides=None):
    overrides = overrides or {}
    children = list(body)
    sect_idx = 0
    roles = []
    in_refs_map = {}
    seen_title_in_sect = {}
    after_title_state = {}
    in_paper_toc_map = {}
    prev_was_caption_or_note = False
    sect_meta = {}  # s -> {'title': str, 'subtitle': str, 'authors': [str], 'override': dict}

    # Pre-scan paragraphs by section to help lookahead
    for i, ch in enumerate(children):
        tag = etree.QName(ch).localname
        if tag == "tbl":
            roles.append(("tbl", sect_idx))
            prev_was_caption_or_note = False
            continue
        if tag == "sectPr":
            roles.append(("body_sectPr", sect_idx))
            continue
        if tag != "p":
            roles.append(("other", sect_idx))
            continue

        t = ptext(ch).strip()
        pPr = ch.find(wtag("pPr"))
        has_sect = pPr is not None and pPr.find(wtag("sectPr")) is not None
        numPr = pPr.find(wtag("numPr")) if pPr is not None else None
        nid = numPr.find(wtag("numId")).get(wtag("val")) if (numPr is not None and numPr.find(wtag("numId")) is not None) else None
        n_role = num_role_map.get(nid)
        has_draw = ch.find(f".//{wtag('drawing')}") is not None
        has_math = ch.find(f".//{{{M}}}oMath") is not None or ch.find(f".//{{{M}}}oMathPara") is not None

        role = "body"
        s = sect_idx

        if has_sect and not t and not has_draw and not has_math:
            role = "sect_carrier"
            prev_was_caption_or_note = False
        elif s == 0:
            role = "fanli_title" if t == "凡例" else "fanli_item"
            prev_was_caption_or_note = False
        elif s not in seen_title_in_sect:
            seen_title_in_sect[s] = i
            after_title_state[s] = "after_title"
            role = "paper_title"
            ov = match_paper_override(t, overrides)
            sect_meta[s] = {"title": t, "subtitle": "", "authors": [], "override": ov}
            prev_was_caption_or_note = False
        else:
            st = after_title_state.get(s, "done")
            meta = sect_meta[s]
            ov = meta["override"]

            if st == "after_title" and (
                t.startswith(("——", "—"))
                or (t.startswith("（") and t.endswith("）") and not RE_UNIT_HINT.search(t))
                or t == "的多重互动研究"
                or (meta["title"].endswith(("：", ":", "的")) and len(t) <= 45 and not RE_ABSTRACT.match(t) and not RE_UNIT_HINT.search(t))
            ):
                role = "paper_subtitle"
                meta["subtitle"] = t
                prev_was_caption_or_note = False
            else:
                if st == "after_title":
                    after_title_state[s] = "author_zone"
                    st = "author_zone"
                if st == "author_zone" and not RE_ABSTRACT.match(t) and len(t) <= 45 and not RE_H1_NUM.match(t) and not RE_H1_WORD.match(t):
                    role = "author"
                    meta["authors"].append(t)
                    prev_was_caption_or_note = False
                elif st == "author_zone" and RE_META_EXACT.match(t) and re.match(r"^(?:摘|【摘|内容提要|提)", t):
                    after_title_state[s] = "need_standalone_abs_body"
                    role = "abstract"
                    prev_was_caption_or_note = False
                elif st == "need_standalone_abs_body" and not RE_ABSTRACT.match(t):
                    after_title_state[s] = "done"
                    role = "abstract"
                    prev_was_caption_or_note = False
                else:
                    after_title_state[s] = "done"
                    if t in set(ov.get("body", [])):
                        role = "body"
                        prev_was_caption_or_note = False
                    elif t in set(ov.get("h1", [])):
                        role = "h1"
                        prev_was_caption_or_note = False
                    elif t in set(ov.get("h2", [])):
                        role = "h2"
                        prev_was_caption_or_note = False
                    elif t in set(ov.get("h3", [])):
                        role = "h3"
                        prev_was_caption_or_note = False
                    elif t in set(ov.get("h4", [])):
                        role = "h4"
                        prev_was_caption_or_note = False
                    elif t in set(ov.get("caption", [])):
                        role = "caption"
                        prev_was_caption_or_note = True
                    elif t in set(ov.get("abstract", [])):
                        role = "abstract"
                        prev_was_caption_or_note = False
                    elif t in set(ov.get("en_center", [])):
                        role = "author"
                        prev_was_caption_or_note = False
                    elif RE_ABSTRACT.match(t):
                        role = "abstract"
                        if RE_META_EXACT.match(t) and re.match(r"^(?:摘|【摘|内容提要|提)", t):
                            after_title_state[s] = "need_standalone_abs_body"
                        prev_was_caption_or_note = False
                    elif RE_EN_META.match(t):
                        role = "en_abstract"
                        prev_was_caption_or_note = False
                    elif re.match(r"^目[\s\u3000]*录$", t) and len(t) <= 6:
                        in_paper_toc_map[s] = True
                        role = "en_or_toc_line"
                        prev_was_caption_or_note = False
                    elif in_paper_toc_map.get(s) and len(t) <= 55 and re.search(r"\d+$", t):
                        role = "en_or_toc_line"
                        prev_was_caption_or_note = False
                    else:
                        in_paper_toc_map[s] = False
                        if has_math and not t:
                            role = "math_block"
                            prev_was_caption_or_note = False
                        elif has_draw and not t:
                            role = "image"
                            prev_was_caption_or_note = False
                        elif RE_CAPTION.match(t) and len(t) <= 75 and not re.search(r"(主要刻画|是清代|可以发现|对比可知|如图所示|[。？！；]$)", t):
                            role = "caption"
                            prev_was_caption_or_note = True
                        elif RE_TBL_UNIT.match(t) and len(t) <= 55:
                            role = "tbl_unit"
                            prev_was_caption_or_note = True
                        elif RE_FIG_NOTE.match(t) and len(t) <= 320:
                            role = "fig_note"
                            prev_was_caption_or_note = True
                        elif prev_was_caption_or_note and RE_FIG_LEGEND.match(t):
                            role = "fig_legend"
                            prev_was_caption_or_note = True
                        elif t == "参考文献":
                            in_refs_map[s] = True
                            role = "h1"
                            prev_was_caption_or_note = False
                        elif in_refs_map.get(s):
                            if RE_H1_WORD.match(t):
                                in_refs_map[s] = False
                                role = "h1"
                            else:
                                role = "h4_refcat" if (RE_H1_NUM.match(t) and len(t) < 30) else "ref_item"
                            prev_was_caption_or_note = False
                        elif n_role == "h1" or RE_H1_WORD.match(t):
                            role = "h1"
                            prev_was_caption_or_note = False
                        elif n_role == "h2" or t == "余论":
                            role = "h2"
                            prev_was_caption_or_note = False
                        elif n_role == "h3":
                            role = "h3"
                            prev_was_caption_or_note = False
                        elif n_role == "h4":
                            role = "h4"
                            prev_was_caption_or_note = False
                        elif n_role == "body":
                            role = "body"
                            prev_was_caption_or_note = False
                        elif RE_H1_NUM.match(t) and len(t) < 48 and not t.endswith(("。", "。”", "；", "；”", "：", "：”", "？", "！")):
                            role = "h1"
                            prev_was_caption_or_note = False
                        elif RE_H1_SPACE.match(t) and len(t) < 35 and "，" not in t and not t.endswith(("。", "。”", "；", "；”", "：", "：”", "？", "！")):
                            role = "h1"
                            prev_was_caption_or_note = False
                        elif RE_H2.match(t) and len(t) < 48 and not t.endswith(("。", "。”", "；", "；”", "：", "：”", "？", "！")):
                            role = "h2"
                            prev_was_caption_or_note = False
                        elif RE_H2_MIXED.match(t) and 6 <= len(t) < 48 and not t.endswith(("。", "。”", "；", "；”", "：", "：”", "？", "！")):
                            role = "h2"
                            prev_was_caption_or_note = False
                        elif RE_H3.match(t) and len(t) < 38 and "，" not in t and not t.endswith(("。", "。”", "；", "；”", "：", "：”", "？", "！")):
                            role = "h3"
                            prev_was_caption_or_note = False
                        elif RE_H4.match(t) and len(t) < 38 and not t.endswith(("。", "。”", "；", "；”", "：", "：”", "？", "！")):
                            role = "h4"
                            prev_was_caption_or_note = False
                        elif (
                            not has_sect and not has_draw and not has_math
                            and t and not re.search(r"[\u4e00-\u9fff]", t) and re.search(r"[A-Za-z]{3,}", t)
                            and i + 1 < len(children) and children[i + 1].tag == wtag("p")
                            and RE_EN_META.match(ptext(children[i + 1]).strip())
                        ):
                            role = "en_title"
                            prev_was_caption_or_note = False
                        else:
                            role = "body"
                            prev_was_caption_or_note = False

        roles.append((role, s))
        if has_sect:
            sect_idx += 1

    return roles, sect_meta


def format_volume(src, out, odd_header, even_header=DEFAULT_EVEN_HEADER,
                  body_sz="24", line_twips="400", overrides_path=None,
                  cover_image=None, back_image=None, front_pad_blank="auto"):
    overrides = {}
    if overrides_path and os.path.exists(overrides_path):
        with open(overrides_path, "r", encoding="utf-8") as f:
            overrides = json.load(f)

    body_indent = "480" if int(body_sz) >= 24 else "420"

    with zipfile.ZipFile(src, "r") as zin:
        files = {n: zin.read(n) for n in zin.namelist()}

    doc_root = etree.fromstring(files["word/document.xml"])
    num_root = etree.fromstring(files["word/numbering.xml"]) if "word/numbering.xml" in files else None
    fn_root = etree.fromstring(files["word/footnotes.xml"]) if "word/footnotes.xml" in files else None
    styles_root = etree.fromstring(files["word/styles.xml"])
    settings_root = etree.fromstring(files["word/settings.xml"])
    rels_root = etree.fromstring(files["word/_rels/document.xml.rels"])
    ct_root = etree.fromstring(files["[Content_Types].xml"])

    body = doc_root.find(wtag("body"))

    hl_cleaned, pua_cleaned = clean_hyperlinks_and_pua(body)
    init_fn_root = etree.fromstring(files["word/footnotes.xml"]) if "word/footnotes.xml" in files else None
    seq_frozen, ref_frozen = freeze_static_fields(body, valid_bookmarks=_collect_bookmarks(doc_root, init_fn_root))
    float_fixed = normalize_floating_figures(body)

    removed_empty = 0
    for ch in list(body):
        if ch.tag == wtag("p") and is_empty_nonessential_p(ch):
            body.remove(ch)
            removed_empty += 1

    style_maps = build_style_font_and_ind_maps(styles_root)
    num_role_map = detect_and_fix_numbering(body, num_root, body_sz=body_sz, style_maps=style_maps)
    print("Detected num_role_map:", num_role_map)

    style_borders = collect_table_style_borders(styles_root)
    scaled_imgs = scale_drawings(body)
    children = list(body)
    roles, sect_meta = classify_body_paragraphs(body, num_role_map, overrides=overrides)

    # Ensure Word tables whose caption was mistakenly placed directly below the table follow "表题居上"
    tbl_cap_swapped = 0
    for idx_sw in range(len(children) - 1):
        if (
            roles[idx_sw][0] == "tbl"
            and roles[idx_sw + 1][0] == "caption"
            and (idx_sw == 0 or roles[idx_sw - 1][0] != "caption")
        ):
            tbl_el = children[idx_sw]
            cap_el = children[idx_sw + 1]
            cap_t = ptext(cap_el).strip()
            cap_ppr = cap_el.find(wtag("pPr"))
            cap_has_sect = cap_ppr is not None and cap_ppr.find(wtag("sectPr")) is not None
            if (
                not cap_has_sect
                and re.match(r"^(?:附?表(?:格)?\s*\d+|表[一二三四五六七八九十])", cap_t)
                and len(tbl_el.findall(f".//{wtag('footnoteReference')}")) == 0
            ):
                pos_tbl = list(body).index(tbl_el)
                body.remove(cap_el)
                body.insert(pos_tbl, cap_el)
                children[idx_sw], children[idx_sw + 1] = cap_el, tbl_el
                roles[idx_sw], roles[idx_sw + 1] = roles[idx_sw + 1], roles[idx_sw]
                tbl_cap_swapped += 1

    role_counts = {}
    for r, _ in roles:
        role_counts[r] = role_counts.get(r, 0) + 1
    print("Role counts:", dict(sorted(role_counts.items())))
    for ch, (role, s) in zip(children, roles):
        if role not in ("body", "ref_item", "sect_carrier", "tbl"):
            print(f"  [s={s:2d} {role:14s}] {ptext(ch).strip()[:65]}")

    existing_bm_ids = [
        int(b.get(wtag("id")))
        for b in body.iter(wtag("bookmarkStart"))
        if (b.get(wtag("id")) or "").isdigit()
    ]
    docpr_ids = [
        int(d.get("id"))
        for d in body.iter(f"{{{WP}}}docPr")
        if (d.get("id") or "").isdigit()
    ]
    max_docpr_id = max(docpr_ids or [0])
    fanli_nodes = []
    s0_nodes_to_remove = []
    bm_id_counter = max(existing_bm_ids or [0]) + 100
    toc_entries = []
    tbl_counter = 0
    kaiti_whole = 0
    kaiti_inline = 0

    for idx, (ch, (role, s)) in enumerate(zip(children, roles)):
        prev_role = roles[idx - 1][0] if idx > 0 else None
        next_role = roles[idx + 1][0] if idx + 1 < len(roles) else None

        if role == "tbl":
            format_table(ch, style_borders=style_borders)
            tbl_counter += 1
            continue
        if role == "body_sectPr" or ch.tag != wtag("p"):
            continue

        if role == "sect_carrier":
            if s == 0:
                s0_nodes_to_remove.append(ch)
                continue
            new_sp = build_sect_pr(
                hdr_default="rIdHdrOdd", hdr_even="rIdHdrEven",
                ftr_default="rIdFtrForum", ftr_even="rIdFtrForum",
                pg_start=(1 if s == 1 else None), is_first=False,
            )
            pPr = make_ppr(jc="left", line="20", line_rule="exact", first_chars=0, first_dxa=0, sect_pr=new_sp)
            pPr.insert(-1, build_rpr("宋体", "Times New Roman", "2", bold=False))
            for child in list(ch):
                ch.remove(child)
            ch.append(pPr)
            continue

        if role == "fanli_title":
            restyle_para(ch, "黑体", "黑体", "32", jc="center", line="276", line_rule="auto",
                         first_chars=0, first_dxa=0, bold_mode="off", keep_next=True)
            cp = ch.find(wtag("pPr"))
            csp = cp.find(wtag("sectPr")) if cp is not None else None
            if csp is not None:
                cp.remove(csp)
            fanli_nodes.append(ch)
            s0_nodes_to_remove.append(ch)
            continue
        elif role == "fanli_item":
            restyle_para(ch, "宋体", "Times New Roman", body_sz, jc="left", line=line_twips, line_rule="exact",
                         first_chars=0, first_dxa=0, bold_mode="off", strip_leading_ws=True, fn_sz=body_sz)
            cp = ch.find(wtag("pPr"))
            csp = cp.find(wtag("sectPr")) if cp is not None else None
            if csp is not None:
                cp.remove(csp)
            fanli_nodes.append(ch)
            s0_nodes_to_remove.append(ch)
            continue
        elif role == "paper_title":
            restyle_para(ch, "黑体", "黑体", "32", jc="center", line="276", line_rule="auto",
                         first_chars=0, first_dxa=0, bold_mode="off", keep_next=True, keep_lines=True, outline_lvl="0")
            bm = f"_Paper{s}"
            bs, be = build_bookmark_pair(bm_id_counter, bm)
            bm_id_counter += 1
            pPr = ch.find(wtag("pPr"))
            insert_pos = (list(ch).index(pPr) + 1) if pPr is not None else 0
            ch.insert(insert_pos, bs)
            ch.append(be)

            meta = sect_meta[s]
            ov = meta["override"]
            full_title = ov.get("toc_title") or merge_title_subtitle(meta["title"], meta["subtitle"])
            author = ov.get("toc_author") or clean_author_for_toc(meta["authors"])
            toc_entries.append((full_title, author, bm))
        elif role == "paper_subtitle":
            restyle_para(ch, "黑体", "黑体", "32", jc="center", line="276", line_rule="auto",
                         first_chars=0, first_dxa=0, bold_mode="off", keep_next=True, keep_lines=True)
        elif role == "author":
            restyle_para(ch, "宋体", "Times New Roman", "24", jc="center", line=line_twips, line_rule="exact",
                         first_chars=0, first_dxa=0, bold_mode="off", keep_next=True, keep_lines=True, strip_leading_ws=True)
        elif role == "abstract":
            restyle_para(ch, "楷体", "Times New Roman", body_sz, jc="both", line=line_twips, line_rule="exact",
                         first_chars=0, first_dxa=0, bold_mode="off", strip_leading_ws=True, fn_sz=body_sz)
        elif role == "en_title":
            restyle_para(ch, "宋体", "Times New Roman", body_sz, jc="left", line=line_twips, line_rule="exact",
                         first_chars=0, first_dxa=0, bold_mode="off", keep_next=True, keep_lines=True, strip_leading_ws=True)
        elif role == "en_abstract":
            en_jc = "left" if re.match(r"^Key\s*words?\s*[:：]", ptext(ch).strip(), re.I) else "both"
            restyle_para(ch, "宋体", "Times New Roman", body_sz, jc=en_jc, line=line_twips, line_rule="exact",
                         first_chars=0, first_dxa=0, bold_mode="off", strip_leading_ws=True, fn_sz=body_sz)
        elif role == "en_or_toc_line":
            restyle_para(ch, "宋体", "Times New Roman", body_sz, jc="left", line=line_twips, line_rule="exact",
                         first_chars=0, first_dxa=0, bold_mode="off", strip_leading_ws=True)
        elif role == "h1":
            restyle_para(ch, "黑体", "黑体", "32", jc="left", line="276", line_rule="auto",
                         first_chars=200, first_dxa=640, bold_mode="off", keep_next=True, keep_lines=True, strip_leading_ws=True)
        elif role == "h2":
            restyle_para(ch, "黑体", "黑体", "30", jc="left", line="276", line_rule="auto",
                         first_chars=200, first_dxa=600, bold_mode="off", keep_next=True, keep_lines=True, strip_leading_ws=True)
        elif role == "h3":
            restyle_para(ch, "黑体", "黑体", "28", jc="left", line="276", line_rule="auto",
                         first_chars=200, first_dxa=560, bold_mode="off", keep_next=True, keep_lines=True, strip_leading_ws=True)
        elif role in ("h4", "h4_refcat"):
            restyle_para(ch, "宋体", "Times New Roman", "24", jc="left", line=line_twips, line_rule="exact",
                         first_chars=200, first_dxa=480, bold_mode="on", keep_next=True, keep_lines=True, strip_leading_ws=True)
        elif role == "image":
            # Strip pure-whitespace direct <w:r> runs around images so centered figures are not pushed off-center
            for dr in list(ch.findall(wtag("r"))):
                if (
                    dr.find(wtag("drawing")) is None
                    and dr.find(wtag("pict")) is None
                    and dr.find(wtag("object")) is None
                    and dr.find(wtag("fldChar")) is None
                    and dr.find(wtag("br")) is None
                    and dr.find(wtag("footnoteReference")) is None
                    and not "".join(x.text or "" for x in dr.findall(wtag("t"))).strip()
                ):
                    ch.remove(dr)
            kn = next_role in ("caption", "fig_note", "fig_legend")
            restyle_para(ch, "宋体", "Times New Roman", body_sz, jc="center", line="240", line_rule="auto",
                         first_chars=0, first_dxa=0, bold_mode="off", keep_next=kn, keep_lines=True)
        elif role == "math_block":
            restyle_para(ch, "宋体", "Times New Roman", body_sz, jc="center", line="240", line_rule="auto",
                         first_chars=0, first_dxa=0, bold_mode="off")
        elif role == "caption":
            kn = (
                next_role in ("fig_note", "fig_legend")
                if prev_role == "image"
                else next_role in ("tbl", "tbl_unit", "image", "fig_note", "fig_legend")
            )
            restyle_para(ch, "宋体", "Times New Roman", "24", jc="center", line="276", line_rule="auto",
                         first_chars=0, first_dxa=0, bold_mode="off", keep_next=kn, keep_lines=True, strip_leading_ws=True, fn_sz="18")
        elif role == "tbl_unit":
            restyle_para(ch, "宋体", "Times New Roman", "18", jc="right", line="240", line_rule="auto",
                         first_chars=0, first_dxa=0, bold_mode="off", keep_next=(next_role == "tbl"), keep_lines=True, strip_leading_ws=True, fn_sz="18")
        elif role == "fig_note":
            t_len = len(ptext(ch).strip())
            jc_n = "center" if t_len <= 48 else "both"
            kn = next_role == "fig_legend"
            restyle_para(ch, "宋体", "Times New Roman", "18", jc=jc_n, line="240", line_rule="auto",
                         first_chars=0, first_dxa=0, bold_mode="off", keep_next=kn, keep_lines=True, strip_leading_ws=True, fn_sz="18")
        elif role == "fig_legend":
            kn = next_role == "fig_legend"
            restyle_para(ch, "宋体", "Times New Roman", "18", jc="both", line="240", line_rule="auto",
                         first_chars=0, first_dxa=0, bold_mode="off", keep_next=kn, strip_leading_ws=True, fn_sz="18")
        else:
            has_inline_gfx = ch.find(f".//{wtag('drawing')}") is not None or ch.find(f".//{wtag('pict')}") is not None
            if has_tall_math(ch):
                lr, ln = "auto", "276"
            elif has_inline_gfx:
                lr, ln = "atLeast", line_twips
            else:
                lr, ln = "exact", line_twips
            is_quote = (role == "body")
            k_res = restyle_para(
                ch, "宋体", "Times New Roman", body_sz, jc="both", line=ln, line_rule=lr,
                first_chars=200, first_dxa=int(body_indent), bold_mode="off",
                strip_leading_ws=True, fn_sz=body_sz,
                preserve_kaiti=is_quote, style_maps=style_maps, blockquote_indent=int(body_indent),
            )
            if k_res == "whole":
                kaiti_whole += 1
            elif k_res == "inline":
                kaiti_inline += 1

        # Ensure even non-empty paragraphs carrying <w:sectPr> (e.g. Fanli OrderNote) get clean section headers/footers
        cur_pPr = ch.find(wtag("pPr"))
        cur_sp = cur_pPr.find(wtag("sectPr")) if cur_pPr is not None else None
        if cur_sp is not None:
            cur_pPr.remove(cur_sp)
            if s == 0:
                cur_pPr.append(build_sect_pr(
                    hdr_default="rIdHdrEmpty", hdr_even="rIdHdrEmpty",
                    ftr_default="rIdFtrEmpty", ftr_even="rIdFtrEmpty",
                    pg_start=None, is_first=False,
                ))
            else:
                cur_pPr.append(build_sect_pr(
                    hdr_default="rIdHdrOdd", hdr_even="rIdHdrEven",
                    ftr_default="rIdFtrForum", ftr_even="rIdFtrForum",
                    pg_start=(1 if s == 1 else None), is_first=False,
                ))

    for s0_node in s0_nodes_to_remove:
        if s0_node.getparent() is body:
            body.remove(s0_node)

    if fanli_nodes and ptext(fanli_nodes[0]).strip() == "凡例":
        fanli_before = "240" if 9 <= len(toc_entries) <= 16 else "360"
        fn_ppr = fanli_nodes[0].find(wtag("pPr"))
        fn_sp = fn_ppr.find(wtag("spacing")) if fn_ppr is not None else None
        if fn_sp is not None:
            fn_sp.set(wtag("before"), fanli_before)
            fn_sp.set(wtag("after"), "120")

    old_end_sp = body.find(wtag("sectPr"))
    if old_end_sp is not None:
        body.remove(old_end_sp)

    last_pg_start = 1 if len(toc_entries) <= 1 else None
    last_paper_sp = build_sect_pr(
        hdr_default="rIdHdrOdd", hdr_even="rIdHdrEven",
        ftr_default="rIdFtrForum", ftr_even="rIdFtrForum",
        pg_start=last_pg_start, is_first=False,
    )
    if back_image:
        if len(body) > 0 and body[-1].tag == wtag("p"):
            lp_ppr = body[-1].find(wtag("pPr"))
            if lp_ppr is None:
                lp_ppr = etree.Element(wtag("pPr"))
                body[-1].insert(0, lp_ppr)
            old_lp_sp = lp_ppr.find(wtag("sectPr"))
            if old_lp_sp is not None:
                lp_ppr.remove(old_lp_sp)
            lp_ppr.append(last_paper_sp)
        else:
            p_last = etree.Element(wtag("p"))
            p_last_ppr = make_ppr(jc="left", line="20", line_rule="exact", first_chars=0, first_dxa=0, sect_pr=last_paper_sp)
            p_last_ppr.insert(-1, build_rpr("宋体", "Times New Roman", "2", bold=False))
            p_last.append(p_last_ppr)
            body.append(p_last)
        body.append(build_anchor_pic_para(
            "rIdBackImg", 7560310, 10810580, -59225, max_docpr_id + 2, sect_pr=None,
        ))
        body.append(build_sect_pr(
            hdr_default="rIdHdrEmpty", hdr_even="rIdHdrEmpty", hdr_first="rIdHdrEmpty",
            ftr_default="rIdFtrEmpty", ftr_even="rIdFtrEmpty", ftr_first="rIdFtrEmpty",
            pg_start=None, is_first=False, pg_mar=("0", "0", "0", "0"),
        ))
    else:
        body.append(last_paper_sp)

    if front_pad_blank == "on":
        add_duplex_blank = True
    elif front_pad_blank == "off":
        add_duplex_blank = False
    else:
        add_duplex_blank = estimate_toc_fanli_single_page(toc_entries, fanli_nodes)

    front_nodes = []
    if cover_image:
        cov_sp = build_sect_pr(
            hdr_default="rIdHdrEmpty", hdr_even="rIdHdrEmpty", hdr_first="rIdHdrEmpty",
            ftr_default="rIdFtrEmpty", ftr_even="rIdFtrEmpty", ftr_first="rIdFtrEmpty",
            pg_start=None, is_first=True, pg_mar=("0", "0", "0", "0"),
        )
        front_nodes.append(build_anchor_pic_para(
            "rIdCoverImg", 7560310, 10797504, -52687, max_docpr_id + 10, sect_pr=cov_sp,
        ))
        front_nodes.append(build_blank_sect_para(is_first=False))
    front_nodes.extend(build_toc_block(
        toc_entries, fanli_nodes=fanli_nodes, is_first_sect=(not bool(cover_image)),
    ))
    if add_duplex_blank and (cover_image or front_pad_blank == "on"):
        front_nodes.append(build_blank_sect_para(is_first=False))

    for idx_t, node in enumerate(front_nodes):
        body.insert(idx_t, node)

    _hl_fn, _pua_fn = clean_hyperlinks_and_pua(fn_root)
    hl_cleaned += _hl_fn
    pua_cleaned += _pua_fn
    surviving_bms = _collect_bookmarks(doc_root, fn_root)
    _sq_b, _rf_b = freeze_static_fields(body, valid_bookmarks=surviving_bms)
    _sq_fn, _rf_fn = freeze_static_fields(fn_root, valid_bookmarks=surviving_bms)
    seq_frozen += _sq_b + _sq_fn
    ref_frozen += _rf_b + _rf_fn

    lead_fixed, page_fixed = fix_footnotes(fn_root)

    for rel in list(rels_root):
        tp = rel.get("Type") or ""
        if tp.endswith("/header") or tp.endswith("/footer"):
            rels_root.remove(rel)
    rel_ns = rels_root.tag.split("}")[0][1:]
    for rid, rtype, target in (
        ("rIdHdrOdd", "header", "header_odd.xml"),
        ("rIdHdrEven", "header", "header_even.xml"),
        ("rIdHdrEmpty", "header", "header_empty.xml"),
        ("rIdFtrForum", "footer", "footer_forum.xml"),
        ("rIdFtrEmpty", "footer", "footer_empty.xml"),
    ):
        el = etree.SubElement(rels_root, f"{{{rel_ns}}}Relationship")
        el.set("Id", rid)
        el.set("Type", f"http://schemas.openxmlformats.org/officeDocument/2006/relationships/{rtype}")
        el.set("Target", target)

    for k in list(files):
        if re.match(r"^word/(header|footer)\d*\.xml$", k):
            del files[k]
    files["word/header_odd.xml"] = build_header_xml(odd_header)
    files["word/header_even.xml"] = build_header_xml(even_header)
    files["word/header_empty.xml"] = build_empty_hdr_ftr_xml("hdr")
    files["word/footer_forum.xml"] = build_footer_xml()
    files["word/footer_empty.xml"] = build_empty_hdr_ftr_xml("ftr")

    ct_ns = ct_root.tag.split("}")[0][1:]
    for ov in list(ct_root):
        if re.match(r"^/word/(header|footer).+\.xml$", ov.get("PartName") or ""):
            ct_root.remove(ov)
    for pn, ctype in (
        ("/word/header_odd.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"),
        ("/word/header_even.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"),
        ("/word/header_empty.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"),
        ("/word/footer_forum.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"),
        ("/word/footer_empty.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"),
    ):
        ov = etree.SubElement(ct_root, f"{{{ct_ns}}}Override")
        ov.set("PartName", pn)
        ov.set("ContentType", ctype)

    if cover_image:
        cov_ext = os.path.splitext(cover_image)[1].lower() or ".png"
        embed_media_image(files, rels_root, ct_root, cover_image, "rIdCoverImg", f"cover_forum{cov_ext}")
    if back_image:
        back_ext = os.path.splitext(back_image)[1].lower() or ".png"
        embed_media_image(files, rels_root, ct_root, back_image, "rIdBackImg", f"back_forum{back_ext}")

    dd = styles_root.find(wtag("docDefaults"))
    if dd is None:
        dd = etree.Element(wtag("docDefaults"))
        styles_root.insert(0, dd)
    rpd = dd.find(wtag("rPrDefault"))
    if rpd is None:
        rpd = etree.SubElement(dd, wtag("rPrDefault"))
    if rpd.find(wtag("rPr")) is not None:
        rpd.remove(rpd.find(wtag("rPr")))
    rpr_new = build_rpr("宋体", "Times New Roman", body_sz, bold=False, hint_ea=False)
    lang = etree.SubElement(rpr_new, wtag("lang"))
    lang.set(wtag("val"), "en-US")
    lang.set(wtag("eastAsia"), "zh-CN")
    rpd.append(rpr_new)
    ppd = dd.find(wtag("pPrDefault"))
    if ppd is None:
        ppd = etree.SubElement(dd, wtag("pPrDefault"))
    if ppd.find(wtag("pPr")) is not None:
        ppd.remove(ppd.find(wtag("pPr")))
    ppd.append(make_ppr(jc="both", line=line_twips, line_rule="exact",
                        first_chars=200, first_dxa=int(body_indent)))

    strip_children(settings_root, {"evenAndOddHeaders", "updateFields", "footnotePr"})
    dts = settings_root.find(wtag("defaultTabStop"))
    ins_at = (list(settings_root).index(dts) + 1) if dts is not None else 0
    settings_root.insert(ins_at, etree.Element(wtag("evenAndOddHeaders")))
    fn_pr = etree.Element(wtag("footnotePr"))
    etree.SubElement(fn_pr, wtag("numFmt")).set(wtag("val"), "decimalEnclosedCircleChinese")
    etree.SubElement(fn_pr, wtag("numRestart")).set(wtag("val"), "eachPage")
    for fid in ("-1", "0"):
        etree.SubElement(fn_pr, wtag("footnote")).set(wtag("id"), fid)
    settings_root.append(fn_pr)
    etree.SubElement(settings_root, wtag("updateFields")).set(wtag("val"), "true")

    files["word/document.xml"] = etree.tostring(doc_root, xml_declaration=True, encoding="UTF-8", standalone="yes")
    if num_root is not None:
        files["word/numbering.xml"] = etree.tostring(num_root, xml_declaration=True, encoding="UTF-8", standalone="yes")
    if fn_root is not None:
        files["word/footnotes.xml"] = etree.tostring(fn_root, xml_declaration=True, encoding="UTF-8", standalone="yes")
    files["word/styles.xml"] = etree.tostring(styles_root, xml_declaration=True, encoding="UTF-8", standalone="yes")
    files["word/settings.xml"] = etree.tostring(settings_root, xml_declaration=True, encoding="UTF-8", standalone="yes")
    files["word/_rels/document.xml.rels"] = etree.tostring(rels_root, xml_declaration=True, encoding="UTF-8", standalone="yes")
    files["[Content_Types].xml"] = etree.tostring(ct_root, xml_declaration=True, encoding="UTF-8", standalone="yes")

    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in files.items():
            zout.writestr(name, data)

    print(f"DONE -> {out}")
    print("TOC Preview Entries:")
    for ti, (ttl, auth, bm) in enumerate(toc_entries, 1):
        print(f"  [{ti:2d}] {ttl}  |  {auth}")
    print(f"Summary: seq_frozen={seq_frozen}, ref_frozen={ref_frozen}, hl_cleaned={hl_cleaned}, pua_cleaned={pua_cleaned}, "
          f"float_fixed={float_fixed}, tbl_cap_swapped={tbl_cap_swapped}, empty_removed={removed_empty}, scaled_imgs={scaled_imgs}, "
          f"tables={tbl_counter}, toc={len(toc_entries)}, fn_lead={lead_fixed}, fn_page={page_fixed}, "
          f"kaiti_whole={kaiti_whole}, kaiti_inline={kaiti_inline}")


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--src", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--odd-header", required=True)
    ap.add_argument("--even-header", default=DEFAULT_EVEN_HEADER)
    ap.add_argument("--body-sz", default="24")
    ap.add_argument("--line-twips", default="400")
    ap.add_argument("--overrides", default=None)
    ap.add_argument("--cover-image", default=None)
    ap.add_argument("--back-image", default=None)
    ap.add_argument("--front-pad-blank", choices=["auto", "on", "off"], default="auto")
    args = ap.parse_args()
    format_volume(
        args.src, args.out, args.odd_header,
        even_header=args.even_header, body_sz=args.body_sz,
        line_twips=args.line_twips, overrides_path=args.overrides,
        cover_image=args.cover_image, back_image=args.back_image,
        front_pad_blank=args.front_pad_blank,
    )
