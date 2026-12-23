#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""verify_collection.py — 史学论坛论文集合册终稿全量结构与版式核验脚本

用法：
    python -X utf8 verify_collection.py <final.docx> --odd-header "中国古代史论文集"
        [--even-header "暨南大学第三届本科生史学论坛"] [--body-sz 24] [--line-twips 400]
        [--expect-papers N] [--expect-footnotes N] [--expect-tables N] [--expect-drawings N]
        [--manifest <prep_manifest.json>]
"""
import argparse
import json
import re
import sys
import zipfile
from lxml import etree

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"


def wtag(n):
    return f"{{{W}}}{n}"


def ptext(p):
    return "".join(t.text or "" for t in p.findall(f".//{wtag('t')}"))


def audit_volume(path, args):
    with zipfile.ZipFile(path, "r") as z:
        names = z.namelist()
        bad = z.testzip()
        assert bad is None, f"Corrupt zip entry: {bad}"
        doc = etree.fromstring(z.read("word/document.xml"))
        styles = etree.fromstring(z.read("word/styles.xml"))
        fn = etree.fromstring(z.read("word/footnotes.xml")) if "word/footnotes.xml" in names else None
        num = etree.fromstring(z.read("word/numbering.xml")) if "word/numbering.xml" in names else None
        settings = etree.fromstring(z.read("word/settings.xml"))
        rels = etree.fromstring(z.read("word/_rels/document.xml.rels"))
        hdr_texts = {n: z.read(n).decode("utf-8") for n in names if "header" in n and n.endswith(".xml")}
        ftr_texts = {n: z.read(n).decode("utf-8") for n in names if "footer" in n and n.endswith(".xml")}

    print(f"1. Zip archive OK (parts={len(names)})")

    # 2. Settings
    assert settings.find(wtag("evenAndOddHeaders")) is not None, "evenAndOddHeaders missing!"
    fpr = settings.find(wtag("footnotePr"))
    assert fpr is not None and fpr.find(wtag("numFmt")).get(wtag("val")) == "decimalEnclosedCircleChinese"
    assert fpr.find(wtag("numRestart")).get(wtag("val")) == "eachPage"
    print("2. settings.xml OK (evenAndOddHeaders=ON, decimalEnclosedCircleChinese/eachPage)")

    # 3. docDefaults
    dd = styles.find(wtag("docDefaults"))
    sz_dd = dd.find(f".//{wtag('rPr')}/{wtag('sz')}").get(wtag("val"))
    sp_dd = dd.find(f".//{wtag('pPr')}/{wtag('spacing')}").attrib
    ind_dd = dd.find(f".//{wtag('pPr')}/{wtag('ind')}").attrib
    assert sz_dd == str(args.body_sz), f"docDefaults sz={sz_dd} != {args.body_sz}"
    assert sp_dd.get(wtag("line")) == str(args.line_twips) and sp_dd.get(wtag("lineRule")) == "exact"
    assert ind_dd.get(wtag("firstLineChars")) == "200"
    print(f"3. docDefaults OK (sz={sz_dd}, line={args.line_twips} exact, firstLineChars=200)")

    # 4. Sections & Headers/Footers
    rel_map = {r.get("Id"): r.get("Target") for r in rels}
    sectPrs = doc.findall(f".//{wtag('sectPr')}")
    p1_sect_idx = next(
        (idx for idx, sp in enumerate(sectPrs)
         if sp.find(wtag("pgNumType")) is not None and sp.find(wtag("pgNumType")).get(wtag("start")) == "1"),
        None,
    )
    assert p1_sect_idx is not None, "No Paper 1 section with pgNumType start=1 found"
    has_front_cover = (
        len(sectPrs) >= 4
        and sectPrs[0].find(wtag("pgMar")) is not None
        and sectPrs[0].find(wtag("pgMar")).get(wtag("top")) == "0"
        and sectPrs[0].find(wtag("pgMar")).get(wtag("left")) == "0"
    )
    has_back_cover = (
        len(sectPrs) >= 2
        and sectPrs[-1].find(wtag("pgMar")) is not None
        and sectPrs[-1].find(wtag("pgMar")).get(wtag("top")) == "0"
        and sectPrs[-1].find(wtag("pgMar")).get(wtag("left")) == "0"
    )
    if args.expect_cover:
        assert has_front_cover, f"Expected full-bleed Cover at sect[0] (sectPrs={len(sectPrs)})"
        assert has_back_cover, f"Expected full-bleed Back Cover at sect[-1] (sectPrs={len(sectPrs)})"
    front_end_idx = len(sectPrs) - (1 if has_back_cover else 0)
    n_papers = front_end_idx - p1_sect_idx
    if args.expect_papers is not None:
        assert n_papers == args.expect_papers, f"Expected {args.expect_papers} papers, got {n_papers} (sectPrs={len(sectPrs)})"
    for idx, sp in enumerate(sectPrs):
        hrs = {h.get(wtag("type")): rel_map.get(h.get(f"{{{R}}}id")) for h in sp.findall(wtag("headerReference"))}
        frs = {f.get(wtag("type")): rel_map.get(f.get(f"{{{R}}}id")) for f in sp.findall(wtag("footerReference"))}
        pgSz = sp.find(wtag("pgSz")).attrib
        pgMar = sp.find(wtag("pgMar")).attrib
        pnt = sp.find(wtag("pgNumType"))
        st = pnt.get(wtag("start")) if pnt is not None else None
        assert sp.find(wtag("titlePg")) is None, f"sect {idx} has unexpected titlePg!"
        assert pgSz.get(wtag("w")) == "11906" and pgSz.get(wtag("h")) == "16838"
        is_cover_or_back = (idx == 0 and has_front_cover) or (idx == len(sectPrs) - 1 and has_back_cover)
        is_paper = p1_sect_idx <= idx < front_end_idx
        if is_cover_or_back:
            for k in ("top", "right", "bottom", "left"):
                assert pgMar.get(wtag(k)) == "0", f"cover/back sect {idx} pgMar {k}={pgMar.get(wtag(k))}"
        else:
            assert pgMar.get(wtag("left")) == "1800" and pgMar.get(wtag("right")) == "1800"
        if not is_paper:
            assert "default" in hrs and "even" in hrs, f"sect {idx} missing empty hdrs: {hrs}"
            assert "default" in frs and "even" in frs, f"sect {idx} missing empty ftrs: {frs}"
            for _, target in hrs.items():
                ht = hdr_texts.get("word/" + target, "")
                ht_el = etree.fromstring(ht.encode("utf-8"))
                txt = "".join(x.text or "" for x in ht_el.iter(wtag("t")))
                bad_bdr = [b.tag for b in ht_el.findall(f".//{wtag('pBdr')}/*") if b.get(wtag("val")) not in ("none", "nil")]
                assert not txt.strip() and not bad_bdr, f"sect {idx} non-empty hdr ({bad_bdr})"
            for _, target in frs.items():
                ft = ftr_texts.get("word/" + target, "")
                ft_el = etree.fromstring(ft.encode("utf-8"))
                txt = "".join(x.text or "" for x in ft_el.iter(wtag("t")))
                instr = "".join(x.text or "" for x in ft_el.iter(wtag("instrText")))
                bad_bdr = [b.tag for b in ft_el.findall(f".//{wtag('pBdr')}/*") if b.get(wtag("val")) not in ("none", "nil")]
                assert not txt.strip() and not instr.strip() and not bad_bdr, f"sect {idx} non-empty ftr ({bad_bdr})"
        else:
            assert "default" in hrs and "even" in hrs, f"sect {idx} missing default/even hdr"
            assert "default" in frs and "even" in frs, f"sect {idx} missing default/even ftr"
            ht_odd = hdr_texts.get("word/" + hrs["default"], "")
            ht_even = hdr_texts.get("word/" + hrs["even"], "")
            assert args.odd_header in ht_odd and "第二届" not in ht_odd, f"sect {idx} bad odd hdr: {ht_odd}"
            assert args.even_header in ht_even and "第二届" not in ht_even, f"sect {idx} bad even hdr: {ht_even}"
            assert "PAGE" in ftr_texts.get("word/" + frs["default"], "")
            assert "PAGE" in ftr_texts.get("word/" + frs["even"], "")
            if idx == p1_sect_idx:
                assert st == "1", f"sect {idx} (Paper 1) must start at page 1, got {st}"
            else:
                assert st is None, f"sect {idx} unexpected pgStart={st}"
    print(f"4. Sections ({len(sectPrs)}: front={p1_sect_idx}, papers={n_papers}, back={int(has_back_cover)}) & Odd/Even Headers OK")

    # 5. Graphics
    body = doc.find(wtag("body"))
    p_children = body.findall(wtag("p"))
    all_drawings = body.findall(f".//{wtag('drawing')}")
    all_picts = body.findall(f".//{wtag('pict')}")
    non_fb_picts = []
    for pict in all_picts:
        anc = pict.getparent()
        in_fb = False
        while anc is not None:
            if anc.tag == f"{{{MC}}}Fallback":
                in_fb = True
                break
            anc = anc.getparent()
        if not in_fb:
            non_fb_picts.append(pict)
    assert len(non_fb_picts) == 0, f"Remaining standalone VML picts={len(non_fb_picts)}"
    cover_p = p_children[0] if (has_front_cover and p_children) else None
    back_p = p_children[-1] if (has_back_cover and p_children) else None
    cover_drawings = len(cover_p.findall(f".//{wtag('drawing')}")) if cover_p is not None else 0
    back_drawings = len(back_p.findall(f".//{wtag('drawing')}")) if back_p is not None else 0
    if args.expect_cover:
        assert cover_drawings >= 1, "Missing Cover drawing in sect[0]"
        assert back_drawings >= 1, "Missing Back Cover drawing in sect[-1]"
    paper_drawings = len(all_drawings) - cover_drawings - back_drawings
    if args.expect_drawings is not None:
        assert paper_drawings == args.expect_drawings, f"paper drawings={paper_drawings} != {args.expect_drawings} (total={len(all_drawings)})"
    skip_ids = {id(x) for x in (cover_p, back_p) if x is not None}
    over_imgs = []
    for d in all_drawings:
        anc = d.getparent()
        in_cb = False
        while anc is not None:
            if id(anc) in skip_ids:
                in_cb = True
                break
            anc = anc.getparent()
        if in_cb:
            continue
        ext_el = d.find(f".//{{{WP}}}extent")
        if ext_el is not None and int(ext_el.get("cx") or 0) > 5274310:
            over_imgs.append(int(ext_el.get("cx") or 0))
    assert not over_imgs, f"Oversized images: {over_imgs}"
    print(f"5. Graphics OK (paper_drawings={paper_drawings}, cover_back={cover_drawings + back_drawings}, legacy_picts=0, fallback_picts={len(all_picts)}, oversized=0)")

    # 6. Tables
    tbls = body.findall(wtag("tbl"))
    if args.expect_tables is not None:
        assert len(tbls) == args.expect_tables, f"tables={len(tbls)} != {args.expect_tables}"
    tbl_fn_refs = 0
    for ti, tbl in enumerate(tbls):
        cols = [int(x.get(wtag("w")) or 0) for x in tbl.findall(f"{wtag('tblGrid')}/{wtag('gridCol')}")]
        tblW = tbl.find(f"{wtag('tblPr')}/{wtag('tblW')}")
        jc = tbl.find(f"{wtag('tblPr')}/{wtag('jc')}").get(wtag("val"))
        assert sum(cols) <= 8306 and jc == "center", f"Table #{ti} bad width={sum(cols)} jc={jc}"
        assert tblW is not None and tblW.get(wtag("type")) == "dxa"
        for r in tbl.iter(wtag("r")):
            if r.find(wtag("footnoteReference")) is not None:
                tbl_fn_refs += 1
                va = r.find(f"{wtag('rPr')}/{wtag('vertAlign')}")
                assert va is not None and va.get(wtag("val")) == "superscript"
    print(f"6. Tables OK (count={len(tbls)}, <=8306 twips, centered dxa, fnRefs={tbl_fn_refs})")

    # 7. Body hygiene & TOC
    toc_title_idx = next((i for i, p in enumerate(p_children) if ptext(p).strip() == "目\u3000录"), None)
    assert toc_title_idx is not None, "Missing TOC title paragraph 目　录"
    n_toc = n_papers
    assert toc_title_idx + n_toc < len(p_children), f"Missing TOC entries: toc_title_idx={toc_title_idx}, n_toc={n_toc}"
    toc_pages = []
    for offset in range(1, n_toc + 1):
        i = toc_title_idx + offset
        p = p_children[i]
        tab = p.find(f"{wtag('pPr')}/{wtag('tabs')}/{wtag('tab')}")
        assert tab is not None and tab.get(wtag("pos")) == "8306"
        for r in p.iter(wtag("r")):
            rPr = r.find(wtag("rPr"))
            sz_v = rPr.find(wtag("sz")).get(wtag("val")) if (rPr is not None and rPr.find(wtag("sz")) is not None) else None
            assert sz_v in (None, str(args.body_sz)), f"TOC[{offset}] run sz={sz_v}"
        txt = ptext(p)
        m_pg = re.search(r"(\d+)\s*$", txt)
        assert m_pg, f"TOC[{offset}] missing resolved page number: {txt}"
        toc_pages.append(int(m_pg.group(1)))
    assert toc_pages[0] == 1, f"TOC[0] page != 1: {toc_pages}"
    for k in range(1, len(toc_pages)):
        assert toc_pages[k] > toc_pages[k - 1], f"TOC pages not strictly increasing: {toc_pages}"

    fanli_idx = toc_title_idx + 1 + n_toc
    assert fanli_idx < len(p_children) and ptext(p_children[fanli_idx]).strip() == "凡例", (
        f"Expected 凡例 right after TOC at idx {fanli_idx}, got {ptext(p_children[fanli_idx]).strip() if fanli_idx < len(p_children) else 'EOF'}"
    )

    sect_seen = 0
    paper1_start = None
    for pi, p in enumerate(p_children):
        if sect_seen == p1_sect_idx:
            paper1_start = pi
            break
        pPr = p.find(wtag("pPr"))
        if pPr is not None and pPr.find(wtag("sectPr")) is not None:
            sect_seen += 1
    assert paper1_start is not None, "Could not locate Paper 1 start paragraph"
    last_paper_end = (len(p_children) - 1) if has_back_cover else len(p_children)

    bad_empty, bad_lead_ws, bad_color, bad_pstyle, bad_pb = 0, [], 0, 0, 0
    bad_kaiti_variant = 0
    bad_tbx, bad_float_wrap, bad_seq, bad_abs_bold = 0, 0, 0, 0
    re_kaiti_variant = re.compile(r"(楷体_|Kaiti\s*SC|方正楷体|STKaiti|DFKai|BiaoKai)", re.I)
    re_abs_like = re.compile(r"^(?:摘[\s\u3000]*要|【摘[\s\u3000]*要】|内容提要|提[\s\u3000]*要|关键词|关[\s\u3000]*键[\s\u3000]*词|Abstract\s*[:：]|Key\s*words?\s*[:：])", re.I)
    kaiti_nonabs_whole, kaiti_nonabs_inline = 0, 0
    def _in_fb(el):
        anc = el.getparent()
        while anc is not None:
            if anc.tag == f"{{{MC}}}Fallback":
                return True
            anc = anc.getparent()
        return False
    for pi, p in enumerate(p_children):
        pPr = p.find(wtag("pPr"))
        has_sect = pPr is not None and pPr.find(wtag("sectPr")) is not None
        if pPr is not None:
            if pPr.find(wtag("pStyle")) is not None:
                bad_pstyle += 1
            if pPr.find(wtag("pageBreakBefore")) is not None:
                bad_pb += 1
        has_math = p.find(f".//{{{M}}}oMath") is not None or p.find(f".//{{{M}}}oMathPara") is not None
        has_draw = p.find(f".//{wtag('drawing')}") is not None
        has_fld = p.find(f".//{wtag('fldChar')}") is not None
        txt = ptext(p)
        if not has_sect and not txt.strip() and not has_draw and not has_math and not has_fld:
            bad_empty += 1
        if paper1_start <= pi < last_paper_end:
            if txt and txt != txt.lstrip(" \t\u3000\xa0"):
                bad_lead_ws.append((pi, repr(txt[:25])))
            if any(not _in_fb(tb) for tb in p.findall(f".//{wtag('txbxContent')}")):
                bad_tbx += 1
            for anc in p.findall(f".//{{{WP}}}anchor"):
                if _in_fb(anc):
                    continue
                if any(anc.find(f"{{{WP}}}{wt}") is not None for wt in ("wrapSquare", "wrapTight", "wrapThrough", "wrapNone")):
                    bad_float_wrap += 1
            if any(re.search(r"\bSEQ\b", it.text or "", re.I) for it in p.iter(wtag("instrText"))) or any(
                re.search(r"\bSEQ\b", fs.get(wtag("instr")) or "", re.I) for fs in p.iter(wtag("fldSimple"))
            ):
                bad_seq += 1
            if re_abs_like.match(txt.strip()):
                for rr in p.findall(wtag("r")):
                    rt_b = "".join(t.text or "" for t in rr.findall(wtag("t")))
                    b_el = rr.find(f"{wtag('rPr')}/{wtag('b')}")
                    if rt_b.strip() and b_el is not None and b_el.get(wtag("val")) not in ("0", "false", "off"):
                        bad_abs_bold += 1
        for c in p.findall(f".//{wtag('color')}"):
            if c.get(wtag("val")) not in (None, "auto", "000000"):
                bad_color += 1
        k_runs, nk_runs = 0, 0
        for r in p.iter(wtag("r")):
            if r.find(wtag("footnoteReference")) is not None:
                va = r.find(f"{wtag('rPr')}/{wtag('vertAlign')}")
                assert va is not None and va.get(wtag("val")) == "superscript"
                continue
            rf = r.find(f"{wtag('rPr')}/{wtag('rFonts')}")
            ea = rf.get(wtag("eastAsia")) if rf is not None else None
            if ea and re_kaiti_variant.search(ea):
                bad_kaiti_variant += 1
            rt = "".join(t.text or "" for t in r.findall(wtag("t")))
            if rt.strip():
                if ea == "楷体":
                    k_runs += 1
                else:
                    nk_runs += 1
        if paper1_start <= pi < last_paper_end and k_runs > 0 and not re_abs_like.match(txt.strip()):
            if nk_runs == 0:
                kaiti_nonabs_whole += 1
            else:
                kaiti_nonabs_inline += 1
    assert (bad_empty == 0 and not bad_lead_ws and bad_color == 0 and bad_pstyle == 0 and bad_pb == 0
            and bad_kaiti_variant == 0 and bad_tbx == 0 and bad_float_wrap == 0 and bad_seq == 0 and bad_abs_bold == 0), (
        f"hygiene failed: empty={bad_empty} lead={bad_lead_ws[:3]} color={bad_color} "
        f"pStyle={bad_pstyle} pb={bad_pb} kaiti_var={bad_kaiti_variant} "
        f"tbx={bad_tbx} float_wrap={bad_float_wrap} seq={bad_seq} abs_bold={bad_abs_bold}"
    )
    if args.expect_kaiti_body_paras is not None:
        got_k = kaiti_nonabs_whole + kaiti_nonabs_inline
        assert got_k >= args.expect_kaiti_body_paras, f"Expected >= {args.expect_kaiti_body_paras} KaiTi body paras, got {got_k}"
    print(
        f"7. Body & TOC hygiene OK (toc_pages={toc_pages}, empty=0, lead=0, color=0, pStyle=0, pb=0, "
        f"kaiti_body_whole={kaiti_nonabs_whole}, kaiti_body_inline={kaiti_nonabs_inline})"
    )

    # 8. Footnotes (WPS id=0 compatible!)
    fn_cnt = 0
    fn_bad_page, fn_bad_lead, fn_bad_color, fn_bad_ref = [], [], 0, 0
    re_bp = re.compile(r"(?<![第\d])页\s*\d+")
    if fn is not None:
        for f in fn.findall(wtag("footnote")):
            if f.get(wtag("type")) in ("separator", "continuationSeparator", "continuationNotice"):
                continue
            fid = int(f.get(wtag("id")) or "0")
            if fid < 0:
                continue
            fn_cnt += 1
            paras = f.findall(wtag("p"))
            full_t = " ".join(ptext(p) for p in paras)
            if re_bp.search(full_t):
                fn_bad_page.append((fid, re_bp.findall(full_t)))
            if paras:
                for r in paras[0].findall(wtag("r")):
                    if r.find(wtag("footnoteRef")) is not None:
                        va = r.find(f"{wtag('rPr')}/{wtag('vertAlign')}")
                        if va is None or va.get(wtag("val")) != "superscript":
                            fn_bad_ref += 1
                        continue
                    rt = "".join(x.text or "" for x in r.findall(wtag("t")))
                    if rt:
                        if rt != rt.lstrip(" \t\u3000\xa0"):
                            fn_bad_lead.append((fid, repr(rt[:20])))
                        break
            for c in f.findall(f".//{wtag('color')}"):
                if c.get(wtag("val")) not in (None, "auto", "000000"):
                    fn_bad_color += 1
    body_fn_refs = len(body.findall(f".//{wtag('footnoteReference')}"))
    assert fn_cnt == body_fn_refs, f"fn_cnt={fn_cnt} != body_fn_refs={body_fn_refs}"
    if args.expect_footnotes is not None:
        assert fn_cnt == args.expect_footnotes, f"fn_cnt={fn_cnt} != {args.expect_footnotes}"
    assert not fn_bad_page, f"fn_bad_page={fn_bad_page[:5]}"
    assert not fn_bad_lead, f"fn_bad_lead={fn_bad_lead[:5]}"
    assert fn_bad_color == 0 and fn_bad_ref == 0, f"color={fn_bad_color}, ref={fn_bad_ref}"

    re_field_err = re.compile(r"错误!|Error!|未找到引用源|未定义书签|Reference source not found|Bookmark not defined")

    def _ref_target(instr):
        mr = re.match(r"^(REF|NOTEREF|PAGEREF)\b(.*)$", (instr or "").strip(), re.I | re.S)
        if not mr:
            return None, False
        toks = re.findall(r'"[^"]*"|\S+', mr.group(2).strip())
        skip_n = False
        for tok in toks:
            if skip_n:
                skip_n = False
                continue
            if tok.startswith("\\"):
                if tok in ("\\*", "\\#", "\\@", "\\d"):
                    skip_n = True
                continue
            return tok.strip('"'), True
        return None, True

    all_bms = {
        bm.get(wtag("name"))
        for r in (body, fn)
        if r is not None
        for bm in r.iter(wtag("bookmarkStart"))
        if bm.get(wtag("name"))
    }
    err_fields, bad_orphan_ref, bad_fn_seq = [], [], 0
    for loc, root in (("body", body), ("footnotes", fn)):
        if root is None:
            continue
        for p in root.iter(wtag("p")):
            pt = ptext(p)
            if re_field_err.search(pt):
                err_fields.append((loc, pt[:60]))
            for fs in p.iter(wtag("fldSimple")):
                instr = (fs.get(wtag("instr")) or "").strip()
                if loc == "footnotes" and re.search(r"\bSEQ\b", instr, re.I):
                    bad_fn_seq += 1
                tgt, is_ref = _ref_target(instr)
                if is_ref and (not tgt or tgt not in all_bms):
                    bad_orphan_ref.append((loc, instr[:40], tgt))
            for container in [el for el in [p] + list(p.iter()) if any(ch.tag == wtag("r") and ch.find(wtag("fldChar")) is not None for ch in el)]:
                stk = []
                for ch in container:
                    if ch.tag != wtag("r"):
                        continue
                    fc = ch.find(wtag("fldChar"))
                    if fc is not None:
                        ft = fc.get(wtag("fldCharType"))
                        if ft == "begin":
                            stk.append([])
                        elif ft == "end" and stk:
                            instr = "".join(stk.pop()).strip()
                            if loc == "footnotes" and re.search(r"\bSEQ\b", instr, re.I):
                                bad_fn_seq += 1
                            tgt, is_ref = _ref_target(instr)
                            if is_ref and (not tgt or tgt not in all_bms):
                                bad_orphan_ref.append((loc, instr[:40], tgt))
                    elif stk:
                        for it in ch.findall(wtag("instrText")):
                            stk[-1].append(it.text or "")
    assert not err_fields, f"field error text found: {err_fields[:5]}"
    assert not bad_orphan_ref and bad_fn_seq == 0, f"orphan_ref={bad_orphan_ref[:5]}, fn_seq={bad_fn_seq}"

    re_cnki_pua = re.compile(r"[\ue5c0-\ue5ff]")
    bad_empty_hl, bad_pua = [], []
    hl_media_tags = {
        wtag("drawing"), wtag("pict"), wtag("object"), wtag("sym"),
        wtag("footnoteReference"), wtag("footnoteRef"), wtag("fldChar"),
    }
    for loc, root in (("body", body), ("footnotes", fn)):
        if root is None:
            continue
        for hl in root.iter(wtag("hyperlink")):
            anc_nm = hl.get(wtag("anchor")) or ""
            if anc_nm.startswith(("_Paper", "_Toc")):
                continue
            vt = "".join(t.text or "" for t in hl.iter(wtag("t"))).strip()
            hm = any(el.tag in hl_media_tags or el.tag.startswith(f"{{{M}}}") for el in hl.iter())
            if not vt and not hm:
                bad_empty_hl.append((loc, hl.get(f"{{{R}}}id") or anc_nm))
        for t in root.iter(wtag("t")):
            if t.text and re_cnki_pua.search(t.text):
                bad_pua.append((loc, repr(t.text[:30])))
    assert not bad_empty_hl, f"empty non-bookmark hyperlinks found: {bad_empty_hl[:5]}"
    assert not bad_pua, f"CNKI PUA chars found: {bad_pua[:5]}"
    print(f"8. Footnotes OK ({fn_cnt}/{body_fn_refs}, normalized & clean, orphan_ref=0, err_fields=0, empty_hl=0, pua=0)")

    # 9. numbering.xml
    if num is not None:
        n_bad = sum(
            1
            for an in num.findall(wtag("abstractNum"))
            for l in an.findall(wtag("lvl"))
            if l.find(wtag("numFmt")) is not None and l.find(wtag("numFmt")).get(wtag("val")) == "japaneseCounting"
        )
        assert n_bad == 0
    print(f"9. numbering.xml clean & ALL CHECKS PASSED -> {path}")


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("docx")
    ap.add_argument("--odd-header", required=True)
    ap.add_argument("--even-header", default="暨南大学第三届本科生史学论坛")
    ap.add_argument("--body-sz", type=int, default=24)
    ap.add_argument("--line-twips", type=int, default=400)
    ap.add_argument("--expect-papers", type=int, default=None)
    ap.add_argument("--expect-footnotes", type=int, default=None)
    ap.add_argument("--expect-tables", type=int, default=None)
    ap.add_argument("--expect-drawings", type=int, default=None)
    ap.add_argument("--expect-kaiti-body-paras", type=int, default=None)
    ap.add_argument("--expect-cover", action="store_true")
    ap.add_argument("--manifest", default=None)
    args = ap.parse_args()

    if args.manifest:
        with open(args.manifest, "r", encoding="utf-8") as f:
            man = json.load(f)
        if args.expect_papers is None:
            args.expect_papers = len(man)
        if args.expect_footnotes is None:
            args.expect_footnotes = sum(x["footnotes_ref"] for x in man)
        if args.expect_tables is None:
            args.expect_tables = sum(x["tables"] for x in man)
        if args.expect_drawings is None:
            args.expect_drawings = sum(x["drawings"] for x in man)

    audit_volume(args.docx, args)
