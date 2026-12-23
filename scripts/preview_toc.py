#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""preview_toc.py — 从已更新域的合册 docx 提取纯静态目录页 docx（无附图、无域代码、无多余附件），用于安全导出 PDF 复查版面"""
import argparse
import copy
import zipfile
from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def wtag(n):
    return f"{{{W}}}{n}"


def strip_fields_static(p):
    for hl in list(p.findall(wtag("hyperlink"))):
        idx = list(p).index(hl)
        for child in list(hl):
            p.insert(idx, child)
            idx += 1
        p.remove(hl)
    in_instr = False
    for r in list(p.findall(wtag("r"))):
        fc = r.find(wtag("fldChar"))
        if fc is not None:
            ftype = fc.get(wtag("fldCharType"))
            if ftype == "begin":
                in_instr = True
            elif ftype in ("separate", "end"):
                in_instr = False
            p.remove(r)
            continue
        if in_instr or r.find(wtag("instrText")) is not None:
            p.remove(r)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--src", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--toc-entries", type=int, default=None)
    args = ap.parse_args()

    with zipfile.ZipFile(args.src, "r") as zin:
        doc = etree.fromstring(zin.read("word/document.xml"))
        body = doc.find(wtag("body"))
        paras = body.findall(wtag("p"))

        toc_start = next(
            (i for i, p in enumerate(paras)
             if "".join(t.text or "" for t in p.iter(wtag("t"))).strip() == "目\u3000录"),
            0,
        )
        sect_end = None
        sectPr_toc = None
        for i in range(toc_start, len(paras)):
            pPr = paras[i].find(wtag("pPr"))
            if pPr is not None and pPr.find(wtag("sectPr")) is not None:
                sect_end = i
                sectPr_toc = copy.deepcopy(pPr.find(wtag("sectPr")))
                break
        if sect_end is None:
            end_idx = min(len(paras), toc_start + 1 + (args.toc_entries or 0))
            sectPr_toc = copy.deepcopy(body.find(wtag("sectPr")))
        else:
            end_txt = "".join(t.text or "" for t in paras[sect_end].iter(wtag("t"))).strip()
            end_idx = sect_end + 1 if end_txt else sect_end
        for tn in ("type", "headerReference", "footerReference", "footnotePr"):
            for el in list(sectPr_toc.findall(wtag(tn))):
                sectPr_toc.remove(el)

        new_paras = []
        for p in paras[toc_start:end_idx]:
            pc = copy.deepcopy(p)
            pPr = pc.find(wtag("pPr"))
            if pPr is not None and pPr.find(wtag("sectPr")) is not None:
                pPr.remove(pPr.find(wtag("sectPr")))
            for bm in list(pc.findall(f".//{wtag('bookmarkStart')}") + pc.findall(f".//{wtag('bookmarkEnd')}")):
                bm.getparent().remove(bm)
            for pb in list(pc.findall(f".//{wtag('lastRenderedPageBreak')}")):
                pb.getparent().remove(pb)
            strip_fields_static(pc)
            new_paras.append(pc)

        for ch in list(body):
            body.remove(ch)
        for np in new_paras:
            body.append(np)
        body.append(sectPr_toc)

        keep_targets = {"styles.xml", "settings.xml", "webSettings.xml", "fontTable.xml", "theme/theme1.xml"}
        keep_parts = {
            "[Content_Types].xml", "_rels/.rels", "word/_rels/document.xml.rels", "word/document.xml",
            "word/styles.xml", "word/settings.xml", "word/webSettings.xml", "word/fontTable.xml",
            "word/theme/theme1.xml", "docProps/core.xml", "docProps/app.xml",
        }

        rels_root = etree.fromstring(zin.read("word/_rels/document.xml.rels"))
        for rel in list(rels_root):
            if (rel.get("Target") or "") not in keep_targets:
                rels_root.remove(rel)

        ct_root = etree.fromstring(zin.read("[Content_Types].xml"))
        for ov in list(ct_root):
            if etree.QName(ov).localname == "Override":
                pn = (ov.get("PartName") or "").lstrip("/")
                if pn not in keep_parts:
                    ct_root.remove(ov)
            elif etree.QName(ov).localname == "Default":
                if (ov.get("Extension") or "").lower() not in ("rels", "xml"):
                    ct_root.remove(ov)

        st_root = etree.fromstring(zin.read("word/settings.xml"))
        for tag in ("footnotePr", "endnotePr", "hdrShapeDefaults", "shapeDefaults"):
            for el in list(st_root.findall(wtag(tag))):
                st_root.remove(el)

        # Prevent phantom Word default Header bottom border when headerReference is omitted for preview
        styles_root = etree.fromstring(zin.read("word/styles.xml"))
        for sty in styles_root.findall(wtag("style")):
            nm = sty.find(wtag("name"))
            if nm is not None and (nm.get(wtag("val")) or "").lower() in ("header", "footer"):
                spPr = sty.find(wtag("pPr"))
                if spPr is not None:
                    for bdr in list(spPr.findall(wtag("pBdr"))):
                        spPr.remove(bdr)

        with zipfile.ZipFile(args.out, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename not in keep_parts:
                    continue
                if item.filename == "word/document.xml":
                    data = etree.tostring(doc, xml_declaration=True, encoding="UTF-8", standalone="yes")
                elif item.filename == "word/_rels/document.xml.rels":
                    data = etree.tostring(rels_root, xml_declaration=True, encoding="UTF-8", standalone="yes")
                elif item.filename == "[Content_Types].xml":
                    data = etree.tostring(ct_root, xml_declaration=True, encoding="UTF-8", standalone="yes")
                elif item.filename == "word/settings.xml":
                    data = etree.tostring(st_root, xml_declaration=True, encoding="UTF-8", standalone="yes")
                elif item.filename == "word/styles.xml":
                    data = etree.tostring(styles_root, xml_declaration=True, encoding="UTF-8", standalone="yes")
                else:
                    data = zin.read(item.filename)
                zout.writestr(item.filename, data)
    print(f"Static TOC preview built -> {args.out}")


if __name__ == "__main__":
    main()
