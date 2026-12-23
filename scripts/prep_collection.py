#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""prep_collection.py — 合册预处理（.doc/伪装.docx 转真 .docx、折叠多节、裸 VML 转 DrawingML、首行换行拆分）

用法：
    python -X utf8 prep_collection.py --src-dir <论文文件夹> --out-dir <输出预处理目录>
        [--order-json <有序文件名列表.json>] [--manifest <输出清单.json>]
"""
import argparse
import copy
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from lxml import etree

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

OLE_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "v": "urn:schemas-microsoft-com:vml",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "pic": "http://schemas.openxmlformats.org/drawingml/2006/picture",
}
W = NS["w"]
R_NS = NS["r"]
V_NS = NS["v"]
MC = NS["mc"]
WP = NS["wp"]
A_NS = NS["a"]
PIC = NS["pic"]


def wtag(n):
    return f"{{{W}}}{n}"


def convert_ole_docs_via_com(jobs):
    """Batch-convert legacy OLE .doc (or misnamed .docx) files to true .docx via Word COM."""
    if not jobs:
        return
    with tempfile.TemporaryDirectory() as td:
        ps1 = os.path.join(td, "batch_conv.ps1")
        staged_jobs = []
        for idx, (src, dst) in enumerate(jobs):
            tmp_doc = os.path.join(td, f"src_{idx:03d}.doc")
            shutil.copyfile(src, tmp_doc)
            staged_jobs.append((tmp_doc, dst))
        lines = [
            '$ErrorActionPreference = "Stop"',
            '$w = New-Object -ComObject Word.Application',
            '$w.Visible = $false',
            '$w.DisplayAlerts = 0',
            '$w.AutomationSecurity = 3',
            '$w.Options.ConfirmConversions = $false',
            'try {',
        ]
        for idx, (tdoc, dst) in enumerate(staged_jobs):
            lines.append(f'    $d = $w.Documents.Open("{tdoc}", $false, $true)')
            lines.append('    try {')
            lines.append(f'        [string]$out = "{dst}"')
            lines.append('        [int]$fmt = 16')
            lines.append('        if (Test-Path $out) { Remove-Item $out -Force }')
            lines.append('        $d.SaveAs([ref]$out, [ref]$fmt)')
            lines.append('    } finally { $d.Close($false) }')
        lines.append('} finally { $w.Quit() }')
        with open(ps1, "w", encoding="utf-8-sig") as f:
            f.write("\n".join(lines))
        proc = subprocess.run(
            ["powershell.exe", "-Sta", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", ps1],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=120,
        )
        if proc.returncode != 0:
            raise RuntimeError(f"Word COM .doc conversion failed:\n{proc.stdout}\n{proc.stderr}")


def parse_pt_size(style_str, attr, default_pt=300.0):
    m = re.search(rf"{attr}\s*:\s*([\d.]+)\s*(pt|in|cm|mm|px)", style_str or "")
    if not m:
        return default_pt
    val, unit = float(m.group(1)), m.group(2)
    return {
        "pt": val,
        "in": val * 72.0,
        "cm": val * 28.3465,
        "mm": val * 2.83465,
        "px": val * 0.75,
    }[unit]


def is_in_mc_fallback(el):
    cur = el.getparent()
    while cur is not None:
        if cur.tag == f"{{{MC}}}Fallback":
            return True
        cur = cur.getparent()
    return False


def make_drawing_run(rid, cx, cy, docpr_id, img_name):
    xml = f"""<w:r xmlns:w="{W}" xmlns:r="{R_NS}" xmlns:wp="{WP}" xmlns:a="{A_NS}" xmlns:pic="{PIC}">
  <w:drawing>
    <wp:inline distT="0" distB="0" distL="0" distR="0">
      <wp:extent cx="{cx}" cy="{cy}"/>
      <wp:effectExtent l="0" t="0" r="0" b="0"/>
      <wp:docPr id="{docpr_id}" name="{img_name}"/>
      <wp:cNvGraphicFramePr>
        <a:graphicFrameLocks noChangeAspect="1"/>
      </wp:cNvGraphicFramePr>
      <a:graphic>
        <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
          <pic:pic>
            <pic:nvPicPr>
              <pic:cNvPr id="0" name="{img_name}"/>
              <pic:cNvPicPr/>
            </pic:nvPicPr>
            <pic:blipFill>
              <a:blip r:embed="{rid}"/>
              <a:stretch><a:fillRect/></a:stretch>
            </pic:blipFill>
            <pic:spPr>
              <a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>
              <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
            </pic:spPr>
          </pic:pic>
        </a:graphicData>
      </a:graphic>
    </wp:inline>
  </w:drawing>
</w:r>"""
    return etree.fromstring(xml.encode("utf-8"))


def preprocess_single_docx(src_path, dst_path, split_title_br=True):
    """Collapse sections, convert bare VML picts (outside mc:Fallback), optionally split Title<br/>Sub."""
    with zipfile.ZipFile(src_path, "r") as zin:
        names = zin.namelist()
        data = {n: zin.read(n) for n in names}

    doc = etree.fromstring(data["word/document.xml"])
    body = doc.find(wtag("body"))

    # 1. Collapse intermediate section breaks so Selection.InsertFile creates 1 clean section per paper
    sects_removed = 0
    for p in body.findall(f".//{wtag('p')}"):
        pPr = p.find(wtag("pPr"))
        if pPr is not None and pPr.find(wtag("sectPr")) is not None:
            pPr.remove(pPr.find(wtag("sectPr")))
            sects_removed += 1

    # 2. Convert bare VML <w:pict> images (not inside <mc:Fallback>) to DrawingML
    pict_converted = 0
    docpr_seq = 5000
    for p in body.findall(f".//{wtag('p')}"):
        for r in list(p.findall(wtag("r"))):
            picts = [x for x in r.findall(wtag("pict")) if not is_in_mc_fallback(x)]
            if not picts:
                continue
            for pict in picts:
                im = pict.find(f".//{{{V_NS}}}imagedata")
                if im is None:
                    continue
                rid = im.get(f"{{{R_NS}}}id")
                if not rid:
                    continue
                shape = pict.find(f"{{{V_NS}}}shape")
                style = shape.get("style") if shape is not None else ""
                w_pt = parse_pt_size(style, "width", 300.0)
                h_pt = parse_pt_size(style, "height", 200.0)
                cx, cy = int(w_pt * 12700), int(h_pt * 12700)
                docpr_seq += 1
                new_r = make_drawing_run(rid, cx, cy, docpr_seq, f"ConvertedPict{docpr_seq}")
                p.insert(list(p).index(r), new_r)
                r.remove(pict)
                pict_converted += 1
            if not list(r):
                p.remove(r)

    # 3. Split single first paragraph containing <w:br/> into 2 paragraphs (e.g. Title<br/>Author)
    title_split = False
    if split_title_br:
        p0 = body.find(wtag("p"))
        if p0 is not None and p0.find(f".//{wtag('br')}") is not None:
            segs, cur = [], []
            for ch in list(p0):
                if ch.tag == wtag("pPr"):
                    continue
                if ch.tag == wtag("r") and ch.find(wtag("br")) is not None:
                    before_t = "".join(t.text or "" for t in ch.findall(wtag("t")))
                    if before_t:
                        rc = copy.deepcopy(ch)
                        for b in list(rc.findall(wtag("br"))):
                            rc.remove(b)
                        cur.append(rc)
                    segs.append(cur)
                    cur = []
                else:
                    cur.append(ch)
            segs.append(cur)
            if len(segs) >= 2 and all(any((t.text or "").strip() for el in sg for t in el.findall(wtag("t"))) for sg in segs):
                for sg_i, sg in enumerate(segs):
                    if sg_i == 0:
                        for ch in list(p0):
                            if ch.tag != wtag("pPr"):
                                p0.remove(ch)
                        for el in sg:
                            p0.append(el)
                    else:
                        new_p = etree.Element(wtag("p"))
                        if p0.find(wtag("pPr")) is not None:
                            new_p.append(copy.deepcopy(p0.find(wtag("pPr"))))
                        for el in sg:
                            new_p.append(el)
                        body.insert(list(body).index(p0) + sg_i, new_p)
                title_split = True

    data["word/document.xml"] = etree.tostring(doc, xml_declaration=True, encoding="UTF-8", standalone=True)
    os.makedirs(os.path.dirname(dst_path), exist_ok=True)
    with zipfile.ZipFile(dst_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for n in names:
            if n in data:
                zout.writestr(n, data[n])

    # Collect stats
    fn_cnt = 0
    if "word/footnotes.xml" in data:
        fn_root = etree.fromstring(data["word/footnotes.xml"])
        for f in fn_root.findall(wtag("footnote")):
            if f.get(wtag("type")) in ("separator", "continuationSeparator", "continuationNotice"):
                continue
            if int(f.get(wtag("id")) or "0") < 0:
                continue
            fn_cnt += 1
    frefs = len(body.findall(f".//{wtag('footnoteReference')}"))
    tbls = len(body.findall(f".//{wtag('tbl')}"))
    draws = sum(1 for d in body.findall(f".//{wtag('drawing')}") if d.find(f".//{wtag('txbxContent')}") is None)
    maths = len(body.findall(f".//{{{NS['m']}}}oMath"))
    charts = sum(1 for n in names if "charts/chart" in n)
    revs = len(body.findall(f".//{wtag('ins')}")) + len(body.findall(f".//{wtag('del')}"))
    return {
        "sects_removed": sects_removed,
        "pict_converted": pict_converted,
        "title_split": title_split,
        "footnotes_def": fn_cnt,
        "footnotes_ref": frefs,
        "tables": tbls,
        "drawings": draws,
        "maths": maths,
        "charts": charts,
        "revisions": revs,
    }


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--src-dir", required=True)
    ap.add_argument("--out-dir", required=True)
    ap.add_argument("--order-json", default=None, help="JSON list of exact filenames in target order")
    ap.add_argument("--manifest", default=None, help="Write manifest JSON report path")
    args = ap.parse_args()

    os.makedirs(args.out_dir, exist_ok=True)
    if args.order_json:
        with open(args.order_json, "r", encoding="utf-8") as f:
            raw_list = json.load(f)
        files = [x["file"] if isinstance(x, dict) else x for x in raw_list]
    else:
        files = sorted(
            fn for fn in os.listdir(args.src_dir)
            if os.path.isfile(os.path.join(args.src_dir, fn))
            and fn.lower().endswith((".doc", ".docx"))
            and not fn.startswith("~$")
        )

    # First pass: identify OLE .doc files (including misnamed .docx)
    with tempfile.TemporaryDirectory() as conv_tmp:
        ole_jobs = []
        resolved_src = []
        for idx, fn in enumerate(files, 1):
            fp = os.path.join(args.src_dir, fn)
            with open(fp, "rb") as fb:
                magic = fb.read(8)
            is_ole = magic == OLE_MAGIC or (fn.lower().endswith(".doc") and not zipfile.is_zipfile(fp))
            if is_ole:
                converted = os.path.join(conv_tmp, f"conv_{idx:03d}.docx")
                ole_jobs.append((fp, converted))
                resolved_src.append((idx, fn, converted, True))
            else:
                resolved_src.append((idx, fn, fp, False))

        if ole_jobs:
            print(f"Converting {len(ole_jobs)} OLE .doc file(s) via Word COM...")
            convert_ole_docs_via_com(ole_jobs)

        manifest = []
        for idx, orig_fn, docx_src, was_ole in resolved_src:
            stem = os.path.splitext(orig_fn)[0]
            out_name = f"{idx:02d}_{stem}.docx"
            out_path = os.path.join(args.out_dir, out_name)
            stats = preprocess_single_docx(docx_src, out_path)
            stats["index"] = idx
            stats["source_file"] = orig_fn
            stats["staged_file"] = out_path
            stats["converted_from_ole"] = was_ole
            manifest.append(stats)
            print(
                f"  [{idx:02d}] {orig_fn[:38]:38s} -> fnRefs={stats['footnotes_ref']:3d} "
                f"tbls={stats['tables']} drw={stats['drawings']:2d} pict={stats['pict_converted']} "
                f"ole={was_ole}"
            )

    if args.manifest:
        with open(args.manifest, "w", encoding="utf-8") as f:
            json.dump(manifest, f, ensure_ascii=False, indent=2)
        print(f"Manifest written -> {args.manifest}")


if __name__ == "__main__":
    main()
