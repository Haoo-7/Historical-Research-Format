#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""apply_kaiti_quotes.py — 将 docx 正文中明确指定的「真引文」内文设为楷体。

核心原则（《历史研究》与学术排印惯例）：
- 只有真正的文献/档案/调查/访谈直引才考虑改为楷体；
- 真引文内部还要区分：随文短引/部分引（嵌入正文句子、未引全句/全段）保持宋体，
  只有完整长引句或独立成段引文才改楷体；
- 双引号内的术语、行话、街区/地名、帮派/票据专名、表格/名册栏目名、
  两字评价词及结语回指词**不应**改为楷体；
- 本脚本不做盲目正则批量改楷体，而是先通过 `--list-quotes` 导出全文所有
  双引号片段供 Agent 或人工甄别，再凭 `--quotes <json>` 清单原位修改。

安全保证：
- 仅修改 `word/document.xml` 中匹配引文内文的 `<w:rFonts w:eastAsia="楷体"/>`
  （外层 `“` `”` 弯引号保持原字体，避免楷体引号间距过宽）；
- 其余所有 ZIP 部件（脚注、页眉、页脚、样式、属性、图片等）逐字节原样保留；
- 执行前后强制断言每一段可见文本与脚注引用序列 100% 一致（一字不改）；
- 默认写入 `--out` 新文件，绝不覆盖源文件（仅显式传 `--in-place` 时覆盖）。

用法：
  # 1. 列出全文正文段落中的所有双引号片段（供甄别）
  python -X utf8 apply_kaiti_quotes.py --src paper.docx --list-quotes [--json-out quotes_raw.json]

  # 2. 按已审核清单将真引文内文设为楷体
  python -X utf8 apply_kaiti_quotes.py --src paper.docx --out paper_kaiti.docx --quotes quotes_verified.json
"""
import argparse
import copy
import io
import json
import os
import re
import sys
import zipfile

try:
    from lxml import etree
except ImportError:
    sys.exit("需要安装 lxml：pip install lxml")

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_NS = "http://www.w3.org/XML/1998/namespace"
W = f"{{{W_NS}}}"
RE_QUOTE = re.compile(r"“([^”]+)”")


def _extract_para_tokens(p):
    """Return full visible plain text of direct runs plus footnoteReference markers."""
    out = []
    for child in p:
        if child.tag == f"{W}r":
            for sub in child:
                if sub.tag == f"{W}t":
                    out.append(sub.text or "")
                elif sub.tag == f"{W}footnoteReference":
                    out.append(f"\uE000FN:{sub.get(W + 'id')}\uE001")
    return "".join(out)


def _extract_para_plain_runs(p):
    """Collect direct child runs eligible for splitting (text runs without footnoteReference)."""
    items = []
    full_text = ""
    text_map = []
    for child in list(p):
        if child.tag == f"{W}r" and child.find(f"{W}footnoteReference") is None:
            ts = child.findall(f"{W}t")
            if len(ts) == 1 and len(list(child)) <= 2:
                s = ts[0].text or ""
                items.append(("text", child, s))
                full_text += s
                for off in range(len(s)):
                    text_map.append((len(items) - 1, off))
                continue
        items.append(("other", child, ""))
    return items, full_text, text_map


def _para_is_all_kaiti(p):
    """True when all non-empty text runs in the paragraph already use KaiTi (e.g., 摘要/关键词)."""
    saw = False
    for r in p.findall(f"{W}r"):
        t = r.find(f"{W}t")
        if t is None or not (t.text or "").strip():
            continue
        rf = r.find(f".//{W}rFonts")
        ea = rf.get(f"{W}eastAsia") if rf is not None else ""
        saw = True
        if not ea or "楷" not in ea:
            return False
    return saw


def _make_run_from_template(template_r, text, east_asia=None):
    nr = etree.Element(f"{W}r")
    for k, v in template_r.attrib.items():
        nr.set(k, v)
    old_rpr = template_r.find(f"{W}rPr")
    rpr = copy.deepcopy(old_rpr) if old_rpr is not None else etree.Element(f"{W}rPr")
    if east_asia is not None:
        rf = rpr.find(f"{W}rFonts")
        if rf is None:
            rf = etree.Element(f"{W}rFonts")
            rpr.insert(0, rf)
        rf.set(f"{W}eastAsia", east_asia)
    nr.append(rpr)
    t = etree.SubElement(nr, f"{W}t")
    if text.startswith(" ") or text.endswith(" ") or "  " in text:
        t.set(f"{{{XML_NS}}}space", "preserve")
    t.text = text
    return nr


def _load_targets(quotes_path):
    """Accept JSON list of either:
      - {"para": int|null, "text": "<inner text without outer quotes>"}
      - "<inner text without outer quotes>"
    """
    with io.open(quotes_path, "r", encoding="utf-8") as f:
        raw = json.load(f)
    if not isinstance(raw, list):
        raise ValueError("--quotes JSON 必须是列表")
    targets = []
    for item in raw:
        if isinstance(item, str):
            text = item
            para = None
        elif isinstance(item, dict) and "text" in item:
            text = str(item["text"])
            para = item.get("para")
            if para is not None:
                para = int(para)
        else:
            raise ValueError(f"无法解析清单条目：{item!r}")
        if text.startswith("“") and text.endswith("”") and len(text) >= 2:
            text = text[1:-1]
        if not text:
            raise ValueError("引文条目 text 不能为空")
        targets.append((para, text))
    return targets


def list_quotes(src_path, json_out=None):
    with zipfile.ZipFile(src_path, "r") as z:
        root = etree.fromstring(z.read("word/document.xml"))
    body = root.find(f"{W}body")
    paras = body.findall(f"{W}p")

    entries = []
    for pi, p in enumerate(paras):
        if _para_is_all_kaiti(p):
            continue
        _, full_text, _ = _extract_para_plain_runs(p)
        for m in RE_QUOTE.finditer(full_text):
            inner = m.group(1)
            s = max(0, m.start() - 12)
            e = min(len(full_text), m.end() + 12)
            entries.append({
                "para": pi,
                "length": len(inner),
                "text": inner,
                "context": full_text[s:e],
            })

    if json_out:
        with io.open(json_out, "w", encoding="utf-8") as wf:
            json.dump(entries, wf, ensure_ascii=False, indent=2)
    else:
        for i, ent in enumerate(entries, 1):
            print(f"{i:02d}. [P{ent['para']:02d}] (len={ent['length']:3d}) “{ent['text']}”")
    return len(entries)


def apply_quotes(src_path, out_path, quotes_path, font_name="楷体", keep_outer_quotes=True):
    targets = _load_targets(quotes_path)
    with zipfile.ZipFile(src_path, "r") as zin:
        names = zin.namelist()
        data = {n: zin.read(n) for n in names}

    root = etree.fromstring(data["word/document.xml"])
    body = root.find(f"{W}body")
    paras = body.findall(f"{W}p")

    orig_texts = [_extract_para_tokens(p) for p in paras]

    # Resolve (para, text) matches
    by_para = {}
    search_cursor = {}
    for para_idx, text in targets:
        needle = f"“{text}”"
        if para_idx is not None:
            if para_idx < 0 or para_idx >= len(paras):
                raise RuntimeError(f"段落编号越界：P{para_idx}")
            _, full_text, _ = _extract_para_plain_runs(paras[para_idx])
            start_at = search_cursor.get(para_idx, 0)
            pos = full_text.find(needle, start_at)
            if pos == -1:
                raise RuntimeError(f"在 P{para_idx:02d} 中未找到引文：{needle}")
            search_cursor[para_idx] = pos + len(needle)
            rng = (pos + 1, pos + 1 + len(text)) if keep_outer_quotes else (pos, pos + len(needle))
            by_para.setdefault(para_idx, []).append((rng, text))
        else:
            found = False
            for pi, p in enumerate(paras):
                if _para_is_all_kaiti(p):
                    continue
                _, full_text, _ = _extract_para_plain_runs(p)
                start_at = search_cursor.get(pi, 0)
                pos = full_text.find(needle, start_at)
                if pos != -1:
                    search_cursor[pi] = pos + len(needle)
                    rng = (pos + 1, pos + 1 + len(text)) if keep_outer_quotes else (pos, pos + len(needle))
                    by_para.setdefault(pi, []).append((rng, text))
                    found = True
                    break
            if not found:
                raise RuntimeError(f"在全文正文中未找到引文：{needle}")

    applied_count = 0
    for pi, specs in sorted(by_para.items()):
        p = paras[pi]
        items, _, text_map = _extract_para_plain_runs(p)
        specs.sort(key=lambda x: x[0][0])
        for (a1, b1), (a2, b2) in zip((s[0] for s in specs), (s[0] for s in specs[1:])):
            if b1 > a2:
                raise RuntimeError(f"P{pi:02d} 存在重叠引文区间：({a1},{b1}) vs ({a2},{b2})")

        item_kaiti = {i: [] for i in range(len(items))}
        for (rs, re_), _ in specs:
            applied_count += 1
            for ci in range(rs, re_):
                it_idx, off = text_map[ci]
                lst = item_kaiti[it_idx]
                if lst and lst[-1][1] == off:
                    lst[-1][1] = off + 1
                else:
                    lst.append([off, off + 1])

        ppr = p.find(f"{W}pPr")
        new_children = [ppr] if ppr is not None else []
        for idx, (kind, el, s) in enumerate(items):
            if el is ppr:
                continue
            if kind != "text" or not item_kaiti[idx]:
                new_children.append(el)
                continue
            pos = 0
            for a, b in item_kaiti[idx]:
                if a > pos:
                    new_children.append(_make_run_from_template(el, s[pos:a], east_asia=None))
                new_children.append(_make_run_from_template(el, s[a:b], east_asia=font_name))
                pos = b
            if pos < len(s):
                new_children.append(_make_run_from_template(el, s[pos:], east_asia=None))

        for child in list(p):
            p.remove(child)
        for nc in new_children:
            p.append(nc)

    # Hard assertion: zero text or footnoteReference changes
    new_texts = [_extract_para_tokens(p) for p in paras]
    assert len(orig_texts) == len(new_texts)
    for pi, (ot, nt) in enumerate(zip(orig_texts, new_texts)):
        assert ot == nt, f"TEXT CHANGED IN P{pi:02d}!"

    data["word/document.xml"] = etree.tostring(
        root, xml_declaration=True, encoding="UTF-8", standalone="yes"
    )
    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    tmp = out_path + ".tmp"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for n in names:
            zout.writestr(n, data[n])
    os.replace(tmp, out_path)
    print(f"apply_kaiti_quotes ok: {out_path} (applied={applied_count}, font={font_name})")
    return applied_count


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser(description="将 docx 中已甄别的真引文设为楷体（不改动原文）")
    ap.add_argument("--src", required=True, help="源 docx 路径（默认只读）")
    ap.add_argument("--list-quotes", action="store_true", help="列出全文双引号片段供人工/Agent 甄别")
    ap.add_argument("--json-out", help="配合 --list-quotes 将列表写入 JSON")
    ap.add_argument("--quotes", help="已审核的真引文 JSON 清单路径")
    ap.add_argument("--out", help="输出 docx 路径")
    ap.add_argument("--in-place", action="store_true", help="显式允许覆盖源文件")
    ap.add_argument("--font", default="楷体", help="引文字体（默认：楷体）")
    ap.add_argument("--include-quotes-marks", action="store_true", help="连同外层弯引号一并设为楷体")
    args = ap.parse_args()

    if args.list_quotes:
        list_quotes(args.src, json_out=args.json_out)
        return
    if not args.quotes:
        sys.exit("请指定 --list-quotes 或 --quotes <json>")
    out = args.src if args.in_place else args.out
    if not out:
        sys.exit("请指定 --out <输出.docx>（或显式传 --in-place）")
    if os.path.abspath(out) == os.path.abspath(args.src) and not args.in_place:
        sys.exit("拒绝覆盖源文件；请指定新的 --out 路径或显式传 --in-place")
    apply_quotes(
        args.src,
        out,
        args.quotes,
        font_name=args.font,
        keep_outer_quotes=not args.include_quotes_marks,
    )


if __name__ == "__main__":
    main()
