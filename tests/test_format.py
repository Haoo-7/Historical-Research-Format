#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""合成最小论文 docx，回归测试 format_docx.py + verify_docx.py。
运行：python tests/test_format.py   （纯标准库，无外部依赖）
"""
import os, re, subprocess, sys, tempfile, zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
FMT = os.path.join(HERE, "..", "scripts", "format_docx.py")
VER = os.path.join(HERE, "..", "scripts", "verify_docx.py")

CT = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      '<Default Extension="xml" ContentType="application/xml"/>'
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
      '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
      '</Types>')
RELS = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        '</Relationships>')
DOC_RELS = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
            '</Relationships>')
STYLES = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
          '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
          '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:eastAsia="等线"/>'
          '<w:sz w:val="21"/></w:rPr></w:rPrDefault></w:docDefaults>'
          '<w:style w:type="paragraph" w:default="1" w:styleId="a"><w:name w:val="Normal"/></w:style>'
          '</w:styles>')
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'


def p(text, sz=21):
    return ('<w:p><w:pPr><w:spacing w:line="240" w:lineRule="auto"/></w:pPr>'
            '<w:r><w:rPr><w:rFonts w:ascii="Calibri" w:eastAsia="等线"/><w:sz w:val="%d"/></w:rPr>'
            '<w:t xml:space="preserve">%s</w:t></w:r></w:p>' % (sz, text))


def fn_ref(fid):
    return ('<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr>'
            '<w:footnoteReference w:id="%d"/></w:r>' % fid)


def build_docx(path, inline=False):
    body = [p("合成测试论文标题——以某问题为中心", 32),
            p("合成大学 测试作者"),
            p("摘要：这是一段合成摘要，用于验证标签与内容的字体拆分。"),
            p("关键词：合成 测试 排版"),
            p("一、合成问题缘起"),
            p("（一）学术史回顾"),
            p("1、早期研究"),
            p("这是正文第一段。" + "论述内容。" * 30 + ("[^1]" if inline else "")),
            p("这是正文第二段。" + "更多论述。" * 30 + ("[^2]" if inline else "")),
            p("二、结论"),
            p("结  语"),
            p("综上，合成结论成立。")]
    if not inline:
        body[7] = body[7][:-len("</w:p>")] + fn_ref(1) + "</w:p>"
        body[8] = body[8][:-len("</w:p>")] + fn_ref(2) + "</w:p>"
    else:
        body += [p("注释："), p("[1] 合成作者：《合成书》，北京：合成出版社，2020年，第1页。"),
                 p("[2] 合成作者：《合成论文》，《合成期刊》2021年第2期，第2-3页。")]
    doc = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
           '<w:document %s><w:body>%s'
           '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
           '<w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800"/>'
           '</w:sectPr></w:body></w:document>' % (W, "".join(body)))
    fn = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
          '<w:footnotes %s>'
          '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
          '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
          '<w:footnote w:id="1"><w:p><w:r><w:t>[</w:t></w:r><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r><w:r><w:t>]</w:t></w:r>'
          '<w:r><w:t xml:space="preserve"> 合成作者：《合成书》，北京：合成出版社，2020年，第1页。</w:t></w:r></w:p></w:footnote>'
          '<w:footnote w:id="2"><w:p><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r>'
          '<w:r><w:t xml:space="preserve"> []合成作者：《合成论文》，《合成期刊》2021年第2期，页2-3。</w:t></w:r></w:p></w:footnote>'
          '</w:footnotes>' % W)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", CT)
        z.writestr("_rels/.rels", RELS)
        z.writestr("word/_rels/document.xml.rels", DOC_RELS)
        z.writestr("word/styles.xml", STYLES)
        z.writestr("word/document.xml", doc)
        if not inline:
            z.writestr("word/footnotes.xml", fn)
    return doc


def build_front_docx(path):
    """前置结构变体：副标题年份段 + 单位/姓名两行署名 + 【摘要】 + 独立摘要标签 + 无编号标题"""
    body = [p("合成前置结构论文", 32),
            p("（1644—1911）"),
            p("合成大学"),
            p("测试作者"),
            p("【摘要】：合成摘要内容，验证方括号标签。"),
            p("【关键词】：合成；测试"),
            p("摘  要"),
            p("这是独立标签后的摘要内容段。" + "摘要论述。" * 20),
            p("关键词：合成 前置"),
            p("引　言"),
            p("引言正文。" + "论述。" * 30),
            p("汉代中原的联珠纹"),
            p("小节正文。" + "论述。" * 30),
            p("图 1 合成图题"),
            p("结  语"),
            p("综上成立。")]
    doc = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
           '<w:document %s><w:body>%s'
           '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
           '<w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800"/>'
           '</w:sectPr></w:body></w:document>' % (W, "".join(body)))
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", CT)
        z.writestr("_rels/.rels", RELS)
        z.writestr("word/_rels/document.xml.rels", DOC_RELS)
        z.writestr("word/styles.xml", STYLES)
        z.writestr("word/document.xml", doc)


def run(script, *args):
    r = subprocess.run([sys.executable, script, *args], capture_output=True, text=True,
                       encoding="utf-8", errors="replace")
    return r


def main():
    failures = []
    with tempfile.TemporaryDirectory() as td:
        for inline in (False, True):
            tag = "夹注" if inline else "真脚注"
            src = os.path.join(td, "syn_%s.docx" % tag)
            out = os.path.join(td, "syn_%s_out.docx" % tag)
            build_docx(src, inline=inline)
            r = run(FMT, src, out, "--header", "合成史学论坛")
            if r.returncode != 0:
                failures.append("%s: format 退出码 %d\n%s" % (tag, r.returncode, r.stderr))
                continue
            v = run(VER, out, "--header", "合成史学论坛", "--expect-footnotes", "2",
                    "--expect-author")
            if v.returncode != 0:
                failures.append("%s: verify 未过\n%s" % (tag, v.stdout))
            with zipfile.ZipFile(out) as z:
                doc = z.read("word/document.xml").decode("utf-8")
                fn = z.read("word/footnotes.xml").decode("utf-8") if "word/footnotes.xml" in z.namelist() else ""
            for must in ("合成测试论文标题", "合成大学 测试作者", "这是一段合成摘要"):
                if must not in doc:
                    failures.append("%s: 正文内容丢失 %r" % (tag, must))
            if "合成作者：《合成书》" not in fn:
                failures.append("%s: 脚注内容丢失" % tag)
            if not inline and ("[]合成" in fn or "页2-3" in fn or "第2-3页" not in fn):
                failures.append("真脚注: 引证格式归一失败（[]前缀/页码记法）")
            if not inline:
                m1 = re.search(r'<w:footnote w:id="1">(.*?)</w:footnote>', fn, re.S)
                t1 = "".join(re.findall(r"<w:t[^>]*>([^<]*)</w:t>", m1.group(1)))
                if "[" in t1 or "]" in t1:
                    failures.append("真脚注: [①]包裹括号未去除")
            if inline:
                if "[^1]" in doc or "[^2]" in doc:
                    failures.append("夹注: 正文夹注未清除")
                if fn.count("<w:footnote ") != 4:  # -1/0 separator + 2 条
                    failures.append("夹注: 脚注条目数异常")
            # 源文件未被改动
            with zipfile.ZipFile(src) as zs:
                if "footer_forum" in "".join(zs.namelist()):
                    failures.append("%s: 源文件被改动" % tag)
        # 前置结构变体
        src = os.path.join(td, "syn_front.docx")
        out = os.path.join(td, "syn_front_out.docx")
        build_front_docx(src)
        r = run(FMT, src, out, "--h1-text", "汉代中原的联珠纹")
        if r.returncode != 0:
            failures.append("前置: format 退出码 %d\n%s" % (r.returncode, r.stderr))
        else:
            import json
            rep = json.loads(r.stdout)
            c = rep["restyled"]
            expect = {"subtitle": 1, "author": 2, "meta": 4, "meta_content": 1,
                      "h1": 3, "caption": 1}
            for k, v in expect.items():
                if c[k] != v:
                    failures.append("前置: %s=%d 期望 %d" % (k, c[k], v))
            if rep.get("author_texts") != ["合成大学", "测试作者"]:
                failures.append("前置: 署名识别错误 %s" % rep.get("author_texts"))
            v = run(VER, out, "--expect-author")
            if v.returncode != 0:
                failures.append("前置: verify 未过\n%s" % v.stdout)

        # WPS id=0 脚注 + [日] 保护 + 奇偶页页眉
        src_wps = os.path.join(td, "syn_wps_id0.docx")
        out_wps = os.path.join(td, "syn_wps_id0_out.docx")
        doc_wps = build_docx(src_wps, inline=False)
        fn_wps = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:footnotes %s>'
            '<w:footnote w:type="separator" w:id="220"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
            '<w:footnote w:type="continuationSeparator" w:id="221"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
            '<w:footnote w:id="0"><w:p><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r>'
            '<w:r><w:t xml:space="preserve"> [日]夫马进：《中国善会善堂史研究》，页12-15。</w:t></w:r></w:p></w:footnote>'
            '<w:footnote w:id="1"><w:p><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r>'
            '<w:r><w:t xml:space="preserve"> 藏经第347页中栏。</w:t></w:r></w:p></w:footnote>'
            '</w:footnotes>' % W
        )
        with zipfile.ZipFile(src_wps, "w", zipfile.ZIP_DEFLATED) as zw:
            zw.writestr("[Content_Types].xml", CT)
            zw.writestr("_rels/.rels", RELS)
            zw.writestr("word/_rels/document.xml.rels", DOC_RELS)
            zw.writestr("word/styles.xml", STYLES)
            zw.writestr("word/settings.xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings %s/>' % W)
            zw.writestr("word/document.xml", doc_wps.replace('w:footnoteReference w:id="2"', 'w:footnoteReference w:id="0"'))
            zw.writestr("word/footnotes.xml", fn_wps)
        rw = run(FMT, src_wps, out_wps, "--header-odd", "测试论文集", "--header-even", "暨南大学第三届本科生史学论坛")
        if rw.returncode != 0:
            failures.append("WPS_id0: format 退出码 %d\n%s" % (rw.returncode, rw.stderr))
        else:
            vw = run(
                VER, out_wps,
                "--header-odd", "测试论文集", "--header-even", "暨南大学第三届本科生史学论坛",
                "--expect-footnotes", "2", "--expect-author",
            )
            if vw.returncode != 0:
                failures.append("WPS_id0: verify 未过\n%s" % vw.stdout)
            with zipfile.ZipFile(out_wps) as zw2:
                fn_out = zw2.read("word/footnotes.xml").decode("utf-8")
                if "[日]夫马进" not in fn_out or "第12-15页" not in fn_out or "347页中栏" not in fn_out:
                    failures.append("WPS_id0: id=0脚注归一或[日]/藏经保护失败")

        # 楷体引文保留与负面边界测试（format_docx + format_collection）
        src_k = os.path.join(td, "syn_kaiti.docx")
        out_k = os.path.join(td, "syn_kaiti_out.docx")
        st_k = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:eastAsia="等线"/>'
            '<w:sz w:val="21"/></w:rPr></w:rPrDefault></w:docDefaults>'
            '<w:style w:type="paragraph" w:default="1" w:styleId="a"><w:name w:val="Normal"/></w:style>'
            '<w:style w:type="paragraph" w:styleId="QuoteStyle"><w:basedOn w:val="a"/>'
            '<w:pPr><w:ind w:left="420" w:leftChars="200" w:right="420" w:rightChars="200"/></w:pPr>'
            '<w:rPr><w:rFonts w:eastAsia="楷体_GB2312"/></w:rPr></w:style>'
            '</w:styles>'
        )
        p_h1_k = (
            '<w:p><w:r><w:rPr><w:rFonts w:eastAsia="楷体"/></w:rPr>'
            '<w:t>一、误用楷体的标题</w:t></w:r></w:p>'
        )
        p_bq_1 = (
            '<w:p><w:pPr><w:ind w:left="420" w:leftChars="200" w:right="420" w:rightChars="200" w:firstLine="480" w:firstLineChars="200"/></w:pPr>'
            '<w:r><w:rPr><w:rFonts w:eastAsia="Kaiti SC Regular"/></w:rPr>'
            '<w:t>这是原文带左右缩进的整段楷体引文。</w:t></w:r></w:p>'
        )
        p_bq_style = (
            '<w:p><w:pPr><w:pStyle w:val="QuoteStyle"/></w:pPr>'
            '<w:r><w:t>这是通过样式继承楷体且无首行缩进的录文段。</w:t></w:r></w:p>'
        )
        p_inline_mix = (
            '<w:p>'
            '<w:r><w:rPr><w:rFonts w:eastAsia="宋体"/></w:rPr><w:t>作者写道：“宋体双引号不应变楷体”，而史料记载</w:t></w:r>'
            '<w:r><w:rPr><w:rFonts w:eastAsia="方正楷体_GBK"/></w:rPr><w:t>“此句原文为楷体引文”</w:t></w:r>'
            '<w:r><w:rPr><w:rFonts w:eastAsia="宋体"/></w:rPr><w:t>[^1]。</w:t></w:r>'
            '</w:p>'
        )
        p_cs_neg = (
            '<w:p><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体" w:cs="楷体"/></w:rPr>'
            '<w:t>“仅w:cs为楷体的宋体双引号段落不应变成楷体。”</w:t></w:r></w:p>'
        )
        body_k = [
            p("合成楷体引文测试", 32),
            p("合成大学 测试作者"),
            p("摘要：测试摘要。"),
            p("关键词：楷体"),
            p_h1_k,
            p_bq_1,
            p_bq_style,
            p_inline_mix,
            p_cs_neg,
            p("注释："),
            p("[1] 测试注释，第5页。"),
        ]
        doc_k = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:document %s><w:body>%s'
            '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
            '<w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800"/>'
            '</w:sectPr></w:body></w:document>' % (W, "".join(body_k))
        )
        with zipfile.ZipFile(src_k, "w", zipfile.ZIP_DEFLATED) as zk:
            zk.writestr("[Content_Types].xml", CT)
            zk.writestr("_rels/.rels", RELS)
            zk.writestr("word/_rels/document.xml.rels", DOC_RELS)
            zk.writestr("word/styles.xml", st_k)
            zk.writestr("word/document.xml", doc_k)
        rk = run(FMT, src_k, out_k, "--header", "合成史学论坛")
        if rk.returncode != 0:
            failures.append("KaiTi: format 退出码 %d\n%s" % (rk.returncode, rk.stderr))
        else:
            vk = run(VER, out_k, "--header", "合成史学论坛", "--expect-footnotes", "1",
                     "--expect-kaiti-quotes", "3", "--expect-author")
            if vk.returncode != 0:
                failures.append("KaiTi: verify 未过\n%s" % vk.stdout)
            with zipfile.ZipFile(out_k) as zk2:
                d_out = zk2.read("word/document.xml").decode("utf-8")
                ps_out = re.findall(r"<w:p\b[^>]*>.*?</w:p>", d_out, re.S)
                def find_p(sub):
                    return next((x for x in ps_out if sub in x), "")
                ph1 = find_p("误用楷体的标题")
                pbq1 = find_p("这是原文带左右缩进")
                pbqs = find_p("通过样式继承楷体")
                pmix = find_p("宋体双引号不应变楷体")
                pneg = find_p("仅w:cs为楷体")
                if 'w:eastAsia="黑体"' not in ph1 or 'w:eastAsia="楷体"' in ph1:
                    failures.append("KaiTi: 标题应转为黑体而非保留楷体")
                if 'w:eastAsia="楷体"' not in pbq1 or 'w:left="480"' not in pbq1 or 'w:right="480"' not in pbq1 or 'w:firstLine="480"' not in pbq1:
                    failures.append("KaiTi: 整段楷体引文缩进或字体未保留: %s" % pbq1[:180])
                if 'w:eastAsia="楷体"' not in pbqs or 'w:left="480"' not in pbqs or 'w:firstLine="0"' not in pbqs:
                    failures.append("KaiTi: pStyle继承楷体录文或零首行缩进失败: %s" % pbqs[:180])
                runs_mix = re.findall(r"<w:r\b[^>]*>.*?</w:r>", pmix, re.S)
                mix_map = [("".join(re.findall(r"<w:t[^>]*>([^<]*)</w:t>", rx)), rx) for rx in runs_mix]
                r_song = next((rx for tx, rx in mix_map if "宋体双引号" in tx), "")
                r_kai = next((rx for tx, rx in mix_map if "此句原文为楷体引文" in tx), "")
                if 'w:eastAsia="宋体"' not in r_song or 'w:eastAsia="楷体"' not in r_kai:
                    failures.append("KaiTi: 夹注混合段落楷体/宋体双引号区分失败: song=%s kai=%s" % (r_song[:120], r_kai[:120]))
                if 'w:eastAsia="楷体"' in pneg or 'w:eastAsia="宋体"' not in pneg:
                    failures.append("KaiTi: w:cs=楷体 误判为楷体")

        # format_collection 楷体保留测试
        FC = os.path.join(HERE, "..", "scripts", "format_collection.py")
        VC = os.path.join(HERE, "..", "scripts", "verify_collection.py")
        if os.path.exists(FC) and os.path.exists(VC):
            src_fc = os.path.join(td, "syn_col_kaiti.docx")
            out_fc = os.path.join(td, "syn_col_kaiti_out.docx")
            col_paras = [
                '<w:p><w:r><w:t>凡例</w:t></w:r></w:p>',
                '<w:p><w:r><w:t>一、测试凡例。</w:t></w:r></w:p>',
                '<w:p><w:pPr><w:sectPr/></w:pPr></w:p>',
                p("合册楷体测试论文", 32),
                p("测试大学 李四"),
                p("摘要：测试合册摘要。"),
                p("关键词：合册 楷体"),
                p_h1_k,
                p_bq_1,
                p_bq_style,
                (
                    '<w:p>'
                    '<w:r><w:rPr><w:rFonts w:eastAsia="宋体"/></w:rPr><w:t>正文包含“宋体双引号”与</w:t></w:r>'
                    '<w:r><w:rPr><w:rFonts w:eastAsia="Kaiti SC"/></w:rPr><w:t>“楷体行内引文”</w:t></w:r>'
                    '<w:r><w:rPr><w:rFonts w:eastAsia="宋体"/></w:rPr><w:t>。</w:t></w:r>'
                    '</w:p>'
                ),
                p_cs_neg,
            ]
            doc_col = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<w:document %s><w:body>%s'
                '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
                '<w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800"/>'
                '</w:sectPr></w:body></w:document>' % (W, "".join(col_paras))
            )
            with zipfile.ZipFile(src_fc, "w", zipfile.ZIP_DEFLATED) as zc:
                zc.writestr("[Content_Types].xml", CT)
                zc.writestr("_rels/.rels", RELS)
                zc.writestr("word/_rels/document.xml.rels", DOC_RELS)
                zc.writestr("word/styles.xml", st_k)
                zc.writestr("word/settings.xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings %s/>' % W)
                zc.writestr("word/document.xml", doc_col)
            rfc = run(FC, "--src", src_fc, "--out", out_fc, "--odd-header", "测试论文集")
            if rfc.returncode != 0:
                failures.append("ColKaiTi: format_collection 失败\n%s" % rfc.stderr)
            else:
                with zipfile.ZipFile(out_fc) as zc2:
                    d_fc = zc2.read("word/document.xml").decode("utf-8")
                    ps_fc = re.findall(r"<w:p\b[^>]*>.*?</w:p>", d_fc, re.S)
                    def find_pfc(sub):
                        return next((x for x in ps_fc if sub in x), "")
                    if 'w:eastAsia="黑体"' not in find_pfc("误用楷体的标题") or 'w:eastAsia="楷体"' in find_pfc("误用楷体的标题"):
                        failures.append("ColKaiTi: 标题未强制黑体")
                    fc_bq1 = find_pfc("这是原文带左右缩进")
                    if 'w:eastAsia="楷体"' not in fc_bq1 or 'w:left="480"' not in fc_bq1 or 'w:right="480"' not in fc_bq1 or 'w:firstLine="480"' not in fc_bq1:
                        failures.append("ColKaiTi: 独立楷体引文段失败")
                    fc_bqs = find_pfc("通过样式继承楷体")
                    if 'w:eastAsia="楷体"' not in fc_bqs or 'w:left="480"' not in fc_bqs or 'w:firstLine="0"' not in fc_bqs:
                        failures.append("ColKaiTi: pStyle继承楷体引文失败")
                    fc_mix = find_pfc("楷体行内引文")
                    rm_fc = [("".join(re.findall(r"<w:t[^>]*>([^<]*)</w:t>", rx)), rx) for rx in re.findall(r"<w:r\b[^>]*>.*?</w:r>", fc_mix, re.S)]
                    if 'w:eastAsia="宋体"' not in next((rx for tx, rx in rm_fc if "宋体双引号" in tx), "") or 'w:eastAsia="楷体"' not in next((rx for tx, rx in rm_fc if "楷体行内引文" in tx), ""):
                        failures.append("ColKaiTi: 行内楷体/宋体双引号混合失败")
                    if 'w:eastAsia="楷体"' in find_pfc("仅w:cs为楷体"):
                        failures.append("ColKaiTi: w:cs=楷体 误判")

            # 合册楷体、摘要去粗、SEQ 冻结与浮动图去浮测试 + 成品封面/封底/目录凡例双面布局测试
            cov_png = os.path.join(td, "cov.png")
            back_png = os.path.join(td, "back.png")
            import zlib, struct
            def _mini_png(rgb):
                raw = b"\x00" + bytes(rgb)
                def ck(tag, data):
                    c = zlib.crc32(tag + data) & 0xffffffff
                    return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", c)
                return b"\x89PNG\r\n\x1a\n" + ck(b"IHDR", struct.pack(">IIBBBBB", 1, 1, 8, 2, 0, 0, 0)) + ck(b"IDAT", zlib.compress(raw)) + ck(b"IEND", b"")
            mini_png_bytes = _mini_png((20, 40, 80))
            with open(cov_png, "wb") as fp:
                fp.write(mini_png_bytes)
            with open(back_png, "wb") as fp:
                fp.write(mini_png_bytes)
            W_FULL = (
                'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
                'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"'
            )
            p_abs_b = '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>摘要：</w:t></w:r><w:r><w:t>加粗摘要标签测试。</w:t></w:r></w:p>'
            p_kw_b = '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>关键词：</w:t></w:r><w:r><w:t>测试；去粗</w:t></w:r></w:p>'
            p_float = (
                '<w:p><w:r><w:t>正文文字紧邻浮动图。</w:t></w:r>'
                '<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" '
                'relativeHeight="251658240" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'
                '<wp:simplePos x="0" y="0"/>'
                '<wp:positionH relativeFrom="column"><wp:posOffset>100000</wp:posOffset></wp:positionH>'
                '<wp:positionV relativeFrom="paragraph"><wp:posOffset>100000</wp:posOffset></wp:positionV>'
                '<wp:extent cx="1000000" cy="1000000"/><wp:wrapSquare wrapText="bothSides"/>'
                '<wp:docPr id="50" name="f1"/><wp:cNvGraphicFramePr/><a:graphic>'
                '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
                '<pic:pic><pic:nvPicPr><pic:cNvPr id="51" name="f1"/><pic:cNvPicPr/></pic:nvPicPr>'
                '<pic:blipFill><a:blip r:embed="rIdImg1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
                '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1000000" cy="1000000"/></a:xfrm>'
                '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>'
                '</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>'
                '<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" '
                'relativeHeight="251658241" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'
                '<wp:simplePos x="0" y="0"/>'
                '<wp:positionH relativeFrom="column"><wp:posOffset>100000</wp:posOffset></wp:positionH>'
                '<wp:positionV relativeFrom="paragraph"><wp:posOffset>1200000</wp:posOffset></wp:positionV>'
                '<wp:extent cx="1000000" cy="215900"/><wp:wrapNone/>'
                '<wp:docPr id="52" name="tb1"/><wp:cNvGraphicFramePr/><a:graphic>'
                '<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
                '<w:txbxContent><w:p><w:r><w:t>图 </w:t></w:r>'
                '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                '<w:r><w:instrText xml:space="preserve"> SEQ 图 \\* ARABIC </w:instrText></w:r>'
                '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r>'
                '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
                '<w:r><w:t xml:space="preserve"> 合成浮动图题“</w:t></w:r>'
                '<w:r><w:sym w:font="Wingdings 2" w:char="00A3"/></w:r>'
                '<w:r><w:t>夫人印”</w:t></w:r></w:p></w:txbxContent>'
                '</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>'
            )
            p_second_img = (
                '<w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">'
                '<wp:extent cx="900000" cy="500000"/><wp:docPr id="53" name="f2"/><wp:cNvGraphicFramePr/>'
                '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
                '<pic:pic><pic:nvPicPr><pic:cNvPr id="54" name="f2"/><pic:cNvPicPr/></pic:nvPicPr>'
                '<pic:blipFill><a:blip r:embed="rIdImg1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
                '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="900000" cy="500000"/></a:xfrm>'
                '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>'
                '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>'
            )
            p_inline_img = (
                '<w:p><w:r><w:t>正文行内切图</w:t></w:r>'
                '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">'
                '<wp:extent cx="200000" cy="250000"/><wp:docPr id="55" name="f3"/><wp:cNvGraphicFramePr/>'
                '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
                '<pic:pic><pic:nvPicPr><pic:cNvPr id="56" name="f3"/><pic:cNvPicPr/></pic:nvPicPr>'
                '<pic:blipFill><a:blip r:embed="rIdImg1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
                '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="200000" cy="250000"/></a:xfrm>'
                '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>'
                '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r><w:r><w:t>效果测试。</w:t></w:r></w:p>'
            )
            p_tbl_below = (
                '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>栏一</w:t></w:r></w:p></w:tc></w:tr>'
                '<w:tr><w:tc><w:p><w:r><w:t>值一</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
            )
            p_tbl_cap = '<w:p><w:r><w:t>表 1 测试表题置上</w:t></w:r></w:p>'
            p_en_t = '<w:p><w:r><w:t>The test English abstract title</w:t></w:r></w:p>'
            p_en_a = '<w:p><w:r><w:t>Abstract: Summary text here.</w:t></w:r></w:p>'
            p_fn_holder = (
                '<w:p><w:bookmarkStart w:id="91" w:name="_RefValidBm"/><w:r><w:t>见前注</w:t></w:r>'
                '<w:bookmarkEnd w:id="91"/><w:hyperlink r:id="rIdExtHl"/><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr>'
                '<w:footnoteReference w:id="1"/></w:r>'
                '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                '<w:r><w:instrText xml:space="preserve"> NOTEREF _RefMissingBody \\h </w:instrText></w:r>'
                '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>①</w:t></w:r>'
                '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
                '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                '<w:r><w:instrText xml:space="preserve"> REF _RefValidBm \\h </w:instrText></w:r>'
                '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>见前注</w:t></w:r>'
                '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
            )
            col_book_paras = list(col_paras)
            col_book_paras[5] = p_abs_b
            col_book_paras[6] = p_kw_b
            col_book_paras.extend([p_fn_holder, p_float, p_second_img, p_inline_img, p_tbl_below, p_tbl_cap, p_en_t, p_en_a])
            fn_book = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<w:footnotes %s>'
                '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
                '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
                '<w:footnote w:id="1"><w:p><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r>'
                '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                '<w:r><w:instrText xml:space="preserve"> REF _Ref999999999 \\h \\* MERGEFORMAT </w:instrText></w:r>'
                '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>《范阳卢氏女子殁后记》，吴钢主编\ue5d2\ue5cf</w:t></w:r>'
                '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
                '<w:r><w:t>；</w:t></w:r>'
                '<w:fldSimple w:instr=" REF _Ref888888888 \\h "><w:r><w:t>《旧唐书》</w:t></w:r></w:fldSimple>'
                '</w:p></w:footnote></w:footnotes>' % W
            )
            src_book = os.path.join(td, "syn_col_book_src.docx")
            with zipfile.ZipFile(src_book, "w", zipfile.ZIP_DEFLATED) as zbs:
                ct_extra = '<Default Extension="png" ContentType="image/png"/>'
                if "/word/footnotes.xml" not in CT:
                    ct_extra += '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>'
                ct_png = CT.replace("</Types>", ct_extra + "</Types>")
                dr_extra = (
                    '<Relationship Id="rIdImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/fig1.png"/>'
                    '<Relationship Id="rIdExtHl" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com" TargetMode="External"/>'
                )
                if "/footnotes" not in DOC_RELS:
                    dr_extra += '<Relationship Id="rIdFnTest" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>'
                dr_img = DOC_RELS.replace("</Relationships>", dr_extra + "</Relationships>")
                doc_b = (
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<w:document %s><w:body>%s'
                    '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
                    '<w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800"/>'
                    '</w:sectPr></w:body></w:document>' % (W_FULL, "".join(col_book_paras))
                )
                zbs.writestr("[Content_Types].xml", ct_png)
                zbs.writestr("_rels/.rels", RELS)
                zbs.writestr("word/_rels/document.xml.rels", dr_img)
                zbs.writestr("word/styles.xml", st_k)
                zbs.writestr("word/settings.xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings %s/>' % W)
                zbs.writestr("word/media/fig1.png", mini_png_bytes)
                zbs.writestr("word/footnotes.xml", fn_book)
                zbs.writestr("word/document.xml", doc_b)
            out_book = os.path.join(td, "syn_col_book.docx")
            rb = run(FC, "--src", src_book, "--out", out_book, "--odd-header", "测试论文集",
                     "--cover-image", cov_png, "--back-image", back_png)
            if rb.returncode != 0:
                failures.append("ColBook: format_collection --cover-image 失败\n%s" % rb.stderr)
            else:
                vb = run(VC, out_book, "--odd-header", "测试论文集", "--expect-papers", "1",
                         "--expect-footnotes", "1", "--expect-tables", "1", "--expect-drawings", "3",
                         "--expect-cover", "--expect-kaiti-body-paras", "3")
                if vb.returncode != 0:
                    failures.append("ColBook: verify_collection --expect-cover 失败\n%s\n%s" % (vb.stdout, vb.stderr))
                with zipfile.ZipFile(out_book) as zb:
                    names = set(zb.namelist())
                    doc_bk = zb.read("word/document.xml").decode("utf-8")
                    fn_bk = zb.read("word/footnotes.xml").decode("utf-8")
                    if "word/media/cover_forum.png" not in names or "word/media/back_forum.png" not in names:
                        failures.append("ColBook: 封面/封底图片未嵌入 media/")
                    if doc_bk.count("<w:sectPr") != 6:
                        failures.append("ColBook: 1篇短目录合册应有6节(Cover,Blank,TOC+Fanli,DuplexBlank,Paper1,BackCover)")
                    if "<wp:inline" not in doc_bk or "合成浮动图题“\u25a1夫人印”" not in doc_bk or "SEQ" in doc_bk:
                        failures.append("ColBook: 浮动图内联转换、SEQ 冻结或 <w:sym> 缺字保留失败")
                    if (
                        "《范阳卢氏女子殁后记》，吴钢主编" not in fn_bk
                        or "《旧唐书》" not in fn_bk
                        or "_Ref999999999" in fn_bk
                        or "_Ref888888888" in fn_bk
                        or "_RefMissingBody" in doc_bk
                        or "REF _RefValidBm" not in doc_bk
                        or "rIdExtHl" in doc_bk
                        or "\ue5d2" in fn_bk
                    ):
                        failures.append("ColBook: 孤立 REF/NOTEREF 冻结、空超链接清理或 CNKI PUA 过滤失败")
                    if "表 1 测试表题置上" not in doc_bk or doc_bk.index("表 1 测试表题置上") > doc_bk.index("<w:tbl"):
                        failures.append("ColBook: 表下题注未置表上")
                    if 'w:lineRule="atLeast"' not in doc_bk or '<w:keepLines/>' not in doc_bk:
                        failures.append("ColBook: 题注 keepLines 或行内切图 atLeast 行距未生效")
        # v0.4.0: strict_check_docx.py + CT_PPr order + apply_kaiti_quotes.py
        AK = os.path.join(HERE, "..", "scripts", "apply_kaiti_quotes.py")
        SC = os.path.join(HERE, "..", "scripts", "strict_check_docx.py")
        src_q = os.path.join(td, "syn_quotes.docx")
        fmt_q = os.path.join(td, "syn_quotes_fmt.docx")
        out_q = os.path.join(td, "syn_quotes_kaiti.docx")
        q_json = os.path.join(td, "quotes.json")
        body_q = [
            p("引文楷体回归测试", 32),
            p("摘要：这里有“四永一升平”保持摘要楷体。"),
            p("关键词：引文；楷体"),
            p("一、引言"),
            p("当地所谓“侨批”，并非“住址”栏所填。志书称：“批局业务历来利得颇微”，又载：“国内乡村无门牌。”"),
        ]
        doc_q = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                 '<w:document %s><w:body>%s'
                 '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
                 '<w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800"/>'
                 '</w:sectPr></w:body></w:document>' % (W, "".join(body_q)))
        with zipfile.ZipFile(src_q, "w", zipfile.ZIP_DEFLATED) as zq:
            zq.writestr("[Content_Types].xml", CT)
            zq.writestr("_rels/.rels", RELS)
            zq.writestr("word/_rels/document.xml.rels", DOC_RELS)
            zq.writestr("word/styles.xml", STYLES)
            zq.writestr("word/document.xml", doc_q)
        rf = run(FMT, src_q, fmt_q)
        if rf.returncode != 0:
            failures.append("v0.4.0: format_docx 失败\n%s" % rf.stderr)
        else:
            sc1 = run(SC, fmt_q)
            if sc1.returncode != 0:
                failures.append("v0.4.0: format_docx 产物未通过 strict_check_docx\n%s" % sc1.stdout)
            import json as _json
            with open(q_json, "w", encoding="utf-8") as qf:
                _json.dump([
                    {"para": 4, "text": "批局业务历来利得颇微"},
                    {"para": 4, "text": "国内乡村无门牌。"},
                ], qf, ensure_ascii=False)
            ra = run(AK, "--src", fmt_q, "--out", out_q, "--quotes", q_json)
            if ra.returncode != 0:
                failures.append("v0.4.0: apply_kaiti_quotes 失败\n%s\n%s" % (ra.stdout, ra.stderr))
            else:
                sc2 = run(SC, out_q)
                if sc2.returncode != 0:
                    failures.append("v0.4.0: apply_kaiti_quotes 产物未通过 strict_check_docx\n%s" % sc2.stdout)
                with zipfile.ZipFile(out_q) as zqo:
                    d_q = zqo.read("word/document.xml").decode("utf-8")
                    # Verify verbatim quote texts are KaiTi while non-quote terms remain SongTi
                    if 'w:eastAsia="楷体"' not in d_q or "批局业务历来利得颇微" not in d_q:
                        failures.append("v0.4.0: 真引文未改为楷体")
                    for nonq in ("侨批", "住址"):
                        m_nq = re.search(r'<w:rFonts[^>]*w:eastAsia="([^"]+)"[^>]*/>.*?' + re.escape(nonq), d_q)
                        # Check run immediately containing nonq
                        for rm in re.finditer(r"<w:r\b[^>]*>(.*?)</w:r>", d_q, re.S):
                            r_in = rm.group(1)
                            if nonq in r_in and 'w:eastAsia="楷体"' in r_in:
                                failures.append("v0.4.0: 非引文术语“%s”被误改为楷体" % nonq)
        # Verify strict_check_docx catches duplicate dc:title in core.xml
        bad_core = os.path.join(td, "syn_dup_title.docx")
        with zipfile.ZipFile(fmt_q, "r") as zin, zipfile.ZipFile(bad_core, "w", zipfile.ZIP_DEFLATED) as zout:
            for nm in zin.namelist():
                zout.writestr(nm, zin.read(nm))
            zout.writestr("docProps/core.xml",
                          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                          '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
                          'xmlns:dc="http://purl.org/dc/elements/1.1/">'
                          '<dc:title/><dc:title>重复标题</dc:title></cp:coreProperties>')
        sc_bad = run(SC, bad_core)
        if sc_bad.returncode == 0 or "重复" not in sc_bad.stdout:
            failures.append("v0.4.0: strict_check_docx 未拦截重复 dc:title")
    if failures:
        print("\n".join(failures))
        sys.exit(1)
    print("全部回归测试通过（真脚注路径 + 夹注转换路径 + 前置变体 + WPS id=0/奇偶页眉 + 原文楷体引文保留 + 成品封面目录双面布局 + 真引文楷体补标与严格校验）")


if __name__ == "__main__":
    main()