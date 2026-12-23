#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""test_pipeline.py — docx-to-historypaper 离线回归测试

不依赖 editor_sdk / 网络。fixture 模拟 Word 原生稿件：
  A：真 Word 脚注 + 表格 + 图片 + 旧页脚 + Letter 页面 + 宋体五号默认
  B：无脚注部件，正文 [n] 夹注 + 文末注释节（夹注转脚注路径）
运行：<python> tests/test_pipeline.py
"""
import json, os, subprocess, sys, tempfile, unittest, zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL = os.path.dirname(HERE)
NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
H = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'


def _p(text, sz=21, ea="SimSun", bold=False, jc=None, extra_rpr=""):
    b = "<w:b/>" if bold else ""
    j = '<w:jc w:val="%s"/>' % jc if jc else ""
    return ('<w:p><w:pPr>%s<w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s" w:eastAsia="%s"/>'
            '%s%s<w:sz w:val="%d"/></w:rPr></w:pPr>'
            '<w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s" w:eastAsia="%s"/>%s<w:sz w:val="%d"/>%s</w:rPr>'
            '<w:t xml:space="preserve">%s</w:t></w:r></w:p>'
            % (j, ea, ea, ea, b, extra_rpr, sz, ea, ea, ea, b, sz, extra_rpr, text))


def _fn_ref(fid):
    return ('<w:r><w:rPr><w:rFonts w:hint="eastAsia" w:ascii="SimSun" w:hAnsi="SimSun" w:eastAsia="SimSun"/>'
            '<w:sz w:val="21"/><w:vertAlign w:val="superscript"/></w:rPr>'
            '<w:footnoteReference w:id="%d"/></w:r>' % fid)


def fixture_a(path):
    """真脚注 + 表格 + 图片 + 旧页脚"""
    body = (_p("救济与惩戒——16世纪英格兰的感化院", sz=36, bold=True, jc="center")
            + _p("摘要：本文以感化院为中心，考察都铎王朝济贫政策中的救济与惩戒。")
            + _p("关键词：都铎王朝；济贫法；感化院")
            + _p("一、引言", sz=28, bold=True)
            + _p("贫穷作为导致社会不稳定的因素，一直是各国领导者想要解决的问题。")
            + _p("感化院虽然是慈善机构，但是其又具有暴力强制的性质。", )
            .replace("</w:p>", _fn_ref(0) + "</w:p>", 1)
            + _p("（一）概念界定", sz=26, bold=True)
            + _p("感化院（House of Correction）有两种称呼。")
            .replace("</w:p>", _fn_ref(1) + "</w:p>", 1)
            + _p("圈地运动导致了大量失业农民流向城市。")
            + '<w:tbl><w:tr><w:tc><w:p><w:r><w:rPr><w:rFonts w:ascii="SimSun" w:hAnsi="SimSun" w:eastAsia="SimSun"/><w:sz w:val="18"/></w:rPr><w:t>表1 测试表格</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
            + '<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:drawing><a:blip xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" r:embed="rIdImg99"/></w:drawing></w:r></w:p>')
    document = (H + '\n<w:document %s><w:body>%s'
                '<w:sectPr><w:footerReference w:type="default" r:id="rIdFtrOld"/>'
                '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>'
                '</w:sectPr></w:body></w:document>') % (NS, body)
    styles = (H + '\n<w:styles %s><w:docDefaults><w:rPrDefault><w:rPr>'
              '<w:rFonts w:ascii="SimSun" w:hAnsi="SimSun" w:eastAsia="SimSun"/><w:sz w:val="21"/></w:rPr>'
              '</w:rPrDefault></w:docDefaults>'
              '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
              '</w:styles>') % NS
    footnotes = (H + '\n<w:footnotes %s>'
                 '<w:footnote w:id="0"><w:p><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r>'
                 '<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="18"/></w:rPr>'
                 '<w:t xml:space="preserve"> 张峰：《浅议英国都铎时期的感化院》，《经济社会史评论》2017年第4期。</w:t></w:r></w:p></w:footnote>'
                 '<w:footnote w:id="1"><w:p><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r>'
                 '<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="18"/></w:rPr>'
                 '<w:t xml:space="preserve"> W. Clowes, Further Report of the Commissioners, London, 1840, p. 387.</w:t></w:r></w:p></w:footnote>'
                 '</w:footnotes>') % NS
    footer_old = (H + '\n<w:ftr %s><w:p><w:pPr><w:jc w:val="center"/></w:pPr>'
                  '<w:r><w:t>旧页脚</w:t></w:r></w:p></w:ftr>') % NS
    ct = (H + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
          '<Default Extension="xml" ContentType="application/xml"/>'
          '<Default Extension="png" ContentType="image/png"/>'
          '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
          '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
          '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>'
          '<Override PartName="/word/footer_old.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>'
          '</Types>')
    rels = (H + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
            '</Relationships>')
    drels = (H + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
             '<Relationship Id="rIdFn" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>'
             '<Relationship Id="rIdFtrOld" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer_old.xml"/>'
             '<Relationship Id="rIdImg99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>'
             '</Relationships>')
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", ct)
        z.writestr("_rels/.rels", rels)
        z.writestr("word/document.xml", document)
        z.writestr("word/styles.xml", styles)
        z.writestr("word/footnotes.xml", footnotes)
        z.writestr("word/footer_old.xml", footer_old)
        z.writestr("word/_rels/document.xml.rels", drels)
        z.writestr("word/media/image1.png", b"\x89PNG\r\n\x1a\n" + b"\x00" * 32)


def fixture_b(path):
    """无脚注部件：正文 [n] 夹注 + 文末注释节"""
    body = (_p("测试论文题目", sz=36, bold=True, jc="center")
            + _p("摘要：测试摘要。")
            + _p("一、引言", sz=28, bold=True)
            + _p("贫穷作为导致社会不稳定的因素[1]，一直是各国领导者想要解决的问题。")
            + _p("感化院具有双重性质[2]。")
            + _p("二、结语", sz=28, bold=True)
            + _p("感化院深刻影响了此后的济贫政策。")
            + _p("[1] 张峰：《浅议英国都铎时期的感化院》，《经济社会史评论》2017年第4期，第88—98页。")
            + _p("[2] 马克思：《资本论》第一卷，第843页。"))
    document = (H + '\n<w:document %s><w:body>%s'
                '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>'
                '</w:body></w:document>') % (NS, body)
    styles = (H + '\n<w:styles %s><w:docDefaults><w:rPrDefault><w:rPr>'
              '<w:rFonts w:ascii="SimSun" w:hAnsi="SimSun" w:eastAsia="SimSun"/><w:sz w:val="21"/></w:rPr>'
              '</w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
              '</w:styles>') % NS
    ct = (H + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
          '<Default Extension="xml" ContentType="application/xml"/>'
          '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
          '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
          '</Types>')
    rels = (H + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
            '</Relationships>')
    drels = (H + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
             '</Relationships>')
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", ct)
        z.writestr("_rels/.rels", rels)
        z.writestr("word/document.xml", document)
        z.writestr("word/styles.xml", styles)
        z.writestr("word/_rels/document.xml.rels", drels)


class TestFormat(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="d2hp-test-")

    def _fmt(self, fx):
        src = os.path.join(self.tmp, fx)
        out = os.path.join(self.tmp, fx.replace(".docx", "_out.docx"))
        r = subprocess.run([sys.executable, os.path.join(SKILL, "scripts", "format_docx.py"), src, out],
                           capture_output=True, text=True, encoding="utf-8")
        self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
        rep = json.loads(r.stdout)
        v = subprocess.run([sys.executable, os.path.join(SKILL, "scripts", "verify_docx.py"), out, "--quiet"],
                           capture_output=True, text=True, encoding="utf-8")
        self.assertEqual(v.returncode, 0, "verify 失败:\n" + v.stdout)
        return out, rep

    def test_fixture_a_real_footnotes(self):
        import re
        src = os.path.join(self.tmp, "a.docx")
        fixture_a(src)
        out, rep = self._fmt("a.docx")
        self.assertEqual(rep["restyled"]["title"], 1)
        self.assertEqual(rep["restyled"]["meta"], 2)
        self.assertEqual(rep["restyled"]["h1"], 1)
        self.assertEqual(rep["restyled"]["h2"], 1)
        self.assertEqual(rep["restyled"]["body"], 4)
        self.assertEqual(rep["restyled"]["skipped_img"], 1)
        self.assertEqual(rep["images"], 1)
        self.assertEqual(rep["tables"], 1)
        z = zipfile.ZipFile(out)
        doc = z.read("word/document.xml").decode("utf-8")
        fn = z.read("word/footnotes.xml").decode("utf-8")
        self.assertEqual(doc.count('w:ascii="SimSun"'), 0)
        self.assertEqual(len(re.findall(r'<w:footnote w:id="\d+">', fn)), 2)
        self.assertIn("张峰", fn)  # 脚注原文保留
        self.assertIn("decimalEnclosedCircle", doc)
        self.assertNotIn("rIdFtrOld", doc)  # 旧页脚引用已替换
        footers = [n for n in z.namelist() if n.startswith("word/footer") and n.endswith(".xml")]
        self.assertTrue(any("PAGE" in z.read(n).decode("utf-8") for n in footers))
        # 源文件未被修改
        zsrc = zipfile.ZipFile(src)
        self.assertEqual(zsrc.read("word/document.xml").decode("utf-8").count('w:ascii="SimSun"') > 0, True)

    def test_fixture_b_inline_conversion(self):
        import re
        src = os.path.join(self.tmp, "b.docx")
        fixture_b(src)
        out, rep = self._fmt("b.docx")
        self.assertEqual(rep["converted_inline"], 2)
        z = zipfile.ZipFile(out)
        doc = z.read("word/document.xml").decode("utf-8")
        fn = z.read("word/footnotes.xml").decode("utf-8")
        self.assertEqual(doc.count("<w:footnoteReference"), 2)
        self.assertIn("张峰", fn)
        self.assertIn("马克思", fn)
        # 注释节段落已删除（正文不再有 [1] [2] 独立段）
        self.assertNotIn("[1] 张峰", doc)
        self.assertEqual(len(re.findall(r"\[\d\]", doc)), 0)

if __name__ == "__main__":
    unittest.main(verbosity=2)
