#!/usr/bin/env python3
"""Small, dependency-free regression tests for the v1.0 correctness fixes.

Run with a Python 3.10+ interpreter that has lxml:
    python tests/test_regressions.py
The tests synthesize tiny DOCX packages; no private document or Word session
is needed.  Actual Word/MathType rendering still needs a desktop smoke test.
"""
from __future__ import annotations

import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
import run  # noqa: E402
import cjk_omml  # noqa: E402
import mathtype_tool as mt  # noqa: E402
from lxml import etree  # noqa: E402

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = "{%s}" % W_NS

CONTENT_TYPES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>"""
PACKAGE_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"""
DOC_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"""
STYLES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="%s">
  <w:style w:type="paragraph" w:styleId="MTDisplayEquation">
    <w:name w:val="MTDisplayEquation"/>
  </w:style>
</w:styles>""" % W_NS


def write_docx(path: Path, body_xml: str) -> None:
    document = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_NS}"><w:body>{body_xml}'
        '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>'
        '</w:body></w:document>'
    )
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", CONTENT_TYPES)
        z.writestr("_rels/.rels", PACKAGE_RELS)
        z.writestr("word/_rels/document.xml.rels", DOC_RELS)
        z.writestr("word/styles.xml", STYLES)
        z.writestr("word/document.xml", document)


class LayoutMarkerTests(unittest.TestCase):
    def test_layout_markers_are_transparent_in_formula_runs(self) -> None:
        body = r"""
<w:p><w:r><w:t xml:space="preserve">前文 $</w:t></w:r>
  <w:r><w:t>\frac{a}{b}</w:t><w:lastRenderedPageBreak/><w:t>$ 后文</w:t></w:r></w:p>
<w:p><w:r><w:t>中文 $\text{</w:t><w:lastRenderedPageBreak/><w:t>中文}$ 尾</w:t></w:r></w:p>
<w:p><w:r><w:t>跨 run $a</w:t></w:r><w:r><w:lastRenderedPageBreak/></w:r>
  <w:r><w:t>+b$ 结束</w:t></w:r></w:p>
<w:p><w:r><w:t>软连字符 $x</w:t><w:softHyphen/><w:t>+y$</w:t></w:r></w:p>
"""
        with tempfile.TemporaryDirectory() as td:
            doc = Path(td) / "markers.docx"
            write_docx(doc, body)
            manifest = run.manifest_from_path(doc)
            candidates = manifest["candidates"]
            self.assertEqual(len(candidates), 4)
            self.assertEqual(sum(1 for c in candidates if c["non_ascii"]), 1)
            self.assertEqual(candidates[0]["text"], r"$\frac{a}{b}$")
            self.assertEqual(candidates[1]["text"], r"$\text{中文}$")
            self.assertEqual(candidates[2]["text"], "$a+b$")
            self.assertEqual(candidates[3]["text"], "$x+y$")
            # run.py and the OMML preprocessor must agree on candidate text.
            root = etree.fromstring(run._read_docxml(doc))
            for p in run._paragraphs(root):
                self.assertEqual(run._build_state(p)[0], cjk_omml.build_state(p)[0])


class CheckCalibrationTests(unittest.TestCase):
    def test_residual_tex_command_is_red_text_without_red_color(self) -> None:
        issues = mt._analyze_mtef({"text": "\\widetilde{\\boldsymbol q}", "chars": []})
        self.assertEqual([i["code"] for i in issues], ["red_text"])
        self.assertIn("\\widetilde", issues[0]["message"])

    def test_symbol_font_high_bytes_are_not_garbled(self) -> None:
        chars = [
            {"ch": "∈", "font_pos": 0xCE, "typeface": 6},
            {"ch": "ℝ", "font_pos": 0xA1, "typeface": 11},
            {"ch": "≤", "font_pos": 0xA3, "typeface": 6},
        ]
        self.assertEqual(mt._analyze_mtef({"text": "∈ℝ≤", "chars": chars}), [])

    def test_text_typeface_high_bytes_still_garbled(self) -> None:
        chars = [
            {"ch": "巍", "font_pos": 0xCE, "typeface": 1},
            {"ch": "巍", "font_pos": 0xA1, "typeface": 1},
        ]
        issues = mt._analyze_mtef({"text": "巍", "chars": chars})
        self.assertEqual([i["code"] for i in issues], ["garbled_text"])


class AuditPlaceholderTests(unittest.TestCase):
    def test_empty_word_display_paragraphs_are_ignored(self) -> None:
        source_body = (
            '<w:p><w:pPr><w:pStyle w:val="MTDisplayEquation"/></w:pPr>'
            '<w:r><w:t>$$x$$</w:t></w:r></w:p>'
            '<w:p><w:r><w:t xml:space="preserve">Keep this text. </w:t></w:r></w:p>'
        )
        output_body = (
            '<w:p><w:pPr><w:pStyle w:val="MTDisplayEquation"/></w:pPr></w:p>'
            '<w:p><w:pPr><w:pStyle w:val="MTDisplayEquation"/></w:pPr></w:p>'
            '<w:p><w:r><w:t xml:space="preserve">Keep this text. </w:t></w:r></w:p>'
        )
        with tempfile.TemporaryDirectory() as td:
            src = Path(td) / "source.docx"
            out = Path(td) / "output.docx"
            write_docx(src, source_body)
            write_docx(out, output_body)
            manifest = run.manifest_from_path(src)
            self.assertEqual([c["text"] for c in manifest["candidates"]], ["$$x$$"])
            issues = run.audit_preservation(src, out, manifest, [1], [])
            self.assertEqual(issues, [])

            changed = Path(td) / "changed.docx"
            write_docx(changed, output_body.replace("Keep this text. ", "Keep this text! "))
            issues = run.audit_preservation(src, changed, manifest, [1], [])
            self.assertEqual([i["code"] for i in issues], ["protected_text_changed"])


if __name__ == "__main__":
    unittest.main(verbosity=2)
