#!/usr/bin/env python3
"""Tests for design-token extraction, using a hand-built PPTX package.

The fixture is assembled with ``zipfile`` and literal OOXML, so these tests run
without python-pptx or any office suite. That is the point: the token extractor
is standard-library only and must stay verifiable in a bare environment.
"""

from __future__ import annotations

import json
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SCRIPTS = ROOT / "scripts"
sys.path.insert(0, str(SCRIPTS))

import theme_tokens  # noqa: E402

CONTENT_TYPES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
</Types>
"""

ROOT_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>
"""

PRESENTATION = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst>
  <p:sldSz cx="12192000" cy="6858000" type="screen16x9"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>
"""

PRESENTATION_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
</Relationships>
"""

MASTER = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
             xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
             xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld name="Synthetic Master">
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr/>
    </p:spTree>
  </p:cSld>
  <p:hf sldNum="1" hdr="0" ftr="1" dt="0"/>
</p:sldMaster>
"""

MASTER_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>
"""

LAYOUT = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
             xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
             xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="titleOnly">
  <p:cSld name="Synthetic Title Only">
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr/>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Title Placeholder 1"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="838200" y="365125"/><a:ext cx="10515600" cy="1325563"/></a:xfrm></p:spPr>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="3" name="Content Placeholder 2"/><p:cNvSpPr/><p:nvPr><p:ph idx="1"/></p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="838200" y="1825625"/><a:ext cx="10515600" cy="4351338"/></a:xfrm></p:spPr>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:sldLayout>
"""

LAYOUT_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>
"""

THEME = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Synthetic Theme">
  <a:themeElements>
    <a:clrScheme name="Synthetic Colours">
      <a:dk1><a:srgbClr val="1B2430"/></a:dk1>
      <a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="44546A"/></a:dk2>
      <a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>
      <a:accent1><a:srgbClr val="0072B2"/></a:accent1>
      <a:accent2><a:srgbClr val="D55E00"/></a:accent2>
      <a:accent3><a:srgbClr val="009E73"/></a:accent3>
      <a:accent4><a:srgbClr val="CC79A7"/></a:accent4>
      <a:accent5><a:srgbClr val="F0E442"/></a:accent5>
      <a:accent6><a:srgbClr val="56B4E9"/></a:accent6>
      <a:hlink><a:srgbClr val="0563C1"/></a:hlink>
      <a:folHlink><a:srgbClr val="954F72"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="Synthetic Fonts">
      <a:majorFont><a:latin typeface="Synthetic Sans"/><a:ea typeface="Synthetic CJK"/><a:cs typeface=""/></a:majorFont>
      <a:minorFont><a:latin typeface="Synthetic Text"/><a:ea typeface="Synthetic CJK"/><a:cs typeface=""/></a:minorFont>
    </a:fontScheme>
  </a:themeElements>
</a:theme>
"""

SLIDE = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
       xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:spTree>
    <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
    <p:grpSpPr/>
  </p:spTree></p:cSld>
</p:sld>
"""

SLIDE_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>
"""

PARTS = {
    "[Content_Types].xml": CONTENT_TYPES,
    "_rels/.rels": ROOT_RELS,
    "ppt/presentation.xml": PRESENTATION,
    "ppt/_rels/presentation.xml.rels": PRESENTATION_RELS,
    "ppt/slideMasters/slideMaster1.xml": MASTER,
    "ppt/slideMasters/_rels/slideMaster1.xml.rels": MASTER_RELS,
    "ppt/slideLayouts/slideLayout1.xml": LAYOUT,
    "ppt/slideLayouts/_rels/slideLayout1.xml.rels": LAYOUT_RELS,
    "ppt/theme/theme1.xml": THEME,
    "ppt/slides/slide1.xml": SLIDE,
    "ppt/slides/_rels/slide1.xml.rels": SLIDE_RELS,
}


def build_fixture(path: Path) -> Path:
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        for name, content in PARTS.items():
            archive.writestr(name, content)
    return path


class TokenTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.TemporaryDirectory()
        cls.pptx = build_fixture(Path(cls.tmp.name) / "template.pptx")
        cls.report = theme_tokens.extract(cls.pptx)

    @classmethod
    def tearDownClass(cls):
        cls.tmp.cleanup()

    def test_slide_size_is_reported_in_inches_and_mm(self):
        size = self.report["slide_size"]
        self.assertAlmostEqual(size["width_in"], 13.3333, places=3)
        self.assertAlmostEqual(size["height_in"], 7.5, places=3)
        self.assertAlmostEqual(size["aspect"], 1.7778, places=3)
        self.assertAlmostEqual(size["width_mm"], 338.7, places=1)

    def test_theme_fonts_are_extracted_per_role(self):
        theme = self.report["slide_masters"][0]["theme"]
        self.assertEqual(theme["name"], "Synthetic Theme")
        self.assertEqual(theme["fonts"]["majorFont"]["latin"], "Synthetic Sans")
        self.assertEqual(theme["fonts"]["minorFont"]["ea"], "Synthetic CJK")

    def test_colour_scheme_is_resolved(self):
        colours = self.report["slide_masters"][0]["theme"]["colours"]
        self.assertEqual(colours["accent1"], "#0072B2")
        self.assertEqual(colours["dk1"], "#1B2430")

    def test_layout_placeholders_carry_geometry(self):
        layouts = self.report["slide_masters"][0]["layouts"]
        self.assertEqual(len(layouts), 1)
        layout = layouts[0]
        self.assertEqual(layout["name"], "Synthetic Title Only")
        title = next(item for item in layout["placeholders"] if item["type"] == "title")
        self.assertAlmostEqual(title["geometry"]["w_in"], 11.5, places=2)
        body = next(item for item in layout["placeholders"] if item["idx"] == "1")
        self.assertAlmostEqual(body["geometry"]["h_in"], 4.758, places=2)

    def test_header_footer_switches_are_read(self):
        switches = self.report["slide_masters"][0]["header_footer"]
        self.assertEqual(switches["sldNum"], "1")
        self.assertEqual(switches["ftr"], "1")

    def test_slide_count_and_limitations(self):
        self.assertEqual(self.report["slide_count"], 1)
        self.assertTrue(any("not proof the font is installed" in text
                            for text in self.report["limitations"]))

    def test_package_hash_is_recorded(self):
        self.assertEqual(len(self.report["package_sha256"]), 64)

    def test_cli_writes_the_token_file(self):
        output = Path(self.tmp.name) / "design_tokens.json"
        code = theme_tokens.main([str(self.pptx), "--output", str(output)])
        self.assertEqual(code, 0)
        data = json.loads(output.read_text(encoding="utf-8"))
        self.assertIn("slide_size", data)
        self.assertIn("slide_masters", data)

    def test_cli_rejects_a_wrong_aspect(self):
        output = Path(self.tmp.name) / "tokens-43.json"
        code = theme_tokens.main([str(self.pptx), "--output", str(output),
                                  "--require-aspect", "1.3333"])
        self.assertEqual(code, 1)

    def test_cli_reports_a_non_package(self):
        broken = Path(self.tmp.name) / "broken.pptx"
        broken.write_bytes(b"not a zip")
        output = Path(self.tmp.name) / "broken.json"
        code = theme_tokens.main([str(broken), "--output", str(output)])
        self.assertEqual(code, 2)


if __name__ == "__main__":
    unittest.main(verbosity=2)
