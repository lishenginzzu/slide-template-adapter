#!/usr/bin/env python3
"""Targeted synthetic regressions for the highest-scoring adapter baseline."""
from __future__ import annotations

import json
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

try:
    from pptx import Presentation
    from pptx.enum.shapes import MSO_CONNECTOR
    from pptx.util import Inches
except ImportError:  # the suite skips instead of erroring in a bare environment
    Presentation = MSO_CONNECTOR = Inches = None
    PPTX_AVAILABLE = False
else:
    PPTX_AVAILABLE = True

from test_production import ADAPT, INSPECT, fixture, run, write_json

P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS = {"p": P_NS, "a": A_NS}
for prefix, namespace in NS.items():
    ET.register_namespace(prefix, namespace)


def one_slide_plan(root: Path) -> Path:
    plan = root / "one_slide_plan.json"
    write_json(plan, {
        "case_id": "synthetic-targeted-regression",
        "constraints": {"audience": "synthetic reviewers", "goal": "exercise editable package adaptation", "slide_count": 1, "total_seconds": 60},
        "slides": [{
            "slide": 1, "source_slide": 1, "layout": "Synthetic Evidence", "kind": "evidence",
            "title": "Synthetic adapted title", "claim": "The synthetic source contains only the stated test objects.",
            "evidence_strength": "direct", "planned_seconds": 60,
            "source_locators": [{"source_id": "synthetic-source", "locator": "slide 1"}],
            "speaker_notes": "Describe only the invented test objects.",
            "uncertainty": "Synthetic package test; no scientific inference.",
        }],
    })
    return plan


def shape_ids(pptx_path: Path) -> list[int]:
    with zipfile.ZipFile(pptx_path) as package:
        root = ET.fromstring(package.read("ppt/slides/slide1.xml"))
    return [int(node.get("id", "-1")) for node in root.findall(".//p:cNvPr", NS)]


def rewrite_part(pptx_path: Path, part: str, mutate) -> None:
    temporary = pptx_path.with_suffix(".rewrite.pptx")
    with zipfile.ZipFile(pptx_path) as source, zipfile.ZipFile(temporary, "w", zipfile.ZIP_DEFLATED) as target:
        for info in source.infolist():
            data = source.read(info.filename)
            if info.filename == part:
                root = ET.fromstring(data)
                mutate(root)
                data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            target.writestr(info, data)
    temporary.replace(pptx_path)


def make_template(root: Path) -> Path:
    path = root / "template.pptx"
    prs = Presentation()
    prs.slide_layouts[1].name = "Synthetic Evidence"
    prs.save(path)
    return path


@unittest.skipUnless(PPTX_AVAILABLE, 'python-pptx is not installed')
class TargetedAdapterRegressions(unittest.TestCase):
    def test_copied_shape_id_collision_is_reassigned(self) -> None:
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            template = make_template(root)
            source_path = root / "source.pptx"
            source = Presentation()
            slide = source.slides.add_slide(source.slide_layouts[6])
            textbox = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1))
            textbox.text = "Synthetic non-placeholder text"
            self.assertEqual(textbox.shape_id, 2)
            slide.notes_slide.notes_text_frame.text = "Synthetic notes"
            source.save(source_path)
            output = root / "out"
            result = run([sys.executable, ADAPT, "--plan", one_slide_plan(root), "--template", template, "--starting-deck", source_path, "--output-dir", output])
            self.assertEqual(result.returncode, 0, result.stderr)
            ids = shape_ids(output / "presentation.pptx")
            self.assertEqual(len(ids), len(set(ids)), ids)
            final = Presentation(str(output / "presentation.pptx"))
            self.assertIn("Synthetic non-placeholder text", "\n".join(shape.text for shape in final.slides[0].shapes if shape.has_text_frame))

    def test_shape_id_reallocation_remaps_connector_endpoints(self) -> None:
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            template = make_template(root)
            source_path = root / "source.pptx"
            source = Presentation()
            slide = source.slides.add_slide(source.slide_layouts[6])
            first = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(2), Inches(1))
            first.text = "Synthetic connector source"
            second = slide.shapes.add_textbox(Inches(5), Inches(3), Inches(2), Inches(1))
            second.text = "Synthetic connector target"
            connector = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(3), Inches(2), Inches(5), Inches(3))
            connector.begin_connect(first, 0)
            connector.end_connect(second, 0)
            slide.notes_slide.notes_text_frame.text = "Synthetic connector notes"
            source.save(source_path)
            output = root / "out"
            result = run([sys.executable, ADAPT, "--plan", one_slide_plan(root), "--template", template, "--starting-deck", source_path, "--output-dir", output])
            self.assertEqual(result.returncode, 0, result.stderr)
            final = Presentation(str(output / "presentation.pptx"))
            first_final = next(shape for shape in final.slides[0].shapes if shape.has_text_frame and shape.text == "Synthetic connector source")
            second_final = next(shape for shape in final.slides[0].shapes if shape.has_text_frame and shape.text == "Synthetic connector target")
            connector_final = next(shape for shape in final.slides[0].shapes if shape.element.tag == f"{{{P_NS}}}cxnSp")
            start = connector_final.element.find("p:nvCxnSpPr/p:cNvCxnSpPr/a:stCxn", NS)
            end = connector_final.element.find("p:nvCxnSpPr/p:cNvCxnSpPr/a:endCxn", NS)
            self.assertEqual(int(start.get("id")), first_final.shape_id)
            self.assertEqual(int(end.get("id")), second_final.shape_id)
            ids = shape_ids(output / "presentation.pptx")
            self.assertEqual(len(ids), len(set(ids)))

    def test_additional_placeholder_retains_inherited_geometry(self) -> None:
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            template = make_template(root)
            source_path = root / "source.pptx"
            source = Presentation()
            slide = source.slides.add_slide(source.slide_layouts[3])
            slide.shapes.title.text = "Synthetic two-body source"
            bodies = [shape for shape in slide.placeholders if shape != slide.shapes.title]
            self.assertEqual(len(bodies), 2)
            bodies[0].text = "First synthetic body"
            bodies[1].text = "Second synthetic body with inherited source geometry"
            slide.notes_slide.notes_text_frame.text = "Synthetic notes"
            source.save(source_path)
            output = root / "out"
            result = run([sys.executable, ADAPT, "--plan", one_slide_plan(root), "--template", template, "--starting-deck", source_path, "--output-dir", output])
            self.assertEqual(result.returncode, 0, result.stderr)
            final = Presentation(str(output / "presentation.pptx"))
            copied = next(shape for shape in final.slides[0].shapes if shape.has_text_frame and "Second synthetic body" in shape.text)
            self.assertFalse(copied.is_placeholder)
            self.assertTrue(all(value is not None for value in (copied.left, copied.top, copied.width, copied.height)))
            self.assertGreaterEqual(copied.left, 0)
            self.assertGreaterEqual(copied.top, 0)
            self.assertLessEqual(copied.left + copied.width, final.slide_width)
            self.assertLessEqual(copied.top + copied.height, final.slide_height)

    def test_slide_number_is_a_native_field(self) -> None:
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            template, starting, plan, _ = fixture(root)
            output = root / "out"
            result = run([sys.executable, ADAPT, "--plan", plan, "--template", template, "--starting-deck", starting, "--output-dir", output])
            self.assertEqual(result.returncode, 0, result.stderr)
            with zipfile.ZipFile(output / "presentation.pptx") as package:
                for number in (1, 2):
                    slide = ET.fromstring(package.read(f"ppt/slides/slide{number}.xml"))
                    fields = [node for node in slide.findall(".//a:fld", NS) if node.get("type") == "slidenum"]
                    self.assertEqual(len(fields), 1)
                    self.assertEqual(fields[0].findtext("a:t", namespaces=NS), str(number))

    def test_ambiguous_layout_name_requires_exact_part(self) -> None:
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            template, starting, plan_path, _ = fixture(root)
            ambiguous = Presentation(str(template))
            ambiguous.slide_layouts[1].name = ambiguous.slide_layouts[0].name
            ambiguous.save(template)
            plan = json.loads(plan_path.read_text(encoding="utf-8"))
            plan["slides"][0]["layout"] = ambiguous.slide_layouts[0].name
            write_json(plan_path, plan)
            result = run([sys.executable, ADAPT, "--plan", plan_path, "--template", template, "--starting-deck", starting, "--output-dir", root / "out"])
            self.assertEqual(result.returncode, 2)
            self.assertIn("ambiguous", result.stderr.lower())

    def test_init_result_instantiates_primitive_contract_types(self) -> None:
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            case = root / "case.json"
            write_json(case, {"case_id": "synthetic-contract", "output_contract": {
                "count": {"type": "integer"}, "ratio": {"type": "number"}, "enabled": {"type": "boolean"},
                "label": {"type": "string"}, "items": {"type": "array"}, "nested": {"type": "object"},
            }})
            result_path = root / "result.json"
            result = run([sys.executable, INSPECT, "init-result", "--case", case, "--output", result_path])
            self.assertEqual(result.returncode, 0, result.stderr)
            data = json.loads(result_path.read_text(encoding="utf-8"))
            self.assertIs(type(data["count"]), int)
            self.assertIn(type(data["ratio"]), (int, float))
            self.assertIs(type(data["enabled"]), bool)
            self.assertIs(type(data["label"]), str)
            self.assertIs(type(data["items"]), list)
            self.assertIs(type(data["nested"]), dict)

    def test_inspector_rejects_duplicate_shape_ids(self) -> None:
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            template, starting, plan, _ = fixture(root)
            output = root / "out"
            result = run([sys.executable, ADAPT, "--plan", plan, "--template", template, "--starting-deck", starting, "--output-dir", output])
            self.assertEqual(result.returncode, 0, result.stderr)
            final = output / "presentation.pptx"
            def duplicate(root_xml: ET.Element) -> None:
                nodes = root_xml.findall(".//p:cNvPr", NS)
                nodes[1].set("id", nodes[0].get("id", "1"))
            rewrite_part(final, "ppt/slides/slide1.xml", duplicate)
            inspected = run([sys.executable, INSPECT, "inspect-pptx", "--pptx", final, "--report", root / "duplicate.json"])
            self.assertNotEqual(inspected.returncode, 0)
            self.assertIn("duplicate", inspected.stderr.lower())

    def test_inspector_rejects_placeholder_type_mismatch(self) -> None:
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            template, starting, plan, _ = fixture(root)
            output = root / "out"
            result = run([sys.executable, ADAPT, "--plan", plan, "--template", template, "--starting-deck", starting, "--output-dir", output])
            self.assertEqual(result.returncode, 0, result.stderr)
            final = output / "presentation.pptx"
            def mismatch(root_xml: ET.Element) -> None:
                title = next(node for node in root_xml.findall(".//p:ph", NS) if node.get("type") in {"title", "ctrTitle"})
                title.set("type", "body")
            rewrite_part(final, "ppt/slides/slide2.xml", mismatch)
            inspected = run([sys.executable, INSPECT, "inspect-pptx", "--pptx", final, "--report", root / "mismatch.json"])
            self.assertEqual(inspected.returncode, 1, inspected.stderr)
            self.assertIn("type", inspected.stderr.lower())


if __name__ == "__main__":
    unittest.main(verbosity=2)
