#!/usr/bin/env python3
"""Apply a real PPTX template to every slide in deck_plan.json.

Uses actual template slideLayout -> slideMaster -> theme objects. With a starting
deck, native shape XML is retained, titles/bodies are rebound to semantic template
placeholders, and image/chart/embedding/hyperlink relationships are cloned into
the destination package rather than left pointing into the source package.
"""
from __future__ import annotations

import argparse
import copy
import hashlib
import io
import json
import re
import sys
import uuid
import zipfile
from datetime import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path, PurePosixPath
from typing import Any
from xml.etree import ElementTree as ET

try:
    from pptx import Presentation
    import pptx
    from pptx.enum.shapes import PP_PLACEHOLDER
    from pptx.opc.packuri import PackURI
    from pptx.opc.package import Part
    from pptx.oxml.xmlchemy import OxmlElement
    from pptx.util import Inches, Pt
    from PIL import Image
except ImportError as exc:
    Presentation = None
    IMPORT_ERROR = exc
else:
    IMPORT_ERROR = None

P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS = {"p": P_NS, "a": A_NS, "r": R_NS}
TITLE_TYPES = {PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE} if Presentation else set()
BODY_TYPES = {PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT, PP_PLACEHOLDER.SUBTITLE} if Presentation else set()
FOOTER_TYPES = {PP_PLACEHOLDER.FOOTER, PP_PLACEHOLDER.DATE, PP_PLACEHOLDER.SLIDE_NUMBER} if Presentation else set()
STRENGTHS = {"direct", "supported", "inferred", "speculative", "not_applicable"}


class AdaptError(Exception):
    pass


def read_json(path: Path) -> Any:
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except (OSError, UnicodeError, json.JSONDecodeError) as exc:
        raise AdaptError(f"cannot read JSON {path}: {exc}") from exc


def write_json(path: Path, value: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(value, ensure_ascii=False, indent=2, sort_keys=True) + "\n", encoding="utf-8")


def sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def validate_plan(plan: Any) -> tuple[list[str], list[str]]:
    errors: list[str] = []
    warnings: list[str] = []
    if not isinstance(plan, dict):
        return ["deck_plan.json must be an object"], warnings
    constraints = plan.get("constraints")
    if not isinstance(constraints, dict):
        constraints = {}
        errors.append("deck_plan.constraints must be an object")
    for field in ("audience", "goal"):
        if not isinstance(constraints.get(field), str) or not constraints[field].strip():
            errors.append(f"constraints.{field} is required")
    count = constraints.get("slide_count")
    if isinstance(count, bool) or not isinstance(count, int) or count < 1:
        errors.append("constraints.slide_count must be a positive integer")
        count = 0
    try:
        expected = Decimal(str(constraints.get("total_seconds")))
        if expected <= 0:
            raise InvalidOperation
    except (InvalidOperation, ValueError):
        expected = Decimal(0)
        errors.append("constraints.total_seconds must be positive numeric")
    slides = plan.get("slides")
    if not isinstance(slides, list):
        slides = []
        errors.append("deck_plan.slides must be an array")
    if [s.get("slide") if isinstance(s, dict) else None for s in slides] != list(range(1, count + 1)):
        errors.append("deck plan must exactly contain the fixed ordered slide count")
    total = Decimal(0)
    for i, slide in enumerate(slides):
        label = f"slides[{i}]"
        if not isinstance(slide, dict):
            errors.append(f"{label} must be an object")
            continue
        try:
            value = Decimal(str(slide.get("planned_seconds")))
            if value <= 0:
                raise InvalidOperation
            total += value
        except (InvalidOperation, ValueError):
            errors.append(f"{label}.planned_seconds must be positive numeric")
        if not isinstance(slide.get("layout"), str) or not slide["layout"].strip():
            errors.append(f"{label}.layout must name an actual template layout")
        if not isinstance(slide.get("speaker_notes"), str) or not slide["speaker_notes"].strip():
            errors.append(f"{label}.speaker_notes is required")
        if not isinstance(slide.get("uncertainty"), str) or not slide["uncertainty"].strip():
            errors.append(f"{label}.uncertainty is required")
        if slide.get("kind") == "administrative":
            if slide.get("claim") is not None or slide.get("evidence_strength", "not_applicable") != "not_applicable":
                errors.append(f"{label} administrative claim/strength mismatch")
            if slide.get("source_locators"):
                errors.append(f"{label} administrative page cannot attach scientific source locators")
        else:
            if not isinstance(slide.get("claim"), str) or not slide["claim"].strip():
                errors.append(f"{label}.claim is required")
            if not slide.get("source_locators"):
                errors.append(f"{label} substantive slide lacks source locators")
            if slide.get("evidence_strength", "direct") not in STRENGTHS - {"not_applicable"}:
                errors.append(f"{label}.evidence_strength is invalid")
    if total != expected:
        errors.append(f"planned seconds sum to {total}; fixed total is {expected}")
    return sorted(set(errors)), warnings


def remove_all_slides(prs: Any) -> None:
    for slide_id in list(prs.slides._sldIdLst):
        prs.part.drop_rel(slide_id.rId)
        prs.slides._sldIdLst.remove(slide_id)


def select_layout(prs: Any, requested: str) -> Any:
    matches = [
        layout for layout in prs.slide_layouts
        if requested in {layout.name, str(layout.part.partname).lstrip("/")}
    ]
    if len(matches) == 1:
        return matches[0]
    if len(matches) > 1:
        parts = ", ".join(str(layout.part.partname).lstrip("/") for layout in matches)
        raise AdaptError(f"requested layout {requested!r} is ambiguous; use an exact layout part name: {parts}")
    available = ", ".join(layout.name for layout in prs.slide_layouts)
    raise AdaptError(f"requested layout {requested!r} is absent from actual template; available: {available}")


def placeholder(shape: Any, types: set[Any]) -> bool:
    try:
        return shape.is_placeholder and shape.placeholder_format.type in types
    except (ValueError, AttributeError):
        return False


def find_placeholder(slide: Any, types: set[Any]) -> Any | None:
    for shape in slide.placeholders:
        if placeholder(shape, types):
            return shape
    return None


def apply_font_floor_to_frame(frame: Any, floor: float, force: float | None = None) -> None:
    for paragraph in frame.paragraphs:
        sizes = [paragraph.font.size.pt] if paragraph.font.size else []
        target = force if force is not None else max(floor, max(sizes or [0]))
        paragraph.font.size = Pt(target)
        for run in paragraph.runs:
            current = run.font.size.pt if run.font.size else 0
            run.font.size = Pt(force if force is not None else max(floor, current))


def transfer_text(source_shape: Any, destination_shape: Any, source_slide: Any, destination_slide: Any, context: "CopyContext") -> None:
    source_body = source_shape.element.find("p:txBody", NS)
    if source_body is None:
        raise AdaptError("source text shape lacks txBody")
    new_body = copy.deepcopy(source_body)
    context.remap_relationship_ids(new_body, source_slide, destination_slide)
    old_body = destination_shape.element.find("p:txBody", NS)
    if old_body is not None:
        destination_shape.element.replace(old_body, new_body)
    else:
        destination_shape.element.append(new_body)
    # Use real layout/master geometry instead of retaining source-deck coordinates.
    xfrm = destination_shape.element.find("p:spPr/a:xfrm", NS)
    if xfrm is not None:
        destination_shape.element.find("p:spPr", NS).remove(xfrm)


def fill_frame(shape: Any, lines: list[str], size: float) -> None:
    frame = shape.text_frame
    frame.clear()
    frame.word_wrap = True
    for i, line in enumerate(lines or [""]):
        paragraph = frame.paragraphs[0] if i == 0 else frame.add_paragraph()
        paragraph.text = line
    apply_font_floor_to_frame(frame, size)


def add_textbox(slide: Any, box: tuple[int, int, int, int], lines: list[str], size: float, name: str) -> Any:
    shape = slide.shapes.add_textbox(*box)
    shape.name = name
    fill_frame(shape, lines, size)
    return shape


def body_placeholders(slide: Any) -> list[Any]:
    """Every text-bearing body/object placeholder, in layout order."""
    return [shape for shape in slide.placeholders if placeholder(shape, BODY_TYPES) and shape.has_text_frame]


def shape_area(shape: Any) -> int:
    return int(getattr(shape, "width", 0) or 0) * int(getattr(shape, "height", 0) or 0)


def inherited_geometry(shape: Any) -> tuple[Any, Any, Any, Any]:
    """Resolve a placeholder's geometry through layout and master when the slide omits it."""
    keys = ("left", "top", "width", "height")
    values = tuple(getattr(shape, key, None) for key in keys)
    if all(value is not None for value in values):
        return values
    try:
        index = shape.placeholder_format.idx
        slide = shape.part.slide
    except (AttributeError, ValueError):
        return values
    containers = [slide.slide_layout]
    try:
        containers.append(slide.slide_layout.slide_master)
    except AttributeError:
        pass
    for container in containers:
        for candidate in container.placeholders:
            try:
                if candidate.placeholder_format.idx != index:
                    continue
            except ValueError:
                continue
            found = tuple(getattr(candidate, key, None) for key in keys)
            if all(value is not None for value in found):
                return found
    return values


def materialize_geometry(shape: Any, number: int, context: "CopyContext") -> bool:
    """Write inherited geometry onto the shape so later fitting uses the real box."""
    resolved = inherited_geometry(shape)
    if any(value is None for value in resolved):
        return False
    shape.left, shape.top, shape.width, shape.height = resolved
    context.warnings.append(
        f"slide {number}: materialized the inherited geometry of {shape.name!r} from its layout so the fit uses the real box"
    )
    return True


def estimated_text_height_pt(lines: list[str], size: float) -> float:
    """Deliberately rough upper estimate: wrapped lines at 1.32 line spacing."""
    total = 0.0
    for line in lines:
        chars_per_line = max(6, int(72 * 5.6 / max(size, 1)))
        wrapped = max(1, -(-len(line) // chars_per_line))
        total += wrapped * size * 1.32
    return total + 4


def warn_capacity(number: int, shape: Any, lines: list[str], size: float, context: "CopyContext") -> None:
    capacity = (int(getattr(shape, "height", 0) or 0) / 12700.0)
    needed = estimated_text_height_pt(lines, size)
    if capacity and needed > capacity:
        context.warnings.append(
            f"slide {number}: {len(lines)} line(s) need about {needed:.0f} pt but placeholder {shape.name!r} is {capacity:.0f} pt high; "
            "split the content, pick a roomier layout, or accept a stated font-floor exception"
        )


def unique_partname(desired: str, occupied: set[str]) -> str:
    desired = desired.lstrip("/")
    if desired not in occupied:
        return desired
    path = PurePosixPath(desired)
    stem, suffix = path.stem, path.suffix
    match = re.match(r"^(.*?)(\d+)$", stem)
    prefix = match.group(1) if match else stem
    number = int(match.group(2)) + 1 if match else 1
    while True:
        candidate = str(path.parent / f"{prefix}{number}{suffix}")
        if candidate not in occupied:
            return candidate
        number += 1


class ShapeIdAllocator:
    """Keep cNvPr IDs unique and preserve connector endpoints across copies."""

    def __init__(self, slide: Any):
        self.slide = slide
        self.used = {
            int(node.get("id", "-1"))
            for node in slide.element.xpath(".//p:cNvPr")
            if node.get("id", "").isdigit()
        }
        self.id_map: dict[int, int] = {}
        self.copied_elements: list[Any] = []

    @staticmethod
    def _next(used: set[int]) -> int:
        candidate = 1
        while candidate in used:
            candidate += 1
        return candidate

    def map_existing(self, source_id: int, destination_id: int) -> None:
        if source_id in self.id_map and self.id_map[source_id] != destination_id:
            raise AdaptError(f"source shape ID {source_id} has conflicting destination mappings")
        self.id_map[source_id] = destination_id

    def assign(self, element: Any) -> None:
        for node in element.xpath(".//p:cNvPr"):
            try:
                old_id = int(node.get("id", ""))
            except ValueError as exc:
                raise AdaptError("copied shape has a non-integer cNvPr ID") from exc
            if old_id < 1:
                raise AdaptError("copied shape has a nonpositive cNvPr ID")
            if old_id in self.id_map:
                raise AdaptError(f"source shape ID {old_id} is duplicated or mapped twice")
            new_id = old_id if old_id not in self.used else self._next(self.used)
            node.set("id", str(new_id))
            self.used.add(new_id)
            self.id_map[old_id] = new_id
        self.copied_elements.append(element)

    def remap_connections(self) -> None:
        for element in self.copied_elements:
            for tag in ("stCxn", "endCxn"):
                for node in element.xpath(f".//a:{tag}"):
                    try:
                        old_id = int(node.get("id", ""))
                    except ValueError:
                        continue
                    if old_id in self.id_map:
                        node.set("id", str(self.id_map[old_id]))


def next_shape_id(slide: Any) -> int:
    used = {
        int(node.get("id", "-1"))
        for node in slide.element.xpath(".//p:cNvPr")
        if node.get("id", "").isdigit()
    }
    return ShapeIdAllocator._next(used)


class CopyContext:
    """Clone related OPC parts and remap r:id/embed/link references."""

    def __init__(self, destination_package: Any, slide_map: dict[str, Any]):
        self.package = destination_package
        self.slide_map = slide_map
        self.memo: dict[str, Part] = {}
        self.occupied = {str(part.partname).lstrip("/") for part in destination_package.iter_parts()}
        self.warnings: list[str] = []

    def clone_part(self, source_part: Any) -> Part:
        source_name = str(source_part.partname)
        if source_name in self.memo:
            return self.memo[source_name]
        if source_part.content_type.startswith("image/"):
            image_part = self.package.get_or_add_image_part(io.BytesIO(source_part.blob))
            self.memo[source_name] = image_part
            return image_part
        new_name = unique_partname(source_name, self.occupied)
        self.occupied.add(new_name)
        clone = Part(PackURI("/" + new_name), source_part.content_type, self.package, source_part.blob)
        self.memo[source_name] = clone
        rel_map: dict[str, str] = {}
        for old_rid, rel in source_part.rels.items():
            if rel.is_external:
                new_rid = clone.relate_to(rel.target_ref, rel.reltype, is_external=True)
            else:
                target_name = str(rel.target_part.partname)
                if rel.reltype.endswith("/slide") and target_name in self.slide_map:
                    target_part = self.slide_map[target_name].part
                else:
                    target_part = self.clone_part(rel.target_part)
                new_rid = clone.relate_to(target_part, rel.reltype)
            rel_map[old_rid] = new_rid
        if rel_map and new_name.endswith((".xml", ".vml")):
            blob = clone.blob
            for old, new in rel_map.items():
                blob = re.sub(rb"(\br:(?:id|embed|link)=([\"']))" + re.escape(old.encode()) + rb"\2", lambda m: m.group(1) + new.encode() + m.group(2), blob)
            clone._blob = blob
        return clone

    def remap_relationship_ids(self, element: ET.Element, source_slide: Any, destination_slide: Any) -> None:
        for node in element.iter():
            for attribute, old_rid in list(node.attrib.items()):
                if not attribute.startswith("{" + R_NS + "}"):
                    continue
                try:
                    rel = source_slide.part.rels[old_rid]
                except KeyError as exc:
                    raise AdaptError(f"shape references missing source relationship {old_rid}") from exc
                if rel.is_external:
                    new_rid = destination_slide.part.relate_to(rel.target_ref, rel.reltype, is_external=True)
                else:
                    source_name = str(rel.target_part.partname)
                    if rel.reltype.endswith("/slide"):
                        if source_name not in self.slide_map:
                            raise AdaptError(f"internal slide hyperlink targets unmapped {source_name}")
                        target_part = self.slide_map[source_name].part
                    else:
                        target_part = self.clone_part(rel.target_part)
                    new_rid = destination_slide.part.relate_to(target_part, rel.reltype)
                node.set(attribute, new_rid)


def scaled_geometry(shape: Any, scale: float, dx: int, dy: int, slide_size: tuple[int, int]) -> None:
    if None in (shape.left, shape.top, shape.width, shape.height):
        return
    width, height = int(shape.width * scale), int(shape.height * scale)
    # If an object exceeds the slide, reduce both dimensions uniformly; never
    # independently clamp width/height because that distorts pictures and charts.
    if width > slide_size[0] or height > slide_size[1]:
        fit = min(slide_size[0] / max(width, 1), slide_size[1] / max(height, 1))
        width, height = int(width * fit), int(height * fit)
    left = int(shape.left * scale + dx)
    top = int(shape.top * scale + dy)
    left = min(max(0, left), max(0, slide_size[0] - width))
    top = min(max(0, top), max(0, slide_size[1] - height))
    shape.left, shape.top, shape.width, shape.height = left, top, width, height


def contain_picture(picture: Any) -> None:
    relationship_id = picture._element.blip_rId
    if not relationship_id:
        raise AdaptError(f"linked picture {picture.name} has no embedded image available for contain-fit verification")
    try:
        image_part = picture.part.related_part(relationship_id)
        with Image.open(io.BytesIO(image_part.blob)) as image:
            iw, ih = image.size
    except Exception as exc:
        raise AdaptError(f"cannot inspect picture {picture.name} for contain-fit: {type(exc).__name__}: {exc}") from exc
    crop_w = max(0.0001, 1.0 - picture.crop_left - picture.crop_right)
    crop_h = max(0.0001, 1.0 - picture.crop_top - picture.crop_bottom)
    source_w, source_h = iw * crop_w, ih * crop_h
    box = (picture.left, picture.top, picture.width, picture.height)
    if min(box[2], box[3], source_w, source_h) <= 0:
        return
    scale = min(box[2] / source_w, box[3] / source_h)
    width, height = int(source_w * scale), int(source_h * scale)
    picture.left = box[0] + (box[2] - width) // 2
    picture.top = box[1] + (box[3] - height) // 2
    picture.width, picture.height = width, height


def fill_slide_number(shape: Any, number: int, font_size: float) -> None:
    """Write a native slidenum field, with visible text for readback renderers."""
    frame = shape.text_frame
    frame.clear()
    frame.word_wrap = True
    paragraph = frame.paragraphs[0]
    paragraph.font.size = Pt(font_size)
    field = OxmlElement("a:fld")
    key = f"{shape.part.partname}/shape/{shape.shape_id}/slidenum"
    field.set("id", "{" + str(uuid.uuid5(uuid.NAMESPACE_URL, key)).upper() + "}")
    field.set("type", "slidenum")
    properties = OxmlElement("a:rPr")
    properties.set("lang", "en-US")
    properties.set("sz", str(int(round(font_size * 100))))
    text = OxmlElement("a:t")
    text.text = str(number)
    field.append(properties)
    field.append(text)
    paragraph._p.append(field)


def ensure_footer(slide: Any, kind: Any, text: str, font_size: float, slide_size: tuple[int, int]) -> str:
    existing = find_placeholder(slide, {kind})
    if existing is not None:
        if kind == PP_PLACEHOLDER.SLIDE_NUMBER:
            fill_slide_number(existing, int(text), font_size)
        else:
            fill_frame(existing, [text], font_size)
        return "existing_slide_placeholder"
    template_placeholder = find_placeholder(slide.slide_layout, {kind})
    if template_placeholder is not None:
        element = copy.deepcopy(template_placeholder.element)
        name_node = element.find("p:nvSpPr/p:cNvPr", NS)
        if name_node is not None:
            name_node.set("id", str(next_shape_id(slide)))
        slide.shapes._spTree.insert_element_before(element, "p:extLst")
        created = slide.shapes[-1]
        if kind == PP_PLACEHOLDER.SLIDE_NUMBER:
            fill_slide_number(created, int(text), font_size)
        else:
            fill_frame(created, [text], font_size)
        return "cloned_actual_layout_placeholder"
    wanted = {PP_PLACEHOLDER.FOOTER: "footer", PP_PLACEHOLDER.SLIDE_NUMBER: "slide number"}.get(kind, "footer")
    if kind == PP_PLACEHOLDER.SLIDE_NUMBER:
        box = (slide_size[0] - Inches(0.85), slide_size[1] - Inches(0.38), Inches(0.35), Inches(0.25))
    else:
        box = (Inches(0.55), slide_size[1] - Inches(0.38), slide_size[0] - Inches(1.6), Inches(0.25))
    created = add_textbox(slide, box, [text], font_size, "Consistent " + wanted)
    if kind == PP_PLACEHOLDER.SLIDE_NUMBER:
        fill_slide_number(created, int(text), font_size)
    return "bounded_custom_shape_no_template_placeholder"


def notes_text(slide: Any) -> str:
    try:
        return slide.notes_slide.notes_text_frame.text.strip()
    except (AttributeError, ValueError):
        return ""


def set_notes(slide: Any, original: str, planned: str, layout_name: str, seconds: Any) -> str:
    sections = []
    for value in (original, planned):
        if value and value not in sections:
            sections.append(value)
    sections.extend([f"Timing: {seconds} seconds.", f"Template provenance: actual layout {layout_name}; notes retained through adaptation."])
    text = "\n".join(sections)
    frame = slide.notes_slide.notes_text_frame
    frame.text = text
    apply_font_floor_to_frame(frame, 12)
    return text


def canonicalize_zip(path: Path) -> None:
    temporary = path.with_suffix(".canonical.pptx")
    with zipfile.ZipFile(path) as source, zipfile.ZipFile(temporary, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as target:
        for name in sorted(source.namelist()):
            info = zipfile.ZipInfo(name, (1980, 1, 1, 0, 0, 0))
            info.compress_type = zipfile.ZIP_DEFLATED
            info.create_system = 0
            info.external_attr = 0o600 << 16
            target.writestr(info, source.read(name))
    temporary.replace(path)


def adapt(plan: dict[str, Any], template_path: Path, starting_path: Path | None, output: Path, min_font: float) -> dict[str, Any]:
    if Presentation is None:
        raise AdaptError(f"python-pptx/Pillow unavailable: {IMPORT_ERROR}; no output PPTX was created and no installation was attempted")
    if not template_path.is_file():
        raise AdaptError(f"actual template is missing: {template_path}")
    if starting_path is not None and not starting_path.is_file():
        raise AdaptError(f"required starting deck is missing: {starting_path}")
    prs = Presentation(str(template_path))
    source_prs = Presentation(str(starting_path)) if starting_path else None
    remove_all_slides(prs)
    prs.core_properties.created = datetime(2000, 1, 1)
    prs.core_properties.modified = datetime(2000, 1, 1)
    prs.core_properties.last_modified_by = ""
    prs.core_properties.revision = 1
    prs.core_properties.title = str(plan.get("case_id", "Template-adapted scientific deck"))
    prs.core_properties.subject = "Actual slideLayout/slideMaster/theme inheritance preserved"
    slides_spec = plan["slides"]
    for i, spec in enumerate(slides_spec, 1):
        if source_prs is not None:
            source_number = spec.get("source_slide")
            if isinstance(source_number, bool) or not isinstance(source_number, int) or not 1 <= source_number <= len(source_prs.slides):
                raise AdaptError(f"slide {i} source_slide must identify an existing starting slide")
        layout = select_layout(prs, spec["layout"])
        prs.slides.add_slide(layout)
    source_to_dest: dict[str, Any] = {}
    if source_prs is not None:
        for spec, destination in zip(slides_spec, prs.slides):
            source = source_prs.slides[spec["source_slide"] - 1]
            source_to_dest[str(source.part.partname)] = destination
    context = CopyContext(prs.part.package, source_to_dest)
    destination_size = (prs.slide_width, prs.slide_height)
    records: list[dict[str, Any]] = []
    map_entries: list[dict[str, Any]] = []
    notes_doc = ["# Speaker notes", "", "Original source notes and plan notes are retained in real PPTX notes parts.", ""]
    for number, (spec, slide) in enumerate(zip(slides_spec, prs.slides), 1):
        source = source_prs.slides[spec["source_slide"] - 1] if source_prs is not None else None
        source_size = (source_prs.slide_width, source_prs.slide_height) if source_prs is not None else destination_size
        scale = min(destination_size[0] / source_size[0], destination_size[1] / source_size[1])
        dx = int((destination_size[0] - source_size[0] * scale) / 2)
        dy = int((destination_size[1] - source_size[1] * scale) / 2)
        title_shape = find_placeholder(slide, TITLE_TYPES)
        bodies = body_placeholders(slide)
        body_shape = max(bodies, key=shape_area) if bodies else None
        id_allocator = ShapeIdAllocator(slide)
        retained = rebound = skipped = 0
        original_notes = ""
        if source is not None:
            source_ids = [int(node.get("id", "-1")) for node in source.element.xpath(".//p:cNvPr")]
            if len(source_ids) != len(set(source_ids)) or any(value < 1 for value in source_ids):
                raise AdaptError(f"slide {number} source has duplicate or invalid cNvPr shape IDs")
            original_notes = notes_text(source)
            source_title = source.shapes.title
            if source_title is not None and source_title.text.strip():
                if title_shape is None:
                    title_shape = add_textbox(slide, (Inches(0.55), Inches(0.30), destination_size[0] - Inches(1.1), Inches(0.65)), [source_title.text], max(24, min_font), "Rebound title")
                else:
                    transfer_text(source_title, title_shape, source, slide, context)
                id_allocator.map_existing(source_title.shape_id, title_shape.shape_id)
                rebound += 1
            source_bodies = [shape for shape in source.shapes if placeholder(shape, BODY_TYPES) and shape.has_text_frame and shape.text.strip()]
            if source_bodies:
                if body_shape is None:
                    body_shape = add_textbox(slide, (Inches(0.65), Inches(1.3), destination_size[0] - Inches(1.3), destination_size[1] - Inches(2.0)), [source_bodies[0].text], max(18, min_font), "Rebound body")
                else:
                    transfer_text(source_bodies[0], body_shape, source, slide, context)
                id_allocator.map_existing(source_bodies[0].shape_id, body_shape.shape_id)
                rebound += 1
            for source_shape in source.shapes:
                if (source_title is not None and source_shape.shape_id == source_title.shape_id) or any(source_shape.shape_id == item.shape_id for item in source_bodies[:1]):
                    continue
                if placeholder(source_shape, FOOTER_TYPES):
                    skipped += 1
                    continue
                source_geometry = tuple(getattr(source_shape, key, None) for key in ("left", "top", "width", "height"))
                element = copy.deepcopy(source_shape.element)
                context.remap_relationship_ids(element, source, slide)
                # Additional semantic placeholders become bounded native shapes;
                # materialize inherited source geometry before scaling.
                for ph in list(element.xpath(".//p:ph")):
                    ph.getparent().remove(ph)
                id_allocator.assign(element)
                slide.shapes._spTree.insert_element_before(element, "p:extLst")
                copied = slide.shapes[-1]
                if any(value is None for value in (copied.left, copied.top, copied.width, copied.height)) and all(value is not None for value in source_geometry):
                    copied.left, copied.top, copied.width, copied.height = source_geometry
                scaled_geometry(copied, scale, dx, dy, destination_size)
                if copied.element.tag == f"{{{P_NS}}}pic":
                    contain_picture(copied)
                if getattr(copied, "has_text_frame", False):
                    apply_font_floor_to_frame(copied.text_frame, min_font)
                    retained_lines = [paragraph.text for paragraph in copied.text_frame.paragraphs if paragraph.text.strip()]
                    retained_sizes = [run.font.size.pt for paragraph in copied.text_frame.paragraphs for run in paragraph.runs if run.font.size]
                    if retained_lines and retained_sizes:
                        height = (int(getattr(copied, "height", 0) or 0) / 12700.0)
                        needed = estimated_text_height_pt(retained_lines, max(retained_sizes))
                        if height and needed > height * 1.05:
                            context.warnings.append(
                                f"slide {number}: retained text {copied.name!r} needs about {needed:.0f} pt after the {scale:.2f} scale but its box is {height:.0f} pt high; "
                                "cut the prose, reflow it, or scale the type with the slide instead of pasting the paragraph"
                            )
                if copied.element.tag == f"{{{P_NS}}}grpSp":
                    context.warnings.append(f"slide {number}: grouped objects retain XML but internal image fitting/animation needs visual review")
                if getattr(copied, "has_chart", False):
                    context.warnings.append(f"slide {number}: chart XML/data relationships were cloned; internal chart fonts and rendering need review")
                if copied.element.tag.endswith("}graphicFrame") and not getattr(copied, "has_chart", False) and not getattr(copied, "has_table", False):
                    context.warnings.append(f"slide {number}: SmartArt/OLE/other graphic-frame behavior is preserved as package XML but requires visual/editability review")
                retained += 1
            id_allocator.remap_connections()
        title_text = str(spec.get("action_title", spec.get("title", spec.get("claim", ""))) or "").strip()
        if title_text:
            if title_shape is None:
                title_shape = add_textbox(slide, (Inches(0.55), Inches(0.30), destination_size[0] - Inches(1.1), Inches(0.65)), [title_text], max(24, min_font), "Plan title")
            elif not title_shape.text.strip() or spec.get("action_title") or spec.get("title"):
                fill_frame(title_shape, [title_text], max(24, min_font))
        if title_shape is not None:
            apply_font_floor_to_frame(title_shape.text_frame, max(24, min_font))
        if title_shape is None or not title_shape.text.strip():
            raise AdaptError(f"slide {number} has no nonempty title after template/source reconciliation")
        bullets = spec.get("bullets", [])
        if isinstance(bullets, str):
            bullets = [bullets]
        if not isinstance(bullets, list) or any(not isinstance(x, str) for x in bullets):
            raise AdaptError(f"slide {number} bullets must be an array of strings")
        columns = spec.get("columns")
        filled: list[Any] = []
        if columns is not None:
            if not isinstance(columns, list) or not columns or not all(
                isinstance(item, list) and all(isinstance(line, str) for line in item) for item in columns
            ):
                raise AdaptError(f"slide {number} columns must be a nonempty array of arrays of strings")
            largest = max((shape_area(item) for item in bodies), default=0)
            usable = [item for item in bodies if largest and shape_area(item) >= 0.4 * largest]
            if len(usable) < len(columns):
                raise AdaptError(
                    f"slide {number} plans {len(columns)} columns but layout {slide.slide_layout.name!r} offers {len(usable)} comparable text areas; "
                    "choose another layout or reduce the columns"
                )
            for target, lines in zip(usable, columns):
                fill_frame(target, lines, max(18, min_font))
                apply_font_floor_to_frame(target.text_frame, max(18, min_font))
                warn_capacity(number, target, lines, max(18, min_font), context)
                filled.append(target)
            titles = spec.get("column_titles")
            if titles is not None:
                if not isinstance(titles, list) or any(not isinstance(item, str) for item in titles):
                    raise AdaptError(f"slide {number} column_titles must be an array of strings")
                headers = [item for item in bodies if item not in usable]
                for target, text in zip(headers, titles):
                    if text.strip():
                        fill_frame(target, [text], max(16, min_font))
                        filled.append(target)
            body_shape = filled[0] if filled else body_shape
        elif bullets:
            if body_shape is None:
                body_shape = add_textbox(slide, (Inches(0.65), Inches(1.3), destination_size[0] - Inches(1.3), destination_size[1] - Inches(2.0)), bullets, max(18, min_font), "Plan body")
            else:
                fill_frame(body_shape, bullets, max(18, min_font))
                warn_capacity(number, body_shape, bullets, max(18, min_font), context)
            filled.append(body_shape)
        elif source is None:
            lines = [spec["claim"]] if spec.get("kind") != "administrative" else [str(spec.get("subtitle", spec.get("title", "Talk scope")))]
            if body_shape is None:
                body_shape = add_textbox(slide, (Inches(0.65), Inches(1.3), destination_size[0] - Inches(1.3), destination_size[1] - Inches(2.0)), lines, max(18, min_font), "Plan body")
            else:
                fill_frame(body_shape, lines, max(18, min_font))
            filled.append(body_shape)
        largest = max((shape_area(item) for item in bodies), default=0)
        for empty in bodies:
            if empty in filled or empty.text_frame.text.strip() or not largest or shape_area(empty) < 0.4 * largest:
                continue
            if retained:
                # A starting deck carries its content as native shapes; an empty
                # placeholder there is not an empty area on the page.
                continue
            context.warnings.append(
                f"slide {number}: layout {slide.slide_layout.name!r} still has an empty body area {empty.name!r}; "
                "add a columns/column_titles entry or move this content to a layout that matches the real density"
            )
        if body_shape is not None:
            apply_font_floor_to_frame(body_shape.text_frame, max(18, min_font))
        # Explicit plan images are contained, never stretched or placeholder-cropped.
        visual = spec.get("visual") if isinstance(spec.get("visual"), dict) else {}
        if visual.get("path"):
            image_path = Path(visual["path"])
            if not image_path.is_file():
                raise AdaptError(f"slide {number} visual is missing: {image_path}")
            box_inches = visual.get("box_inches", {"x": 7.0, "y": 1.5, "width": 5.5, "height": 4.5})
            try:
                box = tuple(Inches(float(box_inches[key])) for key in ("x", "y", "width", "height"))
            except (KeyError, TypeError, ValueError) as exc:
                raise AdaptError(f"slide {number} visual.box_inches needs x/y/width/height numbers") from exc
            with Image.open(image_path) as image:
                iw, ih = image.size
            fit = min(box[2] / iw, box[3] / ih)
            w, h = int(iw * fit), int(ih * fit)
            placed_x, placed_y = box[0] + (box[2] - w) // 2, box[1] + (box[3] - h) // 2
            image_placeholder = find_placeholder(slide, {PP_PLACEHOLDER.PICTURE})
            if image_placeholder is not None and visual.get("use_placeholder", True):
                # Fill the layout's own picture placeholder, then reset its fill-crop
                # and re-contain inside it: inheritance stays real, aspect stays true.
                resolved = inherited_geometry(image_placeholder)
                if any(value is None for value in resolved):
                    raise AdaptError(f"slide {number} picture placeholder has no resolvable geometry in layout or master")
                holder_left, holder_top, holder_width, holder_height = (int(value) for value in resolved)
                materialize_geometry(image_placeholder, number, context)
                picture = image_placeholder.insert_picture(str(image_path))
                source_rect = picture._element.find(".//a:srcRect", NS)
                if source_rect is not None:
                    for edge in ("l", "r", "t", "b"):
                        source_rect.set(edge, "0")
                picture.left = holder_left + (holder_width - w) // 2
                picture.top = holder_top + (holder_height - h) // 2
                picture.width, picture.height = w, h
                context.warnings.append(
                    f"slide {number}: the source visual fills the layout picture placeholder and is contain-fitted inside it; "
                    "confirm the placeholder box in a full-fidelity renderer"
                )
            else:
                picture = slide.shapes.add_picture(str(image_path), placed_x, placed_y, w, h)
                if image_placeholder is not None:
                    context.warnings.append(
                        f"slide {number}: use_placeholder is off, so the picture is a free shape and the layout picture placeholder stays empty"
                    )
            picture.name = f"Contained source visual {number:03d}"
        footer = plan["constraints"].get("footer")
        page_numbers = plan["constraints"].get("page_numbers", False)
        if footer:
            ensure_footer(slide, PP_PLACEHOLDER.FOOTER, str(footer), max(12, min_font), destination_size)
        if page_numbers:
            ensure_footer(slide, PP_PLACEHOLDER.SLIDE_NUMBER, str(number), max(12, min_font), destination_size)
        final_notes = set_notes(slide, original_notes, spec["speaker_notes"], slide.slide_layout.name, spec["planned_seconds"])
        sources = spec.get("source_locators", [])
        map_entries.append({"slide": number, "kind": spec.get("kind", "evidence"), "claim": spec.get("claim"), "evidence_strength": spec.get("evidence_strength", "not_applicable" if spec.get("kind") == "administrative" else "direct"), "sources": sources, "speaker_notes": final_notes, "uncertainty": spec["uncertainty"]})
        notes_doc.extend([f"## Slide {number}", "", final_notes, ""])
        records.append({"slide": number, "source_slide": spec.get("source_slide"), "layout": slide.slide_layout.name, "layout_part": str(slide.slide_layout.part.partname).lstrip("/"), "master_part": str(slide.slide_layout.slide_master.part.partname).lstrip("/"), "retained_objects": retained, "rebound_placeholders": rebound, "source_footer_objects_replaced": skipped, "notes_characters": len(final_notes)})
    output.mkdir(parents=True, exist_ok=True)
    destination = output / "presentation.pptx"
    staged = output / ".presentation.build.pptx"
    try:
        prs.save(staged)
        canonicalize_zip(staged)
        staged.replace(destination)
    finally:
        if staged.exists():
            staged.unlink()
    write_json(output / "evidence_map.json", {"slides": map_entries})
    (output / "speaker_notes.md").write_text("\n".join(notes_doc), encoding="utf-8")
    return {"status": "pass", "pptx": "presentation.pptx", "pptx_sha256": sha256(destination), "template_sha256": sha256(template_path), "starting_deck_sha256": sha256(starting_path) if starting_path else None, "environment": {"python": sys.version.split()[0], "python-pptx": pptx.__version__}, "slide_count": len(prs.slides), "total_seconds": plan["constraints"]["total_seconds"], "slides": records, "warnings": sorted(set(context.warnings)), "scope": "Real template application and relationship cloning; unsupported visual behavior and scientific quality still require export/review."}


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--plan", type=Path, required=True)
    parser.add_argument("--template", type=Path, required=True)
    parser.add_argument("--starting-deck", type=Path)
    parser.add_argument("--output-dir", type=Path, required=True)
    parser.add_argument("--min-font-pt", type=float, default=12.0)
    args = parser.parse_args(argv)
    if args.min_font_pt <= 0:
        parser.error("minimum font size must be positive")
    try:
        plan = read_json(args.plan)
        errors, warnings = validate_plan(plan)
        if errors:
            write_json(args.output_dir / "build_report.json", {"status": "fail", "errors": errors, "warnings": warnings})
            for error in errors:
                print(f"FAIL: {error}", file=sys.stderr)
            return 1
        report = adapt(plan, args.template, args.starting_deck, args.output_dir, args.min_font_pt)
        report["plan_sha256"] = sha256(args.plan)
        report["warnings"] = sorted(set(report["warnings"] + warnings))
        write_json(args.output_dir / "build_report.json", report)
        log = args.output_dir / "versions" / "change_log.jsonl"
        log.parent.mkdir(parents=True, exist_ok=True)
        record = {"version": "template-application", "change": "Applied actual layouts/masters/theme and preserved native objects/relationships", "reason": "Execute deck_plan without changing fixed slide count/time", "files": ["presentation.pptx", "evidence_map.json", "speaker_notes.md", "build_report.json"], "affected_slides": list(range(1, len(plan["slides"]) + 1)), "status": "adapted_export_pending"}
        with log.open("a", encoding="utf-8", newline="\n") as handle:
            handle.write(json.dumps(record, ensure_ascii=False, sort_keys=True) + "\n")
        print(f"PASS: adapted {len(plan['slides'])} slides using actual template inheritance; export/review pending")
        return 0
    except AdaptError as exc:
        write_json(args.output_dir / "build_report.json", {"status": "fail", "errors": [str(exc)], "warnings": []})
        print(f"ADAPT ERROR: {exc}", file=sys.stderr)
        return 2
    except Exception as exc:
        write_json(args.output_dir / "build_report.json", {"status": "fail", "errors": [f"{type(exc).__name__}: {exc}"], "warnings": []})
        print(f"ADAPT ERROR: {type(exc).__name__}: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
