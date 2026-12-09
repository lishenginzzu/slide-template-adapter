#!/usr/bin/env python3
"""Inspect and audit PPTX template adaptation using only Python's stdlib.

Commands:
  init-result --case CASE --output RESULT
  inspect-pptx --pptx PRESENTATION --report REPORT
  audit --case CASE --output DIRECTORY --template TEMPLATE
        [--starting-deck DECK] --expected-slides N --expected-seconds N
        --min-font-pt N --report REPORT

Audit/inspection rule failures exit 1; invalid CLI or unreadable inputs exit 2.
Text fitting is heuristic. No check certifies scientific or aesthetic quality.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import math
import re
import struct
import sys
import unicodedata
import zipfile
import zlib
from pathlib import Path, PurePosixPath
from typing import Any
from xml.etree import ElementTree as ET

P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
NS = {"p": P_NS, "a": A_NS, "r": R_NS, "rel": REL_NS}
EMU_PER_PT = 12700
ALLOWED_STRENGTHS = {"direct", "supported", "inferred", "speculative", "not_applicable"}


class InputError(Exception):
    """Input is missing, malformed, or not a supported package."""


def read_json(path: Path) -> Any:
    try:
        with path.open("r", encoding="utf-8") as handle:
            return json.load(handle)
    except (OSError, UnicodeError, json.JSONDecodeError) as exc:
        raise InputError(f"cannot read JSON {path}: {exc}") from exc


def write_json(path: Path, value: Any) -> None:
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(
            json.dumps(value, ensure_ascii=False, indent=2, sort_keys=True) + "\n",
            encoding="utf-8",
        )
    except OSError as exc:
        raise InputError(f"cannot write JSON {path}: {exc}") from exc


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def initial_value(spec: Any) -> Any:
    if not isinstance(spec, dict):
        return None
    if "default" in spec:
        return spec["default"]
    if isinstance(spec.get("properties"), dict):
        return {key: initial_value(value) for key, value in spec["properties"].items()}
    if isinstance(spec.get("fields"), dict):
        return {key: initial_value(value) for key, value in spec["fields"].items()}
    kind = spec.get("type")
    if isinstance(kind, list):
        kind = next((item for item in kind if item != "null"), "null")
    if kind == "integer":
        return 0
    if kind == "number":
        return 0.0
    if kind == "boolean":
        return False
    if kind == "string":
        return ""
    if kind == "array":
        return []
    if kind == "object":
        return {}
    return None


def contract_skeleton(contract: Any) -> dict[str, Any]:
    if isinstance(contract, dict):
        if isinstance(contract.get("properties"), dict):
            return {key: initial_value(value) for key, value in contract["properties"].items()}
        return {key: initial_value(value) for key, value in contract.items()}
    if isinstance(contract, list):
        result: dict[str, Any] = {}
        for item in contract:
            if isinstance(item, str):
                result[item] = None
            elif isinstance(item, dict):
                name = item.get("name", item.get("field"))
                if not isinstance(name, str) or not name:
                    raise InputError("output_contract list entry lacks a field name")
                result[name] = initial_value(item)
            else:
                raise InputError("output_contract list entries must be strings or objects")
        return result
    raise InputError("output_contract must be an object or array")


def merge_missing(current: Any, required: Any) -> Any:
    if not isinstance(current, dict) or not isinstance(required, dict):
        return current
    for key, value in required.items():
        if key not in current:
            current[key] = value
        else:
            current[key] = merge_missing(current[key], value)
    return current


def command_init(args: argparse.Namespace) -> int:
    case = read_json(args.case)
    if not isinstance(case, dict) or not isinstance(case.get("case_id"), (str, int)):
        raise InputError("case.json must contain a string or integer case_id")
    if "output_contract" not in case:
        raise InputError("case.json lacks output_contract")
    required = contract_skeleton(case["output_contract"])
    if args.output.exists():
        result = read_json(args.output)
        if not isinstance(result, dict):
            raise InputError("existing result.json must be an object")
        if result.get("case_id") != case["case_id"]:
            raise InputError("existing result.json has a different case_id")
    else:
        result = {"case_id": case["case_id"]}
    merge_missing(result, required)
    result["case_id"] = case["case_id"]
    if "status" in required and not result.get("status"):
        result["status"] = "partial"
    write_json(args.output, result)
    print(f"wrote {args.output} with {len(required)} contract fields")
    return 0


def resolve_part(source: str, target: str) -> str:
    if target.startswith("/"):
        target = target.lstrip("/")
        base = PurePosixPath("")
    else:
        base = PurePosixPath(source).parent
    parts: list[str] = []
    for part in (base / target).parts:
        if part in ("", "."):
            continue
        if part == "..":
            if parts:
                parts.pop()
        else:
            parts.append(part)
    return "/".join(parts)


def rels_path(source: str) -> str:
    return str(PurePosixPath(source).parent / "_rels" / (PurePosixPath(source).name + ".rels"))


def xml_root(package: zipfile.ZipFile, part: str) -> ET.Element:
    try:
        return ET.fromstring(package.read(part))
    except KeyError as exc:
        raise InputError(f"missing package part {part}") from exc
    except ET.ParseError as exc:
        raise InputError(f"invalid XML in {part}: {exc}") from exc


def relationships(package: zipfile.ZipFile, source: str) -> dict[str, dict[str, str]]:
    path = rels_path(source)
    if path not in package.namelist():
        return {}
    root = xml_root(package, path)
    result = {}
    for rel in root.findall(f"{{{REL_NS}}}Relationship"):
        result[rel.get("Id", "")] = {
            "target": rel.get("Target", ""),
            "type": rel.get("Type", ""),
            "mode": rel.get("TargetMode", "Internal"),
        }
    return result


def one_internal_target(
    package: zipfile.ZipFile, source: str, suffix: str, required: bool = True
) -> str | None:
    matches = [
        rel for rel in relationships(package, source).values()
        if rel["type"].endswith(suffix) and rel["mode"] != "External"
    ]
    if not matches:
        if required:
            raise InputError(f"{source} lacks required {suffix} relationship")
        return None
    if len(matches) != 1:
        raise InputError(f"{source} has {len(matches)} {suffix} relationships; expected one")
    target = resolve_part(source, matches[0]["target"])
    if target not in package.namelist():
        raise InputError(f"{source} points to missing part {target}")
    return target


def xfrm_values(xfrm: ET.Element | None) -> dict[str, int] | None:
    if xfrm is None:
        return None
    off = xfrm.find("a:off", NS)
    ext = xfrm.find("a:ext", NS)
    if off is None or ext is None:
        return None
    try:
        return {
            "x": int(off.get("x", "0")), "y": int(off.get("y", "0")),
            "cx": int(ext.get("cx", "0")), "cy": int(ext.get("cy", "0")),
        }
    except ValueError as exc:
        raise InputError(f"non-integer shape transform: {exc}") from exc


def shape_geometry(shape: ET.Element, kind: str) -> dict[str, int] | None:
    if kind in {"sp", "pic", "cxnSp"}:
        return xfrm_values(shape.find("p:spPr/a:xfrm", NS))
    if kind == "graphicFrame":
        return xfrm_values(shape.find("p:xfrm", NS))
    if kind == "grpSp":
        return xfrm_values(shape.find("p:grpSpPr/a:xfrm", NS))
    return None


def placeholder_info(shape: ET.Element, kind: str) -> dict[str, Any] | None:
    if kind not in {"sp", "pic", "graphicFrame", "cxnSp"}:
        return None
    capital = kind[0].upper() + kind[1:]
    placeholder = shape.find(f"p:nv{capital}Pr/p:nvPr/p:ph", NS)
    if placeholder is None:
        return None
    try:
        idx = int(placeholder.get("idx", "0"))
    except ValueError:
        idx = -1
    return {"type": placeholder.get("type", "body"), "idx": idx}


def shape_name(shape: ET.Element, kind: str) -> str:
    capital = kind[0].upper() + kind[1:]
    node = shape.find(f"p:nv{capital}Pr/p:cNvPr", NS)
    return node.get("name", "") if node is not None else ""


def text_details(shape: ET.Element) -> dict[str, Any]:
    paragraphs = []
    for paragraph in shape.findall(".//a:p", NS):
        text = "".join(node.text or "" for node in paragraph.findall(".//a:t", NS))
        if text:
            paragraphs.append(text)
    sizes = []
    fonts = []
    for node in shape.findall(".//a:rPr", NS) + shape.findall(".//a:defRPr", NS) + shape.findall(".//a:endParaRPr", NS):
        raw_size = node.get("sz")
        if raw_size is not None:
            try:
                sizes.append(int(raw_size) / 100.0)
            except ValueError:
                pass
        for tag in ("latin", "ea", "cs"):
            font = node.find(f"a:{tag}", NS)
            if font is not None and font.get("typeface"):
                fonts.append(font.get("typeface"))
    body = shape.find("p:txBody/a:bodyPr", NS)
    font_scale = 1.0
    autofit = "none"
    margins = {"left": 91440, "right": 91440, "top": 45720, "bottom": 45720}
    if body is not None:
        normal = body.find("a:normAutofit", NS)
        if normal is not None:
            autofit = "normAutofit"
            try:
                font_scale = int(normal.get("fontScale", "100000")) / 100000.0
            except ValueError:
                font_scale = 1.0
        elif body.find("a:spAutoFit", NS) is not None:
            autofit = "spAutoFit"
        for attribute, key in (("lIns", "left"), ("rIns", "right"), ("tIns", "top"), ("bIns", "bottom")):
            try:
                margins[key] = int(body.get(attribute, str(margins[key])))
            except ValueError:
                pass
    return {
        "text": "\n".join(paragraphs), "paragraphs": paragraphs,
        "font_sizes_pt": sorted(set(sizes)),
        "effective_font_sizes_pt": sorted(set(round(size * font_scale, 3) for size in sizes)),
        "fonts": sorted(set(fonts)), "autofit": autofit, "margins_emu": margins,
    }


def parse_shapes(root: ET.Element) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    shapes: list[dict[str, Any]] = []
    pictures: list[dict[str, Any]] = []
    tree = root.find("p:cSld/p:spTree", NS)
    if tree is None:
        return shapes, pictures
    for kind in ("sp", "pic", "graphicFrame", "cxnSp", "grpSp"):
        for shape in tree.findall(f"p:{kind}", NS):
            record = {
                "kind": kind, "name": shape_name(shape, kind),
                "placeholder": placeholder_info(shape, kind),
                "geometry_emu": shape_geometry(shape, kind),
            }
            record.update(text_details(shape))
            shapes.append(record)
            if kind == "pic":
                blip = shape.find("p:blipFill/a:blip", NS)
                crop = shape.find("p:blipFill/a:srcRect", NS)
                crop_values = {key: 0 for key in ("l", "t", "r", "b")}
                if crop is not None:
                    for key in crop_values:
                        try:
                            crop_values[key] = int(crop.get(key, "0"))
                        except ValueError:
                            pass
                pictures.append({
                    "name": record["name"], "geometry_emu": record["geometry_emu"],
                    "embed_id": blip.get(f"{{{R_NS}}}embed", "") if blip is not None else "",
                    "crop": crop_values,
                })
    return shapes, pictures


def theme_details(root: ET.Element) -> dict[str, Any]:
    fonts: dict[str, dict[str, str]] = {}
    for scheme in ("majorFont", "minorFont"):
        values: dict[str, str] = {}
        for tag in ("latin", "ea", "cs"):
            node = root.find(f".//a:fontScheme/a:{scheme}/a:{tag}", NS)
            values[tag] = node.get("typeface", "") if node is not None else ""
        fonts[scheme] = values
    colors: dict[str, dict[str, str]] = {}
    scheme_root = root.find(".//a:clrScheme", NS)
    if scheme_root is not None:
        for node in list(scheme_root):
            name = node.tag.rsplit("}", 1)[-1]
            value_node = list(node)[0] if list(node) else None
            if value_node is not None:
                colors[name] = {
                    "kind": value_node.tag.rsplit("}", 1)[-1],
                    "value": value_node.get("val", value_node.get("lastClr", "")),
                }
    return {"fonts": fonts, "colors": colors}


def hf_values(root: ET.Element) -> dict[str, str] | None:
    node = root.find("p:hf", NS)
    if node is None:
        return None
    return {key: node.get(key, "") for key in ("sldNum", "hdr", "ftr", "dt")}


def image_dimensions(data: bytes) -> tuple[int, int] | None:
    if data.startswith(b"\x89PNG\r\n\x1a\n") and len(data) >= 24:
        width, height = struct.unpack(">II", data[16:24])
        return (width, height) if width and height else None
    if data.startswith((b"GIF87a", b"GIF89a")) and len(data) >= 10:
        width, height = struct.unpack("<HH", data[6:10])
        return (width, height) if width and height else None
    if data.startswith(b"BM") and len(data) >= 26:
        width, height = struct.unpack("<ii", data[18:26])
        return (abs(width), abs(height)) if width and height else None
    if data.startswith(b"\xff\xd8"):
        offset = 2
        while offset + 9 < len(data):
            if data[offset] != 0xFF:
                offset += 1
                continue
            marker = data[offset + 1]
            offset += 2
            if marker in {0xD8, 0xD9} or 0xD0 <= marker <= 0xD7:
                continue
            if offset + 2 > len(data):
                break
            length = struct.unpack(">H", data[offset : offset + 2])[0]
            if length < 2 or offset + length > len(data):
                break
            if marker in {0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF}:
                if length >= 7:
                    height, width = struct.unpack(">HH", data[offset + 3 : offset + 7])
                    return (width, height) if width and height else None
            offset += length
    return None


def effective_hf(layout: dict[str, Any], master: dict[str, Any]) -> dict[str, str] | None:
    return layout.get("hf") if layout.get("hf") is not None else master.get("hf")


def shape_id_errors(root: ET.Element, label: str) -> list[str]:
    errors: list[str] = []
    seen: dict[int, str] = {}
    for node in root.findall(".//p:cNvPr", NS):
        raw = node.get("id", "")
        name = node.get("name", "")
        try:
            value = int(raw)
        except ValueError:
            errors.append(f"{label} shape {name!r} has non-integer cNvPr ID {raw!r}")
            continue
        if value < 1:
            errors.append(f"{label} shape {name!r} has nonpositive cNvPr ID {value}")
        if value in seen:
            errors.append(f"{label} has duplicate cNvPr shape ID {value} ({seen[value]!r} and {name!r})")
        else:
            seen[value] = name
    return errors


def inspect_pptx(path: Path) -> dict[str, Any]:
    if not zipfile.is_zipfile(path):
        raise InputError(f"not a valid PPTX/ZIP: {path}")
    errors: list[str] = []
    warnings: list[str] = []
    with zipfile.ZipFile(path) as package:
        bad = package.testzip()
        if bad:
            raise InputError(f"PPTX CRC failure in {bad}")
        presentation_part = "ppt/presentation.xml"
        presentation = xml_root(package, presentation_part)
        pres_rels = relationships(package, presentation_part)
        size = presentation.find("p:sldSz", NS)
        if size is None:
            raise InputError("presentation lacks p:sldSz")
        try:
            slide_size = {"cx": int(size.get("cx", "0")), "cy": int(size.get("cy", "0"))}
        except ValueError as exc:
            raise InputError("invalid presentation slide size") from exc
        if slide_size["cx"] <= 0 or slide_size["cy"] <= 0:
            raise InputError("presentation slide size must be positive")

        masters: dict[str, Any] = {}
        layouts: dict[str, Any] = {}
        themes: dict[str, Any] = {}
        master_ids = presentation.findall(".//p:sldMasterIdLst/p:sldMasterId", NS)
        if not master_ids:
            errors.append("presentation has no slide master relationship")
        for master_id in master_ids:
            rel_id = master_id.get(f"{{{R_NS}}}id", "")
            rel = pres_rels.get(rel_id)
            if not rel or not rel["type"].endswith("/slideMaster"):
                errors.append(f"master ID {rel_id!r} lacks a slideMaster relationship")
                continue
            master_part = resolve_part(presentation_part, rel["target"])
            if master_part not in package.namelist():
                errors.append(f"missing slide master {master_part}")
                continue
            master_root = xml_root(package, master_part)
            errors.extend(shape_id_errors(master_root, f"master {master_part}"))
            master_shapes, _ = parse_shapes(master_root)
            theme_part = one_internal_target(package, master_part, "/theme", required=False)
            if theme_part is None:
                errors.append(f"master {master_part} has no theme relationship")
            elif theme_part not in themes:
                theme_root = xml_root(package, theme_part)
                details = theme_details(theme_root)
                details["part"] = theme_part
                details["sha256"] = sha256_bytes(package.read(theme_part))
                themes[theme_part] = details
            masters[master_part] = {
                "part": master_part, "name": master_root.find("p:cSld", NS).get("name", "") if master_root.find("p:cSld", NS) is not None else "",
                "theme": theme_part, "shapes": master_shapes, "hf": hf_values(master_root),
                "layouts": [], "sha256": sha256_bytes(package.read(master_part)),
            }
            for layout_rel in relationships(package, master_part).values():
                if not layout_rel["type"].endswith("/slideLayout") or layout_rel["mode"] == "External":
                    continue
                layout_part = resolve_part(master_part, layout_rel["target"])
                if layout_part not in package.namelist():
                    errors.append(f"master {master_part} points to missing layout {layout_part}")
                    continue
                layout_root = xml_root(package, layout_part)
                errors.extend(shape_id_errors(layout_root, f"layout {layout_part}"))
                layout_shapes, _ = parse_shapes(layout_root)
                c_sld = layout_root.find("p:cSld", NS)
                owner = one_internal_target(package, layout_part, "/slideMaster", required=False)
                if owner != master_part:
                    errors.append(f"layout {layout_part} owner {owner!r} does not match {master_part}")
                layout = {
                    "part": layout_part, "name": c_sld.get("name", "") if c_sld is not None else "",
                    "type": layout_root.get("type", "obj"), "master": master_part,
                    "shapes": layout_shapes, "hf": hf_values(layout_root),
                    "sha256": sha256_bytes(package.read(layout_part)),
                }
                layouts[layout_part] = layout
                masters[master_part]["layouts"].append(layout_part)

        slides: list[dict[str, Any]] = []
        for number, slide_id in enumerate(presentation.findall(".//p:sldIdLst/p:sldId", NS), 1):
            rel_id = slide_id.get(f"{{{R_NS}}}id", "")
            rel = pres_rels.get(rel_id)
            if not rel or not rel["type"].endswith("/slide"):
                errors.append(f"slide ID {rel_id!r} lacks a slide relationship")
                continue
            slide_part = resolve_part(presentation_part, rel["target"])
            if slide_part not in package.namelist():
                errors.append(f"missing slide part {slide_part}")
                continue
            slide_root = xml_root(package, slide_part)
            errors.extend(shape_id_errors(slide_root, f"slide {number}"))
            layout_part = one_internal_target(package, slide_part, "/slideLayout", required=False)
            if layout_part is None:
                errors.append(f"slide {number} has no layout relationship")
            elif layout_part not in layouts:
                errors.append(f"slide {number} uses layout {layout_part} not connected to a presentation master")
            layout = layouts.get(layout_part, {})
            master = masters.get(layout.get("master"), {})
            shapes, pictures = parse_shapes(slide_root)
            for shape in shapes:
                placeholder = shape["placeholder"]
                if placeholder and layout:
                    matches = [
                        item for item in layout["shapes"] if item["placeholder"]
                        and item["placeholder"]["idx"] == placeholder["idx"]
                    ]
                    if not matches:
                        errors.append(f"slide {number} placeholder {placeholder} has no layout match")
                    elif not any(item["placeholder"]["type"] == placeholder["type"] for item in matches):
                        errors.append(
                            f"slide {number} placeholder idx {placeholder['idx']} type {placeholder['type']!r} "
                            f"does not match layout type(s) {[item['placeholder']['type'] for item in matches]}"
                        )
                geometry = shape["geometry_emu"]
                if geometry:
                    if geometry["cx"] < 0 or geometry["cy"] < 0:
                        errors.append(f"slide {number} shape {shape['name']!r} has negative extent")
                    if geometry["x"] < 0 or geometry["y"] < 0 or geometry["x"] + geometry["cx"] > slide_size["cx"] or geometry["y"] + geometry["cy"] > slide_size["cy"]:
                        errors.append(f"slide {number} shape {shape['name']!r} exceeds slide bounds")
                if shape["kind"] == "grpSp":
                    warnings.append(f"slide {number} grouped-object geometry/text requires visual review")
                if shape["text"] and not shape["font_sizes_pt"]:
                    warnings.append(f"slide {number} shape {shape['name']!r} has inherited/unknown font size")
                if shape["text"] and geometry and shape["font_sizes_pt"]:
                    estimate = estimate_text_overflow(shape)
                    if estimate:
                        errors.append(f"slide {number} shape {shape['name']!r} suspected text overflow ({estimate})")
            picture_records = []
            slide_rels = relationships(package, slide_part)
            for picture in pictures:
                record = dict(picture)
                rel = slide_rels.get(picture["embed_id"])
                if not rel or not rel["type"].endswith("/image"):
                    errors.append(f"slide {number} picture {picture['name']!r} lacks image relationship")
                    picture_records.append(record)
                    continue
                media_part = resolve_part(slide_part, rel["target"])
                record["media_part"] = media_part
                if media_part not in package.namelist():
                    errors.append(f"slide {number} picture points to missing {media_part}")
                    picture_records.append(record)
                    continue
                data = package.read(media_part)
                record["media_sha256"] = sha256_bytes(data)
                dimensions = image_dimensions(data)
                record["source_pixels"] = dimensions
                geometry = picture["geometry_emu"]
                if dimensions and geometry and geometry["cx"] > 0 and geometry["cy"] > 0:
                    crop = picture["crop"]
                    source_w = dimensions[0] * (100000 - crop["l"] - crop["r"]) / 100000
                    source_h = dimensions[1] * (100000 - crop["t"] - crop["b"]) / 100000
                    if source_w <= 0 or source_h <= 0:
                        errors.append(f"slide {number} picture {picture['name']!r} has invalid crop")
                    else:
                        source_ratio = source_w / source_h
                        display_ratio = geometry["cx"] / geometry["cy"]
                        deviation = abs(display_ratio - source_ratio) / source_ratio
                        record["aspect_deviation"] = deviation
                        if deviation > 0.02:
                            errors.append(f"slide {number} picture {picture['name']!r} aspect ratio differs by {deviation:.1%}")
                elif dimensions is None:
                    warnings.append(f"slide {number} image {media_part} dimensions unsupported; visually verify aspect")
                picture_records.append(record)

            notes_part = one_internal_target(package, slide_part, "/notesSlide", required=False)
            notes_text = ""
            if notes_part:
                notes_root = xml_root(package, notes_part)
                notes_owner = one_internal_target(package, notes_part, "/slide", required=False)
                if notes_owner != slide_part:
                    errors.append(f"slide {number} notes part {notes_part} points back to {notes_owner!r}, not {slide_part}")
                body_texts = []
                for shape in notes_root.findall(".//p:sp", NS):
                    placeholder = shape.find("./p:nvSpPr/p:nvPr/p:ph", NS)
                    if placeholder is not None and placeholder.get("type", "body") == "body":
                        body_texts.extend(node.text or "" for node in shape.findall(".//a:t", NS))
                notes_text = " ".join(body_texts).strip()
            slides.append({
                "slide": number, "part": slide_part, "layout": layout_part,
                "layout_name": layout.get("name"), "master": layout.get("master"),
                "theme": master.get("theme"), "effective_hf": effective_hf(layout, master),
                "shapes": shapes, "pictures": picture_records,
                "notes_part": notes_part, "notes_text": notes_text,
            })
        return {
            "path": str(path), "sha256": hashlib.sha256(path.read_bytes()).hexdigest(),
            "status": "fail" if errors else "pass", "slide_size_emu": slide_size,
            "slide_count": len(slides), "masters": [masters[key] for key in sorted(masters)],
            "layouts": [layouts[key] for key in sorted(layouts)],
            "themes": [themes[key] for key in sorted(themes)], "slides": slides,
            "errors": sorted(set(errors)), "warnings": sorted(set(warnings)),
            "scope": "OPC relationships and conservative formatting checks; visual and scientific review still required.",
        }


def estimate_text_overflow(shape: dict[str, Any]) -> str | None:
    geometry = shape["geometry_emu"]
    width = geometry["cx"] - shape["margins_emu"]["left"] - shape["margins_emu"]["right"]
    height = geometry["cy"] - shape["margins_emu"]["top"] - shape["margins_emu"]["bottom"]
    if width <= 0 or height <= 0:
        return "nonpositive usable text area"
    font_size = max(shape["effective_font_sizes_pt"] or shape["font_sizes_pt"])
    width_pt = width / EMU_PER_PT
    height_pt = height / EMU_PER_PT
    total_height = 0.0
    for paragraph in shape["paragraphs"]:
        units = sum(1.0 if unicodedata.east_asian_width(char) in {"W", "F"} else 0.55 for char in paragraph)
        capacity = max(1.0, width_pt / max(font_size, 1.0))
        lines = max(1, math.ceil(units / capacity))
        total_height += lines * font_size * 1.20
    if total_height > height_pt * 1.05:
        return f"estimated {total_height:.1f} pt text height > {height_pt:.1f} pt box"
    return None


def command_inspect(args: argparse.Namespace) -> int:
    report = inspect_pptx(args.pptx)
    write_json(args.report, report)
    for error in report["errors"]:
        print(f"FAIL: {error}", file=sys.stderr)
    for warning in report["warnings"]:
        print(f"WARN: {warning}", file=sys.stderr)
    if report["errors"]:
        return 1
    print(f"PASS: inspected {report['slide_count']} slides; visual/scientific review still required")
    return 0


def pdf_page_count(path: Path) -> int:
    data = path.read_bytes()
    if not data.startswith(b"%PDF-") or b"%%EOF" not in data[-2048:]:
        raise InputError(f"not a complete PDF: {path}")
    count = len(re.findall(rb"/Type\s*/Page(?!s)\b", data))
    if count < 1:
        raise InputError("PDF page objects are absent or unsupported/compressed")
    return count


def png_dimensions(path: Path) -> tuple[int, int]:
    data = path.read_bytes()
    if not data.startswith(b"\x89PNG\r\n\x1a\n"):
        raise InputError(f"not a PNG: {path}")
    offset = 8
    dimensions = (0, 0)
    saw_ihdr = saw_iend = False
    while offset < len(data):
        if offset + 12 > len(data):
            raise InputError(f"truncated PNG chunk: {path}")
        length = struct.unpack(">I", data[offset : offset + 4])[0]
        kind = data[offset + 4 : offset + 8]
        end = offset + 12 + length
        if end > len(data):
            raise InputError(f"truncated PNG data: {path}")
        payload = data[offset + 8 : offset + 8 + length]
        expected = struct.unpack(">I", data[offset + 8 + length : end])[0]
        if zlib.crc32(kind + payload) & 0xFFFFFFFF != expected:
            raise InputError(f"PNG CRC failure in {kind!r}: {path}")
        if kind == b"IHDR":
            if saw_ihdr or length != 13:
                raise InputError(f"invalid PNG IHDR: {path}")
            dimensions = struct.unpack(">II", payload[:8])
            if min(dimensions) < 1:
                raise InputError(f"invalid PNG dimensions: {path}")
            saw_ihdr = True
        if kind == b"IEND":
            saw_iend = True
            if end != len(data):
                raise InputError(f"trailing data after PNG IEND: {path}")
            break
        offset = end
    if not saw_ihdr or not saw_iend:
        raise InputError(f"PNG lacks IHDR or IEND: {path}")
    return dimensions


def require_object(value: Any, label: str, errors: list[str]) -> dict[str, Any]:
    if isinstance(value, dict):
        return value
    errors.append(f"{label} must be an object")
    return {}


def require_array(value: Any, label: str, errors: list[str]) -> list[Any]:
    if isinstance(value, list):
        return value
    errors.append(f"{label} must be an array")
    return []


def missing_contract_paths(current: Any, required: Any, prefix: str = "") -> list[str]:
    missing: list[str] = []
    if not isinstance(required, dict):
        return missing
    if not isinstance(current, dict):
        return [prefix or "result"]
    for key, value in required.items():
        path = f"{prefix}.{key}" if prefix else key
        if key not in current:
            missing.append(path)
        else:
            missing.extend(missing_contract_paths(current[key], value, path))
    return missing


def check_sources(output: Path, errors: list[str]) -> set[str]:
    inventory = require_object(read_json(output / "source_inventory.json"), "source_inventory", errors)
    entries = require_array(inventory.get("sources"), "source_inventory.sources", errors)
    ids: set[str] = set()
    for index, source in enumerate(entries):
        label = f"source_inventory.sources[{index}]"
        if not isinstance(source, dict):
            errors.append(f"{label} must be an object")
            continue
        source_id = source.get("source_id")
        if not isinstance(source_id, str) or not source_id:
            errors.append(f"{label}.source_id is required")
            continue
        if source_id in ids:
            errors.append(f"duplicate source_id {source_id}")
        ids.add(source_id)
        if not isinstance(source.get("path"), str) or not source["path"].strip():
            errors.append(f"{label}.path is required")
        if not isinstance(source.get("sha256"), str) or not re.fullmatch(r"[0-9a-f]{64}", source["sha256"]):
            errors.append(f"{label}.sha256 must be lowercase SHA-256")
    return ids


def check_bindings(bindings: Any, label: str, source_ids: set[str], errors: list[str]) -> None:
    entries = require_array(bindings, label, errors)
    if not entries:
        errors.append(f"{label} must contain at least one source")
    for index, binding in enumerate(entries):
        if not isinstance(binding, dict):
            errors.append(f"{label}[{index}] must be an object")
            continue
        if binding.get("source_id") not in source_ids:
            errors.append(f"{label}[{index}] has unknown source_id")
        if not isinstance(binding.get("locator"), str) or not binding["locator"].strip():
            errors.append(f"{label}[{index}].locator is required")


def theme_fingerprint(inspection: dict[str, Any], theme_part: str | None) -> Any:
    for theme in inspection["themes"]:
        if theme["part"] == theme_part:
            return {"fonts": theme["fonts"], "colors": theme["colors"]}
    return None


def layout_by_part(inspection: dict[str, Any], part: str | None) -> dict[str, Any]:
    for layout in inspection["layouts"]:
        if layout["part"] == part:
            return layout
    return {}


def placeholder_signature(part: dict[str, Any]) -> list[dict[str, Any]]:
    result = []
    for shape in part.get("shapes", []):
        placeholder = shape.get("placeholder")
        if placeholder:
            result.append({
                "type": placeholder.get("type"), "idx": placeholder.get("idx"),
                "geometry_emu": shape.get("geometry_emu"),
            })
    return sorted(result, key=lambda item: (str(item["type"]), item["idx"], json.dumps(item["geometry_emu"], sort_keys=True)))


def layout_signature(layout: dict[str, Any]) -> dict[str, Any]:
    return {
        "name": layout.get("name"), "type": layout.get("type"),
        "placeholders": placeholder_signature(layout),
    }


def check_render_report(output: Path, expected_slides: int, errors: list[str]) -> None:
    report = require_object(read_json(output / "render_report.json"), "render_report", errors)
    for field, relative in (("pptx_sha256", "presentation.pptx"), ("pdf_sha256", "presentation.pdf")):
        path = output / relative
        if path.is_file():
            actual = hashlib.sha256(path.read_bytes()).hexdigest()
            if report.get(field) != actual:
                errors.append(f"render_report.{field} does not match final {relative}")
    if not report.get("commands"):
        errors.append("render_report.commands must record actual export/render operations")
    entries = require_array(report.get("slides"), "render_report.slides", errors)
    if [item.get("slide") if isinstance(item, dict) else None for item in entries] != list(range(1, expected_slides + 1)):
        errors.append("render_report.slides must review every final slide in order")
    required_checks = {"layout", "bounds", "fonts", "colors", "figures", "footer", "notes_sources", "export_consistency"}
    for index, entry in enumerate(entries):
        label = f"render_report.slides[{index}]"
        if not isinstance(entry, dict):
            errors.append(f"{label} must be an object")
            continue
        if entry.get("status") != "pass":
            errors.append(f"{label} visual/export status is not pass")
        checks = require_object(entry.get("checks"), f"{label}.checks", errors)
        missing = sorted(required_checks - set(checks))
        if missing:
            errors.append(f"{label} lacks review checks {', '.join(missing)}")
        for check in sorted(required_checks & set(checks)):
            if checks[check] not in {"pass", "not_applicable"}:
                errors.append(f"{label}.{check} is not pass/not_applicable")
        if not isinstance(entry.get("observations"), str) or not entry["observations"].strip():
            errors.append(f"{label}.observations must record page-level inspection evidence")


def command_audit(args: argparse.Namespace) -> int:
    errors: list[str] = []
    warnings: list[str] = []
    case = read_json(args.case)
    if not isinstance(case, dict) or "case_id" not in case or "output_contract" not in case:
        raise InputError("case must contain case_id and output_contract")
    required = contract_skeleton(case["output_contract"])
    result = require_object(read_json(args.output / "result.json"), "result", errors)
    if result.get("case_id") != case["case_id"]:
        errors.append("result.case_id does not exactly match case.json")
    for path in missing_contract_paths(result, required):
        errors.append(f"missing output_contract field {path}")

    required_files = [
        "presentation.pptx", "presentation.pdf", "source_inventory.json", "deck_plan.json",
        "evidence_map.json", "speaker_notes.md", "environment_report.json", "render_report.json",
        "versions/change_log.jsonl",
    ]
    for relative in required_files:
        path = args.output / relative
        if not path.is_file() or path.stat().st_size == 0:
            errors.append(f"missing or empty required artifact {relative}")

    final = inspect_pptx(args.output / "presentation.pptx")
    template = inspect_pptx(args.template)
    starting = inspect_pptx(args.starting_deck) if args.starting_deck else None
    write_json(args.output / "final_inspection.json", final)
    write_json(args.output / "template_inspection.json", template)
    if starting:
        write_json(args.output / "starting_inspection.json", starting)
    errors.extend(f"final PPTX: {item}" for item in final["errors"])
    for item in template["errors"]:
        # A supplied template often ships legacy sample slides with their own bounds
        # or aspect defects. They are not the participant's pages and the final deck
        # is rebuilt and checked separately, so they warn instead of failing the run.
        if item.startswith("slide "):
            warnings.append(f"template PPTX pre-existing defect (final deck is checked separately): {item}")
        else:
            errors.append(f"template PPTX: {item}")
    if starting:
        warnings.extend(f"starting PPTX pre-existing defect (final deck is checked separately): {item}" for item in starting["errors"])
    warnings.extend(f"final PPTX: {item}" for item in final["warnings"])
    warnings.extend(f"template PPTX: {item}" for item in template["warnings"])
    if final["slide_count"] != args.expected_slides:
        errors.append(f"PPTX has {final['slide_count']} slides; expected {args.expected_slides}")
    if final["slide_size_emu"] != template["slide_size_emu"]:
        errors.append("final slide size differs from actual template")

    template_layouts: dict[str, list[dict[str, Any]]] = {}
    for layout in template["layouts"]:
        template_layouts.setdefault(layout["name"], []).append(layout)
    final_layout_signatures = [json.dumps(layout_signature(layout), sort_keys=True) for layout in final["layouts"]]
    for layout in template["layouts"]:
        if json.dumps(layout_signature(layout), sort_keys=True) not in final_layout_signatures:
            errors.append(f"template layout {layout['name']!r} or its placeholder geometry was not preserved")
    for slide in final["slides"]:
        number = slide["slide"]
        name = slide.get("layout_name")
        candidates = template_layouts.get(name, [])
        if not candidates:
            errors.append(f"slide {number} uses layout {name!r} absent from actual template")
            continue
        final_layout = layout_by_part(final, slide.get("layout"))
        final_master = next((item for item in final["masters"] if item["part"] == slide.get("master")), {})
        match_found = False
        for candidate in candidates:
            template_master = next((item for item in template["masters"] if item["part"] == candidate["master"]), {})
            if theme_fingerprint(final, final_master.get("theme")) == theme_fingerprint(template, template_master.get("theme")):
                match_found = True
                if layout_signature(final_layout) != layout_signature(candidate):
                    errors.append(f"slide {number} layout name/theme match but placeholder/type/geometry inheritance differs")
                if placeholder_signature(final_master) != placeholder_signature(template_master):
                    errors.append(f"slide {number} master placeholder geometry differs from the template master")
                if effective_hf(final_layout, final_master) != effective_hf(candidate, template_master):
                    errors.append(f"slide {number} changes inherited footer/date/slide-number settings")
                break
        if not match_found:
            errors.append(f"slide {number} does not preserve its template layout's theme fonts/colors")
        if not slide.get("notes_text"):
            errors.append(f"slide {number} has no nonempty speaker-notes body")
        for shape in slide["shapes"]:
            for size in shape["effective_font_sizes_pt"]:
                if size < args.min_font_pt:
                    errors.append(f"slide {number} shape {shape['name']!r} has effective font {size:g} pt below {args.min_font_pt:g} pt")

    try:
        pages = pdf_page_count(args.output / "presentation.pdf")
        if pages != args.expected_slides:
            errors.append(f"PDF has {pages} pages; expected {args.expected_slides}")
    except (InputError, OSError) as exc:
        errors.append(str(exc))
    preview_dir = args.output / "previews"
    actual_previews = sorted(path.name for path in preview_dir.glob("*.png")) if preview_dir.is_dir() else []
    expected_previews = [f"slide-{number:03d}.png" for number in range(1, args.expected_slides + 1)]
    if actual_previews != expected_previews:
        errors.append("PNG preview names/count do not exactly match fixed slide count")
    dimensions = []
    for name in expected_previews:
        try:
            dimensions.append(png_dimensions(preview_dir / name))
        except (InputError, OSError) as exc:
            errors.append(str(exc))
    if dimensions and len(set(dimensions)) != 1:
        warnings.append("PNG preview dimensions differ across slides")
    check_render_report(args.output, args.expected_slides, errors)

    source_ids = check_sources(args.output, errors)
    plan = require_object(read_json(args.output / "deck_plan.json"), "deck_plan", errors)
    if plan.get("case_id") != case["case_id"]:
        errors.append("deck_plan.case_id does not exactly match case.json")
    constraints = require_object(plan.get("constraints"), "deck_plan.constraints", errors)
    for field in ("audience", "goal"):
        if not isinstance(constraints.get(field), str) or not constraints[field].strip():
            errors.append(f"deck_plan.constraints.{field} is required")
    if constraints.get("slide_count") != args.expected_slides:
        errors.append("deck_plan.constraints.slide_count differs from fixed slide count")
    if constraints.get("total_seconds") != args.expected_seconds:
        errors.append("deck_plan.constraints.total_seconds differs from fixed seconds")
    plan_slides = require_array(plan.get("slides"), "deck_plan.slides", errors)
    if [item.get("slide") if isinstance(item, dict) else None for item in plan_slides] != list(range(1, args.expected_slides + 1)):
        errors.append("deck_plan.slides must contain exactly the ordered fixed slides")
    total = 0.0
    for index, slide in enumerate(plan_slides):
        label = f"deck_plan.slides[{index}]"
        if not isinstance(slide, dict):
            errors.append(f"{label} must be an object")
            continue
        seconds = slide.get("planned_seconds")
        if not isinstance(seconds, (int, float)) or isinstance(seconds, bool) or seconds <= 0:
            errors.append(f"{label}.planned_seconds must be positive")
        else:
            total += seconds
        if not isinstance(slide.get("layout"), str) or not slide["layout"]:
            errors.append(f"{label}.layout is required")
        elif index < len(final["slides"]) and slide["layout"] not in {final["slides"][index].get("layout_name"), final["slides"][index].get("layout")}:
            errors.append(f"{label}.layout does not match final PPTX relationship")
        if not isinstance(slide.get("speaker_notes"), str) or not slide["speaker_notes"].strip():
            errors.append(f"{label}.speaker_notes is required")
        if not isinstance(slide.get("uncertainty"), str) or not slide["uncertainty"].strip():
            errors.append(f"{label}.uncertainty is required")
        if slide.get("kind") != "administrative":
            check_bindings(slide.get("source_locators"), f"{label}.source_locators", source_ids, errors)
        if starting and index < len(final["slides"]):
            source_number = slide.get("source_slide")
            if isinstance(source_number, int) and not isinstance(source_number, bool) and 1 <= source_number <= len(starting["slides"]):
                source_slide = starting["slides"][source_number - 1]
                final_slide = final["slides"][index]
                normalize = lambda value: re.sub(r"\s+", " ", str(value or "")).strip()
                if source_slide.get("notes_text") and normalize(source_slide["notes_text"]) not in normalize(final_slide.get("notes_text")):
                    errors.append(f"slide {index + 1} does not preserve starting-slide speaker notes")
                source_media = {picture.get("media_sha256") for picture in source_slide.get("pictures", []) if picture.get("media_sha256")}
                final_media = {picture.get("media_sha256") for picture in final_slide.get("pictures", []) if picture.get("media_sha256")}
                if not source_media.issubset(final_media):
                    errors.append(f"slide {index + 1} does not preserve all starting-slide image media")
            elif source_number is not None:
                errors.append(f"{label}.source_slide does not identify a starting slide")
    if abs(total - args.expected_seconds) > 1e-6:
        errors.append(f"deck plan seconds sum to {total:g}; expected {args.expected_seconds}")

    evidence_map = require_object(read_json(args.output / "evidence_map.json"), "evidence_map", errors)
    mapped = require_array(evidence_map.get("slides"), "evidence_map.slides", errors)
    if [item.get("slide") if isinstance(item, dict) else None for item in mapped] != list(range(1, args.expected_slides + 1)):
        errors.append("evidence_map.slides must contain exactly the ordered fixed slides")
    for index, slide in enumerate(mapped):
        label = f"evidence_map.slides[{index}]"
        if not isinstance(slide, dict):
            errors.append(f"{label} must be an object")
            continue
        kind = slide.get("kind", "evidence")
        strength = slide.get("evidence_strength")
        if strength not in ALLOWED_STRENGTHS:
            errors.append(f"{label}.evidence_strength is invalid")
        if kind == "administrative":
            if slide.get("claim") is not None or strength != "not_applicable":
                errors.append(f"{label} administrative page must have null claim/not_applicable strength")
        else:
            if not isinstance(slide.get("claim"), str) or not slide["claim"].strip():
                errors.append(f"{label}.claim is required")
            if strength == "not_applicable":
                errors.append(f"{label} substantive page cannot use not_applicable strength")
            check_bindings(slide.get("sources"), f"{label}.sources", source_ids, errors)
        for field in ("speaker_notes", "uncertainty"):
            if not isinstance(slide.get(field), str) or not slide[field].strip():
                errors.append(f"{label}.{field} is required")
        if index < len(plan_slides) and isinstance(plan_slides[index], dict):
            planned = plan_slides[index]
            if slide.get("claim") != planned.get("claim"):
                errors.append(f"{label}.claim differs from deck_plan")
            if slide.get("sources") != planned.get("source_locators"):
                errors.append(f"{label}.sources differ from deck_plan source_locators")
            if slide.get("speaker_notes") != planned.get("speaker_notes"):
                normalize = lambda value: re.sub(r"\s+", " ", str(value or "")).strip()
                if normalize(planned.get("speaker_notes")) not in normalize(slide.get("speaker_notes")):
                    errors.append(f"{label}.speaker_notes do not retain deck_plan notes")
        if index < len(final["slides"]):
            normalize = lambda value: re.sub(r"\s+", " ", str(value or "")).strip()
            if normalize(slide.get("speaker_notes")) not in normalize(final["slides"][index].get("notes_text")):
                errors.append(f"{label}.speaker_notes do not match the actual PPTX notes part")

    try:
        records = [
            json.loads(line) for line in (args.output / "versions/change_log.jsonl").read_text(encoding="utf-8").splitlines()
            if line.strip()
        ]
        if not records:
            errors.append("change_log.jsonl must contain at least one record")
        for index, record in enumerate(records):
            if not isinstance(record, dict):
                errors.append(f"change log record {index + 1} must be an object")
                continue
            for field in ("version", "change", "reason", "files", "affected_slides", "status"):
                if field not in record or record[field] in (None, "", []):
                    errors.append(f"change log record {index + 1} lacks {field}")
    except (OSError, UnicodeError, json.JSONDecodeError) as exc:
        errors.append(f"invalid versions/change_log.jsonl: {exc}")

    if errors and str(result.get("status", "")).lower() in {"complete", "completed", "success", "succeeded"}:
        errors.append("result claims complete/success despite audit failures")
    report = {
        "case_id": case["case_id"], "status": "fail" if errors else "pass",
        "expected_slides": args.expected_slides, "expected_seconds": args.expected_seconds,
        "min_font_pt": args.min_font_pt, "errors": sorted(set(errors)),
        "warnings": sorted(set(warnings)),
        "scope": "Technical/structural checks only; scientific and presentation quality are not certified.",
    }
    write_json(args.report, report)
    if errors:
        for error in sorted(set(errors)):
            print(f"FAIL: {error}", file=sys.stderr)
        return 1
    for warning in sorted(set(warnings)):
        print(f"WARN: {warning}", file=sys.stderr)
    print(f"PASS: {args.expected_slides} slides and whole-deck technical checks; not scientific certification")
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description=__doc__)
    subparsers = parser.add_subparsers(dest="command", required=True)
    init = subparsers.add_parser("init-result", help="Create or non-destructively complete result.json")
    init.add_argument("--case", type=Path, required=True)
    init.add_argument("--output", type=Path, required=True)
    init.set_defaults(function=command_init)
    inspect = subparsers.add_parser("inspect-pptx", help="Inspect actual PPTX inheritance and formatting")
    inspect.add_argument("--pptx", type=Path, required=True)
    inspect.add_argument("--report", type=Path, required=True)
    inspect.set_defaults(function=command_inspect)
    audit = subparsers.add_parser("audit", help="Audit whole-deck template adaptation")
    audit.add_argument("--case", type=Path, required=True)
    audit.add_argument("--output", type=Path, required=True)
    audit.add_argument("--template", type=Path, required=True)
    audit.add_argument("--starting-deck", type=Path)
    audit.add_argument("--expected-slides", type=int, required=True)
    audit.add_argument("--expected-seconds", type=int, required=True)
    audit.add_argument("--min-font-pt", type=float, required=True)
    audit.add_argument("--report", type=Path, required=True)
    audit.set_defaults(function=command_audit)
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    if getattr(args, "expected_slides", 1) < 1 or getattr(args, "expected_seconds", 1) < 1 or getattr(args, "min_font_pt", 1.0) <= 0:
        parser.error("expected slides/seconds and minimum font size must be positive")
    try:
        return args.function(args)
    except InputError as exc:
        print(f"INPUT ERROR: {exc}", file=sys.stderr)
        return 2
    except OSError as exc:
        print(f"FILE ERROR: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
