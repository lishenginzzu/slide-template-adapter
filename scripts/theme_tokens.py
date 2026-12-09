#!/usr/bin/env python3
"""Extract a deck's design tokens from the PPTX package itself.

The template, not taste, decides the deck's grid, type scale and colour. This
tool reads the real package with the standard library only and writes
``design_tokens.json``: slide size, theme fonts and colour scheme, and every
layout with its placeholder geometry, all in EMU plus inches.

It also reports what it could **not** establish — an embedded font reference is
not an installed font, and a placeholder's inherited size is not visible here —
so the file never overstates what the package proves.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import posixpath
import sys
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

EMU_PER_INCH = 914400
EMU_PER_POINT = 12700
NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}
COLOUR_SLOTS = ("dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3",
                "accent4", "accent5", "accent6", "hlink", "folHlink")


def local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def inches(emu: Optional[int]) -> Optional[float]:
    if emu is None:
        return None
    return round(emu / EMU_PER_INCH, 4)


def points(emu: Optional[int]) -> Optional[float]:
    if emu is None:
        return None
    return round(emu / EMU_PER_POINT, 2)


def read_xml(archive: zipfile.ZipFile, name: str) -> Optional[ET.Element]:
    try:
        with archive.open(name) as handle:
            return ET.fromstring(handle.read())
    except (KeyError, ET.ParseError):
        return None


def relationships(archive: zipfile.ZipFile, part: str) -> Dict[str, str]:
    """Relationship id -> target part name, resolved against the owning part."""
    directory, filename = posixpath.split(part)
    rels_name = posixpath.join(directory, "_rels", filename + ".rels")
    root = read_xml(archive, rels_name)
    result: Dict[str, str] = {}
    if root is None:
        return result
    for rel in root:
        rel_id = rel.get("Id")
        target = rel.get("Target")
        if not rel_id or not target:
            continue
        if target.startswith("/"):
            resolved = target.lstrip("/")
        else:
            resolved = posixpath.normpath(posixpath.join(directory, target))
        result[rel_id] = resolved
    return result


def colour_of(element: Optional[ET.Element]) -> Optional[str]:
    if element is None:
        return None
    for child in element:
        name = local(child.tag)
        if name == "srgbClr":
            return "#" + (child.get("val") or "").upper()
        if name == "sysClr":
            value = child.get("lastClr")
            return "#" + value.upper() if value else None
    return None


def theme_tokens(archive: zipfile.ZipFile, theme_part: str) -> Dict[str, Any]:
    root = read_xml(archive, theme_part)
    if root is None:
        return {}
    tokens: Dict[str, Any] = {"part": theme_part}
    # The parsed root is normally <a:theme> itself; tolerate a wrapper element.
    theme = root if local(root.tag) == "theme" else root.find("a:theme", NS)
    if theme is not None:
        tokens["name"] = theme.get("name")
    scheme = root.find("a:themeElements/a:clrScheme", NS)
    if scheme is not None:
        tokens["colour_scheme_name"] = scheme.get("name")
        colours: Dict[str, Optional[str]] = {}
        for slot in COLOUR_SLOTS:
            node = scheme.find(f"a:{slot}", NS)
            colours[slot] = colour_of(node)
        tokens["colours"] = colours
    fonts = root.find("a:themeElements/a:fontScheme", NS)
    if fonts is not None:
        tokens["font_scheme_name"] = fonts.get("name")
        font_tokens: Dict[str, Any] = {}
        for role in ("majorFont", "minorFont"):
            node = fonts.find(f"a:{role}", NS)
            if node is None:
                continue
            entry: Dict[str, Any] = {}
            for script in ("latin", "ea", "cs"):
                child = node.find(f"a:{script}", NS)
                entry[script] = child.get("typeface") if child is not None else None
            font_tokens[role] = entry
        tokens["fonts"] = font_tokens
    return tokens


def placeholder_record(shape: ET.Element) -> Optional[Dict[str, Any]]:
    ph = shape.find("p:nvSpPr/p:nvPr/p:ph", NS)
    if ph is None:
        return None
    c_nv_pr = shape.find("p:nvSpPr/p:cNvPr", NS)
    xfrm = shape.find("p:spPr/a:xfrm", NS)
    geometry: Dict[str, Any] = {}
    if xfrm is not None:
        off = xfrm.find("a:off", NS)
        ext = xfrm.find("a:ext", NS)
        if off is not None:
            geometry["x_emu"] = int(off.get("x", 0))
            geometry["y_emu"] = int(off.get("y", 0))
        if ext is not None:
            geometry["w_emu"] = int(ext.get("cx", 0))
            geometry["h_emu"] = int(ext.get("cy", 0))
        if geometry:
            geometry["x_in"] = inches(geometry.get("x_emu"))
            geometry["y_in"] = inches(geometry.get("y_emu"))
            geometry["w_in"] = inches(geometry.get("w_emu"))
            geometry["h_in"] = inches(geometry.get("h_emu"))
    return {
        "name": c_nv_pr.get("name") if c_nv_pr is not None else None,
        "type": ph.get("type"),
        "idx": ph.get("idx"),
        "geometry": geometry,
    }


def layout_record(archive: zipfile.ZipFile, part: str) -> Dict[str, Any]:
    root = read_xml(archive, part)
    record: Dict[str, Any] = {"part": part}
    if root is None:
        record["error"] = "unreadable layout part"
        return record
    c_sld = root.find("p:cSld", NS)
    record["name"] = c_sld.get("name") if c_sld is not None else None
    record["type"] = root.get("type")
    placeholders: List[Dict[str, Any]] = []
    for shape in root.iter():
        if local(shape.tag) != "sp":
            continue
        item = placeholder_record(shape)
        if item is not None:
            placeholders.append(item)
    record["placeholders"] = placeholders
    return record


def extract(pptx_path: Path) -> Dict[str, Any]:
    report: Dict[str, Any] = {"pptx": str(pptx_path)}
    with zipfile.ZipFile(pptx_path) as archive:
        names = set(archive.namelist())
        report["package_sha256"] = hashlib.sha256(pptx_path.read_bytes()).hexdigest()
        report["part_count"] = len(names)
        presentation_part = "ppt/presentation.xml"
        presentation = read_xml(archive, presentation_part)
        if presentation is None:
            report["error"] = "no readable ppt/presentation.xml"
            return report
        size = presentation.find("p:sldSz", NS)
        if size is not None:
            cx = int(size.get("cx", 0))
            cy = int(size.get("cy", 0))
            report["slide_size"] = {
                "cx_emu": cx, "cy_emu": cy,
                "width_in": inches(cx), "height_in": inches(cy),
                "width_mm": round(cx / EMU_PER_INCH * 25.4, 1),
                "height_mm": round(cy / EMU_PER_INCH * 25.4, 1),
                "aspect": round(cx / cy, 4) if cy else None,
                "preset": size.get("type"),
            }
        notes = presentation.find("p:notesSz", NS)
        if notes is not None:
            report["notes_size"] = {"cx_emu": int(notes.get("cx", 0)),
                                    "cy_emu": int(notes.get("cy", 0))}

        rels = relationships(archive, presentation_part)
        masters = [target for rel_id, target in rels.items()
                   if "slideMaster" in target]
        report["slide_masters"] = []
        for master_part in masters:
            master: Dict[str, Any] = {"part": master_part}
            master_root = read_xml(archive, master_part)
            if master_root is not None:
                master_rels = relationships(archive, master_part)
                theme_parts = [target for target in master_rels.values() if "theme" in target]
                if theme_parts:
                    master["theme"] = theme_tokens(archive, theme_parts[0])
                layout_parts = [target for target in master_rels.values() if "slideLayout" in target]
                master["layouts"] = [layout_record(archive, part) for part in sorted(layout_parts)]
                # footer/date/slide-number switches live on the master
                hf = master_root.find("p:hf", NS)
                if hf is not None:
                    master["header_footer"] = {key: hf.get(key) for key in
                                               ("sldNum", "hdr", "ftr", "dt")}
            report["slide_masters"].append(master)

        slides = [name for name in names
                  if name.startswith("ppt/slides/slide") and name.endswith(".xml")]
        report["slide_count"] = len(slides)

    if not report.get("slide_masters"):
        report["error"] = "no slide master found"
    report["limitations"] = [
        "A font named in the theme is not proof the font is installed on this machine.",
        "Inherited text size and spacing are not resolved here; they need the layout chain "
        "plus any local run properties.",
        "SmartArt, charts and OLE objects are counted as parts, not inspected.",
    ]
    return report


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__,
                                     formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("pptx", type=Path)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--require-aspect", default=None,
                        help="fail unless the slide aspect matches, e.g. 1.7778 for 16:9")
    args = parser.parse_args(argv)

    if not args.pptx.exists():
        print(f"ERROR: missing {args.pptx}", file=sys.stderr)
        return 2
    try:
        report = extract(args.pptx)
    except zipfile.BadZipFile as exc:
        print(f"ERROR: not a readable PPTX package: {exc}", file=sys.stderr)
        return 2

    if report.get("error"):
        print(f"ERROR: {report['error']}", file=sys.stderr)
        args.output.parent.mkdir(parents=True, exist_ok=True)
        args.output.write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n",
                               encoding="utf-8")
        return 1

    if args.require_aspect:
        aspect = (report.get("slide_size") or {}).get("aspect")
        try:
            expected = float(args.require_aspect)
        except ValueError:
            print(f"ERROR: --require-aspect must be numeric, got {args.require_aspect!r}",
                  file=sys.stderr)
            return 2
        if aspect is None or abs(aspect - expected) > 0.01:
            print(f"FAIL: slide aspect {aspect} does not match required {expected}", file=sys.stderr)
            return 1

    args.output.parent.mkdir(parents=True, exist_ok=True)
    args.output.write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n",
                           encoding="utf-8")
    size = report.get("slide_size") or {}
    layouts = sum(len(master.get("layouts", [])) for master in report["slide_masters"])
    print(f"OK: {args.pptx.name} — {size.get('width_in')}x{size.get('height_in')} in, "
          f"{len(report['slide_masters'])} master(s), {layouts} layout(s), "
          f"{report['slide_count']} slide(s) -> {args.output}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
