#!/usr/bin/env python3
"""Export the final PPTX to PDF and per-slide PNGs with honest page QA.

Exporters: LibreOffice/soffice when discovered, explicit PowerPoint COM, or a
clearly labeled limited PyMuPDF/python-pptx renderer. PDF-to-PNG uses PyMuPDF or
Poppler. No renderer fabricates visual-review passes; review JSON is required
before render_report.slides can pass.
"""
from __future__ import annotations

import argparse
import hashlib
import importlib
import json
import os
import platform
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any

DECK_CHECKS = ("layout", "bounds", "fonts", "colors", "figures", "footer", "notes_sources", "export_consistency")


class RenderError(Exception):
    pass


def write_json(path: Path, value: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(value, ensure_ascii=False, indent=2, sort_keys=True) + "\n", encoding="utf-8")


def digest(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def module_version(name: str) -> str | None:
    try:
        module = importlib.import_module(name)
    except ImportError:
        return None
    return str(getattr(module, "__version__", getattr(module, "VersionBind", "available")))


def discover() -> dict[str, Any]:
    return {
        "platform": platform.platform(),
        "python": sys.version.split()[0],
        "soffice": shutil.which("soffice"),
        "libreoffice": shutil.which("libreoffice"),
        "pdftoppm": shutil.which("pdftoppm"),
        "python-pptx": module_version("pptx"),
        "pymupdf": module_version("pymupdf") or module_version("fitz"),
        "Pillow": module_version("PIL"),
    }


def run_command(command: list[str], timeout: int = 180) -> dict[str, Any]:
    try:
        completed = subprocess.run(command, capture_output=True, text=True, timeout=timeout, check=False)
    except (OSError, subprocess.TimeoutExpired) as exc:
        raise RenderError(f"command failed to start or timed out: {command!r}: {exc}") from exc
    record = {"command": command, "returncode": completed.returncode, "stdout": completed.stdout[-4000:], "stderr": completed.stderr[-4000:]}
    if completed.returncode:
        raise RenderError(f"exporter returned {completed.returncode}: {completed.stderr.strip() or completed.stdout.strip()}")
    return record


def libreoffice_export(source: Path, target: Path, executable: Path) -> tuple[list[dict[str, Any]], list[str]]:
    commands: list[dict[str, Any]] = []
    with tempfile.TemporaryDirectory(prefix="talk-lo-profile-") as profile:
        command = [str(executable), "--headless", f"-env:UserInstallation={Path(profile).as_uri()}", "--convert-to", "pdf", "--outdir", str(target.parent), str(source)]
        commands.append(run_command(command))
    produced = target.parent / (source.stem + ".pdf")
    if produced != target:
        if not produced.is_file():
            raise RenderError(f"LibreOffice did not produce expected {produced.name}")
        produced.replace(target)
    if not target.is_file() or not target.read_bytes().startswith(b"%PDF-"):
        raise RenderError("LibreOffice did not create a genuine PDF")
    return commands, []


def powerpoint_export(source: Path, target: Path) -> tuple[list[dict[str, Any]], list[str]]:
    if os.name != "nt":
        raise RenderError("PowerPoint COM export is available only on Windows")
    try:
        import pythoncom
        import win32com.client
    except ImportError as exc:
        raise RenderError(f"PowerPoint COM requested but pywin32 is unavailable: {exc}") from exc
    app = presentation = None
    try:
        pythoncom.CoInitialize()
        app = win32com.client.DispatchEx("PowerPoint.Application")
        presentation = app.Presentations.Open(str(source.resolve()), WithWindow=False)
        presentation.SaveAs(str(target.resolve()), 32)  # ppSaveAsPDF
    except Exception as exc:
        raise RenderError(f"PowerPoint COM export failed: {type(exc).__name__}: {exc}") from exc
    finally:
        if presentation is not None:
            presentation.Close()
        if app is not None:
            app.Quit()
        pythoncom.CoUninitialize()
    if not target.is_file() or not target.read_bytes().startswith(b"%PDF-"):
        raise RenderError("PowerPoint COM did not create a genuine PDF")
    return [{"command": ["PowerPoint.COM", "Presentations.Open", "SaveAs(ppSaveAsPDF)"], "returncode": 0}], []


def has_cjk(text: str) -> bool:
    """True when the text needs a CJK-capable font, not the Latin built-in."""
    for character in text:
        code = ord(character)
        if 0x2E80 <= code <= 0x9FFF or 0x3000 <= code <= 0x303F or 0xFF00 <= code <= 0xFFEF or 0x3040 <= code <= 0x30FF:
            return True
    return False


CJK_FONT_CANDIDATES = (
    ("C:/Windows/Fonts/msyh.ttc", "MSCJK"),
    ("C:/Windows/Fonts/simhei.ttf", "MSCJK"),
    ("/System/Library/Fonts/PingFang.ttc", "MSCJK"),
    ("/System/Library/Fonts/STHeiti Medium.ttc", "MSCJK"),
    ("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", "MSCJK"),
    ("/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc", "MSCJK"),
)


def discover_cjk_font() -> tuple[str | None, str | None]:
    """Find a real CJK font file so the preview keeps glyphs and Latin spacing."""
    for path, name in CJK_FONT_CANDIDATES:
        if Path(path).is_file():
            return name, path
    return None, None


def draw_text(page: Any, rect: Any, text: str, size: float, fontname: str) -> tuple[float, float, str]:
    """Place text with a glyph-complete font, shrinking before dropping it.

    The built-in Helvetica has no CJK glyphs, so Chinese text used to export as "?".
    A discovered system CJK font keeps both the glyphs and normal Latin spacing;
    a tight box is retried at a smaller size instead of silently losing the text.
    """
    current = size
    remaining = -1.0
    while current >= 8:
        remaining = page.insert_textbox(rect, text, fontsize=current, fontname=fontname, color=(0.08, 0.08, 0.08), align=0)
        if remaining >= 0:
            return remaining, current, fontname
        current -= 1
    remaining = page.insert_textbox(rect, text, fontsize=8, fontname=fontname, color=(0.08, 0.08, 0.08), align=0)
    return remaining, 8.0, fontname


def shape_font_size(shape: Any) -> float:
    sizes: list[float] = []
    if getattr(shape, "has_text_frame", False):
        for paragraph in shape.text_frame.paragraphs:
            if paragraph.font.size:
                sizes.append(paragraph.font.size.pt)
            for run in paragraph.runs:
                if run.font.size:
                    sizes.append(run.font.size.pt)
    return max(sizes) if sizes else 18.0


def python_export(source: Path, target: Path) -> tuple[list[dict[str, Any]], list[str]]:
    """Render actual final PPTX objects, explicitly not a PowerPoint-fidelity export."""
    try:
        import pymupdf as pdf
        from pptx import Presentation
        from pptx.enum.shapes import MSO_SHAPE_TYPE
    except ImportError:
        try:
            import fitz as pdf
            from pptx import Presentation
            from pptx.enum.shapes import MSO_SHAPE_TYPE
        except ImportError as exc:
            raise RenderError(f"limited Python renderer needs pymupdf and python-pptx: {exc}") from exc
    prs = Presentation(str(source))
    doc = pdf.open()
    warnings = ["Limited Python renderer: theme inheritance, SmartArt, charts, animation, advanced fonts, and exact Office line breaking are not fully reproduced."]
    cjk_name, cjk_file = discover_cjk_font()
    if cjk_name is None:
        warnings.append("No CJK-capable font was found on this machine; Chinese/Japanese/Korean glyphs in the previews are not reliable and must be checked in a full-fidelity renderer.")
    for number, slide in enumerate(prs.slides, 1):
        page = doc.new_page(width=prs.slide_width / 12700, height=prs.slide_height / 12700)
        page.draw_rect(page.rect, fill=(1, 1, 1), color=None)
        if cjk_name is not None:
            try:
                page.insert_font(fontname=cjk_name, fontfile=cjk_file)
            except Exception as exc:
                warnings.append(f"could not register the CJK font {cjk_file}: {type(exc).__name__}: {exc}")
        for shape in slide.shapes:
            try:
                if None in (shape.left, shape.top, shape.width, shape.height):
                    warnings.append(f"slide {number}: {shape.name} has no explicit geometry and was not rendered")
                    continue
                rect = pdf.Rect(shape.left / 12700, shape.top / 12700, (shape.left + shape.width) / 12700, (shape.top + shape.height) / 12700)
                if shape.shape_type == MSO_SHAPE_TYPE.PICTURE or shape.element.tag.endswith("}pic"):
                    # A picture that fills a layout placeholder is still a p:pic element
                    # (its shape_type is PLACEHOLDER), so test the XML tag as well.
                    page.insert_image(rect, stream=shape.image.blob, keep_proportion=True)
                    if shape.crop_left or shape.crop_right or shape.crop_top or shape.crop_bottom:
                        warnings.append(f"slide {number}: picture crop {shape.name} requires external-renderer verification")
                elif getattr(shape, "has_text_frame", False) and shape.text.strip():
                    text = shape.text
                    fontname = cjk_name if (cjk_name and has_cjk(text)) else "helv"
                    remaining, used, _ = draw_text(page, rect, text, shape_font_size(shape), fontname)
                    if fontname != "helv" and "cjk_font" not in warnings:
                        warnings.append(f"CJK text was drawn with {cjk_file or fontname}; glyph coverage and line breaking differ from the theme font and need full-fidelity comparison.")
                    if remaining < 0:
                        warnings.append(f"slide {number}: limited renderer could not fit the text of {shape.name} even at 8 pt")
                    elif used < shape_font_size(shape):
                        warnings.append(f"slide {number}: limited renderer shrank {shape.name} from {shape_font_size(shape):g} pt to {used:g} pt to keep the text visible")
                elif getattr(shape, "has_table", False):
                    for r, row in enumerate(shape.table.rows):
                        for c, cell in enumerate(row.cells):
                            if cell.text.strip():
                                cell_rect = pdf.Rect(rect.x0 + rect.width * c / len(row.cells), rect.y0 + rect.height * r / len(shape.table.rows), rect.x0 + rect.width * (c + 1) / len(row.cells), rect.y0 + rect.height * (r + 1) / len(shape.table.rows))
                                page.insert_textbox(cell_rect, cell.text, fontsize=12, fontname="helv")
                elif getattr(shape, "has_chart", False):
                    warnings.append(f"slide {number}: chart {shape.name} was not rendered by limited Python renderer")
            except Exception as exc:
                warnings.append(f"slide {number}: could not render {shape.name}: {type(exc).__name__}: {exc}")
    doc.set_metadata({"title": source.stem, "author": "", "subject": "Limited direct render of final PPTX", "creator": "render_deck.py", "producer": "PyMuPDF", "creationDate": "D:20000101000000Z", "modDate": "D:20000101000000Z"})
    doc.save(target, garbage=4, deflate=True)
    doc.close()
    return [{"command": ["python-pptx", "parse final PPTX", "PyMuPDF", "write PDF"], "returncode": 0}], warnings


def pdf_to_png(pdf_path: Path, preview_dir: Path, dpi: int, poppler: str | None) -> tuple[list[dict[str, Any]], int]:
    commands: list[dict[str, Any]] = []
    if poppler:
        prefix = preview_dir / "page"
        commands.append(run_command([poppler, "-png", "-r", str(dpi), str(pdf_path), str(prefix)]))
        pages = sorted(preview_dir.glob("page-*.png"), key=lambda p: int(p.stem.split("-")[-1]))
        for number, page in enumerate(pages, 1):
            page.replace(preview_dir / f"slide-{number:03d}.png")
        return commands, len(pages)
    try:
        import pymupdf as pdf
    except ImportError:
        try:
            import fitz as pdf
        except ImportError as exc:
            raise RenderError("PDF-to-PNG needs discovered pdftoppm or PyMuPDF") from exc
    doc = pdf.open(pdf_path)
    for number, page in enumerate(doc, 1):
        pixmap = page.get_pixmap(dpi=dpi, alpha=False)
        pixmap.save(preview_dir / f"slide-{number:03d}.png")
    count = len(doc)
    doc.close()
    commands.append({"command": ["PyMuPDF", f"get_pixmap(dpi={dpi})", "save slide-NNN.png"], "returncode": 0})
    return commands, count


def load_review(path: Path | None, count: int, checks: tuple[str, ...]) -> list[dict[str, Any]]:
    if path is None:
        return []
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, UnicodeError, json.JSONDecodeError) as exc:
        raise RenderError(f"cannot read page review {path}: {exc}") from exc
    entries = data.get("slides") if isinstance(data, dict) else None
    if not isinstance(entries, list) or [e.get("slide") if isinstance(e, dict) else None for e in entries] != list(range(1, count + 1)):
        raise RenderError("review JSON must contain one ordered record per final slide")
    for i, entry in enumerate(entries, 1):
        if entry.get("status") not in {"pass", "fail", "unknown"}:
            raise RenderError(f"review slide {i} has invalid status")
        if not isinstance(entry.get("observations"), str) or not entry["observations"].strip():
            raise RenderError(f"review slide {i} lacks actual observations")
        record_checks = entry.get("checks")
        if not isinstance(record_checks, dict) or set(record_checks) != set(checks):
            raise RenderError(f"review slide {i} must provide exactly the required page checks")
        if any(value not in {"pass", "fail", "unknown", "not_applicable"} for value in record_checks.values()):
            raise RenderError(f"review slide {i} has invalid check value")
        if entry["status"] == "pass" and any(value not in {"pass", "not_applicable"} for value in record_checks.values()):
            raise RenderError(f"review slide {i} claims pass despite unresolved checks")
    return entries


def export(args: argparse.Namespace) -> dict[str, Any]:
    tools = discover()
    commands: list[dict[str, Any]] = []
    warnings: list[str] = []
    if not args.pptx.is_file():
        raise RenderError(f"final PPTX does not exist: {args.pptx}")
    with tempfile.TemporaryDirectory(prefix="talk-render-") as temporary:
        temp = Path(temporary)
        pdf_path = temp / "presentation.pdf"
        preview_temp = temp / "previews"
        preview_temp.mkdir()
        exporter = args.exporter
        if exporter == "auto":
            soffice = args.soffice or tools["soffice"] or tools["libreoffice"]
            exporter = "libreoffice" if soffice else "python"
        if exporter == "libreoffice":
            executable = args.soffice or tools["soffice"] or tools["libreoffice"]
            if not executable:
                raise RenderError("LibreOffice/soffice was not discovered; choose another available exporter, without claiming success")
            new_commands, new_warnings = libreoffice_export(args.pptx, pdf_path, Path(executable))
        elif exporter == "powerpoint":
            new_commands, new_warnings = powerpoint_export(args.pptx, pdf_path)
        elif exporter == "python":
            new_commands, new_warnings = python_export(args.pptx, pdf_path)
        else:
            raise RenderError(f"unsupported exporter {exporter}")
        commands.extend(new_commands)
        warnings.extend(new_warnings)
        png_commands, count = pdf_to_png(pdf_path, preview_temp, args.dpi, tools["pdftoppm"])
        commands.extend(png_commands)
        if count != args.expected_slides:
            raise RenderError(f"rendered {count} PDF/PNG pages; fixed slide count is {args.expected_slides}")
        args.output_dir.mkdir(parents=True, exist_ok=True)
        final_pdf = args.output_dir / "presentation.pdf"
        shutil.copyfile(pdf_path, final_pdf)
        final_previews = args.output_dir / "previews"
        final_previews.mkdir(parents=True, exist_ok=True)
        for old in final_previews.glob("*.png"):
            old.unlink()
        for source in sorted(preview_temp.glob("slide-*.png")):
            shutil.copyfile(source, final_previews / source.name)
    reviews = load_review(args.review, args.expected_slides, args.checks)
    slides: list[dict[str, Any]] = []
    for number in range(1, args.expected_slides + 1):
        if reviews:
            entry = dict(reviews[number - 1])
        else:
            entry = {"slide": number, "status": "unknown", "observations": "PDF/PNG counts match the final PPTX input; visual inspection has not been recorded, so no quality pass is claimed.", "checks": {key: "unknown" for key in args.checks}}
            entry["checks"]["export_consistency"] = "pass"
        slides.append(entry)
    complete = all(entry["status"] == "pass" for entry in slides)
    return {
        "status": "pass" if complete else "review_required", "exporter": exporter,
        "tools": tools, "commands": commands, "warnings": sorted(set(warnings)),
        "pptx_sha256": digest(args.pptx), "pdf_sha256": digest(args.output_dir / "presentation.pdf"),
        "pdf": "presentation.pdf", "previews": [f"previews/slide-{n:03d}.png" for n in range(1, args.expected_slides + 1)],
        "slides": slides,
        "limitations": "Export/count validation is not scientific certification. Limited Python rendering requires visual comparison in a full-fidelity renderer when available.",
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--pptx", type=Path, required=True)
    parser.add_argument("--output-dir", type=Path, required=True)
    parser.add_argument("--expected-slides", type=int, required=True)
    parser.add_argument("--exporter", choices=("auto", "libreoffice", "powerpoint", "python"), default="auto")
    parser.add_argument("--soffice", type=Path)
    parser.add_argument("--review", type=Path, help="JSON with actual ordered page-level observations/checks")
    parser.add_argument("--report", type=Path)
    parser.add_argument("--dpi", type=int, default=144)
    parser.add_argument("--require-reviewed", action="store_true")
    parser.set_defaults(checks=DECK_CHECKS)
    args = parser.parse_args(argv)
    if args.expected_slides < 1 or args.dpi < 72:
        parser.error("expected slides must be positive and DPI must be at least 72")
    report_path = args.report or args.output_dir / "render_report.json"
    try:
        report = export(args)
        write_json(report_path, report)
        print(f"EXPORTED: {args.expected_slides} PDF pages and PNGs; status={report['status']}")
        if args.require_reviewed and report["status"] != "pass":
            print("FAIL: page-level review is incomplete", file=sys.stderr)
            return 1
        return 0
    except Exception as exc:
        report = {"status": "fail", "errors": [f"{type(exc).__name__}: {exc}"], "tools": discover(), "commands": [], "slides": [], "pptx": str(args.pptx)}
        write_json(report_path, report)
        print(f"RENDER ERROR: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
