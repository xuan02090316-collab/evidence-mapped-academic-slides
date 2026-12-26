#!/usr/bin/env python3
"""Build an editable PPTX from a source-backed slide plan."""

from __future__ import annotations

import argparse
import hashlib
import json
import os
from pathlib import Path
import sys
import tempfile

try:
    from pptx import Presentation
    from pptx.enum.shapes import PP_PLACEHOLDER
    from pptx.dml.color import RGBColor
    from pptx.util import Inches, Pt
    from PIL import Image
except ImportError as exc:
    print(f"build_deck.py: missing dependency: {exc}; install requirements.txt or use supplied Office tools", file=sys.stderr)
    raise SystemExit(3)


def load_json(path: Path) -> dict:
    with path.open("r", encoding="utf-8-sig") as handle:
        value = json.load(handle)
    if not isinstance(value, dict):
        raise ValueError(f"Expected a JSON object: {path}")
    return value


def remove_all_slides(prs: Presentation) -> None:
    slide_ids = list(prs.slides._sldIdLst)
    for slide_id in slide_ids:
        rel_id = slide_id.rId
        prs.part.drop_rel(rel_id)
        prs.slides._sldIdLst.remove(slide_id)


def choose_layout(prs: Presentation, spec: dict, warnings: list[str]):
    layouts = [layout for master in prs.slide_masters for layout in master.slide_layouts]
    if not layouts:
        raise ValueError("Template has no slide layouts")
    requested = spec.get("layout")
    if requested:
        for layout in layouts:
            if layout.name == requested or layout.name.casefold() == str(requested).casefold():
                return layout
        warnings.append(f"Requested layout {requested!r} was not found; using a compatible fallback")
    if "layout_index" in spec:
        index = int(spec["layout_index"])
        if index < 0 or index >= len(layouts):
            raise ValueError(f"layout_index out of range: {index}")
        return layouts[index]
    role = spec.get("narrative_role") or spec.get("kind")
    preferred = ["Title Slide"] if role in {"title", "transition"} else ["Title Only", "Title and Content"]
    if spec.get("figure"):
        preferred = ["Title Only", "Blank", "Title and Content"]
    for name in preferred:
        for layout in layouts:
            if layout.name.casefold() == name.casefold():
                return layout
    return layouts[0]


def set_title(slide, text: str, slide_width: int, preserve_layout: bool = False) -> None:
    if slide.shapes.title is not None:
        title_shape = slide.shapes.title
        title_shape.text = text
        if not preserve_layout:
            title_shape.left = Inches(0.55)
            title_shape.top = Inches(0.3)
            title_shape.width = slide_width - Inches(1.1)
            title_shape.height = Inches(0.8)
            title_shape.text_frame.word_wrap = True
            for paragraph in title_shape.text_frame.paragraphs:
                paragraph.font.size = Pt(24)
                paragraph.font.bold = True
        return
    box = slide.shapes.add_textbox(Inches(0.55), Inches(0.3), slide_width - Inches(1.1), Inches(0.8))
    box.text_frame.text = text
    box.text_frame.paragraphs[0].font.size = Pt(24)
    box.text_frame.paragraphs[0].font.bold = True


def body_placeholder(slide):
    for shape in slide.placeholders:
        if shape == slide.shapes.title:
            continue
        if shape.placeholder_format.type in {PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT}:
            return shape
    return None


def format_paragraph(paragraph, size: int | None = None, bold: bool = False) -> None:
    paragraph.font.bold = bold
    if size is not None:
        paragraph.font.size = Pt(size)
    paragraph.space_after = Pt(7)


def fill_text_frame(frame, claim: str, bullets: list[str], explicit_sizes: bool = False) -> None:
    frame.clear()
    frame.word_wrap = True
    first = True
    if claim:
        paragraph = frame.paragraphs[0]
        paragraph.text = claim
        format_paragraph(paragraph, 20 if explicit_sizes else None, True)
        first = False
    for bullet in bullets:
        paragraph = frame.paragraphs[0] if first else frame.add_paragraph()
        paragraph.text = f"• {bullet}" if explicit_sizes else bullet
        format_paragraph(paragraph, 18 if explicit_sizes else None, False)
        first = False
    if first:
        frame.paragraphs[0].text = ""


def add_text_box(slide, left, top, width, height, claim: str, bullets: list[str]):
    shape = slide.shapes.add_textbox(left, top, width, height)
    fill_text_frame(shape.text_frame, claim, bullets, explicit_sizes=True)
    return shape


def add_contained_picture(slide, image_path: Path, left: int, top: int, width: int, height: int):
    with Image.open(image_path) as image:
        pixel_width, pixel_height = image.size
    if pixel_width <= 0 or pixel_height <= 0:
        raise ValueError(f"Invalid image dimensions: {image_path}")
    scale = min(width / pixel_width, height / pixel_height)
    render_width = max(1, int(pixel_width * scale))
    render_height = max(1, int(pixel_height * scale))
    render_left = int(left + (width - render_width) / 2)
    render_top = int(top + (height - render_height) / 2)
    return slide.shapes.add_picture(str(image_path), render_left, render_top, render_width, render_height)


def shape_text_hash(shape) -> str:
    text = "\n".join(node.text or "" for node in shape._element.xpath(".//a:t"))
    return hashlib.sha256(text.encode("utf-8")).hexdigest()


def add_native_table(slide, prs: Presentation, spec: dict, top=Inches(2.0)):
    columns = spec.get("columns")
    rows = spec.get("rows")
    if not isinstance(columns, list) or not columns or not all(isinstance(value, str) for value in columns):
        raise ValueError("table.columns must be a nonempty string array")
    if not isinstance(rows, list) or not rows:
        raise ValueError("table.rows must be a nonempty array")
    if any(not isinstance(row, list) or len(row) != len(columns) for row in rows):
        raise ValueError("Every table row must match the columns length")
    if len(rows) > 20 or len(columns) > 10:
        raise ValueError("Native table exceeds the 20 data-row/10-column layout limit")
    left = Inches(0.55)
    width = prs.slide_width - Inches(1.1)
    height = prs.slide_height - top - Inches(0.7)
    shape = slide.shapes.add_table(len(rows) + 1, len(columns), left, top, width, height)
    table = shape.table
    values = [columns] + rows
    for row_index, row in enumerate(table.rows):
        row.height = int(height / (len(rows) + 1))
        for column_index, cell in enumerate(row.cells):
            cell.text = str(values[row_index][column_index])
            cell.margin_left = Inches(0.06)
            cell.margin_right = Inches(0.06)
            cell.margin_top = Inches(0.03)
            cell.margin_bottom = Inches(0.03)
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor(15, 43, 75) if row_index == 0 else RGBColor(237, 244, 248) if row_index % 2 else RGBColor(248, 250, 252)
            for paragraph in cell.text_frame.paragraphs:
                paragraph.font.size = Pt(11 if row_index else 12)
                paragraph.font.bold = row_index == 0
                paragraph.font.color.rgb = RGBColor(255, 255, 255) if row_index == 0 else RGBColor(24, 39, 55)
    for merge in spec.get("merges", []):
        start = merge["start"]
        end = merge["end"]
        origin = table.cell(int(start[0]), int(start[1]))
        origin.merge(table.cell(int(end[0]), int(end[1])))
    return shape


def concise_source(spec: dict) -> str:
    raw = str(spec.get("source_file", "")).strip()
    name = raw.replace("\\", "/").rsplit("/", 1)[-1]
    locator = str(spec.get("locator", "")).strip()
    return " | ".join(part for part in [name, locator] if part)


def add_footer(slide, prs: Presentation, text: str) -> None:
    if not text:
        return
    left = Inches(0.55)
    width = prs.slide_width - Inches(1.1)
    top = prs.slide_height - Inches(0.42)
    shape = slide.shapes.add_textbox(left, top, width, Inches(0.25))
    frame = shape.text_frame
    frame.clear()
    frame.word_wrap = True
    paragraph = frame.paragraphs[0]
    paragraph.text = text
    paragraph.font.size = Pt(9)


def resolve_asset(raw_path: str, plan_path: Path, roots: list[Path]) -> Path:
    path = Path(raw_path)
    candidates = [path] if path.is_absolute() else [plan_path.parent / path] + [root / path for root in roots]
    for candidate in candidates:
        if candidate.is_file():
            return candidate.resolve()
    raise FileNotFoundError(f"Figure asset not found: {raw_path}")


def set_notes(slide, notes: str, evidence_ids: list[str], figure: dict | None, errors: list[str]) -> None:
    additions = []
    if evidence_ids:
        additions.append("Evidence IDs: " + ", ".join(evidence_ids))
    if figure:
        additions.append(f"Figure source: {figure.get('source_file', '')} {figure.get('locator', '')}".strip())
    text = "\n".join(part for part in [notes, *additions] if part)
    try:
        slide.notes_slide.notes_text_frame.text = text
    except Exception as exc:
        errors.append(f"Could not write speaker notes: {type(exc).__name__}: {exc}")


def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--plan", required=True, type=Path)
    parser.add_argument("--template", type=Path)
    parser.add_argument("--starting-deck", type=Path)
    parser.add_argument("--mode", choices=["new", "append"], default="new")
    parser.add_argument("--asset-root", action="append", default=[], type=Path)
    parser.add_argument("--output", required=True, type=Path)
    parser.add_argument("--report", required=True, type=Path)
    args = parser.parse_args()

    if args.template and args.starting_deck:
        raise ValueError("Use either --template or --starting-deck, not both")
    if args.mode == "append" and not args.starting_deck:
        raise ValueError("--mode append requires --starting-deck")
    base = args.starting_deck or args.template
    if base and not base.is_file():
        raise FileNotFoundError(f"Template/starting deck not found: {base}")
    if base and args.output.resolve() == base.resolve():
        raise ValueError("Output must not overwrite the template or starting deck")

    plan = load_json(args.plan)
    slides = plan.get("slides")
    if not isinstance(slides, list) or not slides:
        raise ValueError("deck_plan.json must contain at least one slide")
    numbers = [slide.get("number") for slide in slides]
    if numbers != list(range(1, len(slides) + 1)):
        raise ValueError("Slide numbers must be consecutive starting at 1")
    declared_count = plan.get("slide_count")
    if declared_count not in {None, 0, len(slides)}:
        raise ValueError("slide_count does not match slides length")

    prs = Presentation(str(base)) if base else Presentation()
    if args.mode == "new" and args.template:
        remove_all_slides(prs)
    warnings = []
    errors = []
    build_records = []
    starting_slide_count = len(prs.slides)

    for spec in slides:
        if not isinstance(spec, dict):
            raise ValueError("Every slide entry must be an object")
        title = str(spec.get("title", "")).strip()
        claim = str(spec.get("claim", "")).strip()
        bullets = spec.get("bullets", [])
        if not isinstance(bullets, list) or not all(isinstance(item, str) for item in bullets):
            raise ValueError(f"Slide {spec.get('number')} bullets must be a string array")
        if not title and not claim:
            raise ValueError(f"Slide {spec.get('number')} needs a title or claim")
        evidence_ids = spec.get("evidence_ids", [])
        if not isinstance(evidence_ids, list):
            raise ValueError(f"Slide {spec.get('number')} evidence_ids must be an array")

        layout = choose_layout(prs, spec, warnings)
        slide = prs.slides.add_slide(layout)
        is_title = (spec.get("narrative_role") or spec.get("kind")) == "title" or layout.name.casefold() == "title slide"
        set_title(slide, title or claim, prs.slide_width, preserve_layout=is_title)
        figure = spec.get("figure")
        table_spec = spec.get("table")
        if figure and table_spec:
            raise ValueError(f"Slide {spec['number']} supports one figure or one table per layout")
        asset_record = None

        if is_title:
            subtitle_text = "\n".join(part for part in [str(spec.get("subtitle", "")).strip(), claim] if part)
            subtitle_shape = None
            for shape in slide.placeholders:
                if shape.placeholder_format.type == PP_PLACEHOLDER.SUBTITLE:
                    subtitle_shape = shape
                    break
            if subtitle_shape is not None:
                subtitle_shape.text_frame.text = subtitle_text
            elif subtitle_text:
                add_text_box(slide, Inches(0.8), Inches(4.4), prs.slide_width - Inches(1.6), Inches(1.0), subtitle_text, [])
        elif table_spec:
            if not isinstance(table_spec, dict):
                raise ValueError(f"Slide {spec['number']} table must be an object")
            content_width = prs.slide_width - Inches(1.1)
            add_text_box(slide, Inches(0.55), Inches(1.25), content_width, Inches(0.65), claim, [])
            table_shape = add_native_table(slide, prs, table_spec)
            caption = str(table_spec.get("caption", "")).strip()
            if caption:
                caption_box = slide.shapes.add_textbox(Inches(0.55), prs.slide_height - Inches(0.72), content_width, Inches(0.25))
                caption_box.text_frame.text = caption
                caption_box.text_frame.paragraphs[0].font.size = Pt(9)
            asset_record = {
                "kind": "table",
                "shape_id": table_shape.shape_id,
                "sha256": shape_text_hash(table_shape),
                "caption": caption,
                "source_file": table_spec.get("source_file", ""),
                "locator": table_spec.get("locator", ""),
                "evidence_id": table_spec.get("evidence_id"),
            }
            add_footer(slide, prs, f"Source: {concise_source(table_spec)}")
        elif figure:
            if not isinstance(figure, dict) or not figure.get("path"): 
                raise ValueError(f"Slide {spec['number']} figure must include a path")
            image_path = resolve_asset(str(figure["path"]), args.plan, args.asset_root)
            left_margin = Inches(0.55)
            content_width = prs.slide_width - Inches(1.1)
            add_text_box(slide, left_margin, Inches(1.25), content_width, Inches(0.65), claim, [])
            content_top = Inches(2.0)
            content_height = prs.slide_height - Inches(2.75)
            text_width = int(content_width * 0.43)
            gap = Inches(0.25)
            image_left = left_margin + text_width + gap
            image_width = content_width - text_width - gap
            add_text_box(slide, left_margin, content_top, text_width, content_height, "", bullets)
            picture_shape = add_contained_picture(slide, image_path, image_left, content_top, image_width, int(content_height * 0.82))
            asset_record = {
                "kind": "picture",
                "shape_id": picture_shape.shape_id,
                "sha256": hashlib.sha256(picture_shape.image.blob).hexdigest(),
                "evidence_id": figure.get("evidence_id"),
                "path": str(image_path),
                "caption": str(figure.get("caption", "")).strip(),
                "source_file": figure.get("source_file", ""),
                "locator": figure.get("locator", ""),
            }
            caption = str(figure.get("caption", "")).strip()
            if caption:
                caption_box = slide.shapes.add_textbox(image_left, content_top + int(content_height * 0.83), image_width, Inches(0.45))
                caption_box.text_frame.word_wrap = True
                caption_box.text_frame.text = caption
                caption_box.text_frame.paragraphs[0].font.size = Pt(10)
            footer = f"Source: {concise_source(figure)}"
            add_footer(slide, prs, footer)
        else:
            placeholder_shape = body_placeholder(slide)
            if placeholder_shape is not None:
                placeholder_shape.left = Inches(0.65)
                placeholder_shape.top = Inches(1.45)
                placeholder_shape.width = prs.slide_width - Inches(1.3)
                placeholder_shape.height = prs.slide_height - Inches(2.1)
                fill_text_frame(placeholder_shape.text_frame, claim, bullets, explicit_sizes=True)
            else:
                add_text_box(slide, Inches(0.65), Inches(1.45), prs.slide_width - Inches(1.3), prs.slide_height - Inches(2.1), claim, bullets)

        set_notes(slide, str(spec.get("notes", "")).strip(), evidence_ids, figure if isinstance(figure, dict) else None, errors)
        build_records.append({
            "slide": starting_slide_count + int(spec["number"]),
            "plan_slide": spec["number"],
            "title": title,
            "layout": slide.slide_layout.name,
            "evidence_ids": evidence_ids,
            "has_figure": bool(figure),
            "has_table": bool(table_spec),
            "asset": asset_record,
        })

    args.output.parent.mkdir(parents=True, exist_ok=True)
    fd, temp_name = tempfile.mkstemp(suffix=".pptx", dir=args.output.parent)
    os.close(fd)
    try:
        prs.save(temp_name)
        os.replace(temp_name, args.output)
    except Exception:
        try:
            os.unlink(temp_name)
        except OSError:
            pass
        raise

    report = {
        "ok": not errors,
        "output": str(args.output.resolve()),
        "sha256": sha256(args.output),
        "base": str(base.resolve()) if base else None,
        "mode": args.mode,
        "added_slides": len(build_records),
        "total_slides": len(prs.slides),
        "slides": build_records,
        "warnings": warnings,
        "errors": errors,
        "visual_inspection_required": True,
    }
    args.report.parent.mkdir(parents=True, exist_ok=True)
    args.report.write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 2 if errors else 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"build_deck.py: {type(exc).__name__}: {exc}", file=sys.stderr)
        raise SystemExit(1)
