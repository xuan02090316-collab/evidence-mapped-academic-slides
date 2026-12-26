#!/usr/bin/env python3
"""Apply scoped PPTX edits and emit versioned semantic diffs."""

from __future__ import annotations

import argparse
import hashlib
import json
import os
from pathlib import Path
import sys
import tempfile
from datetime import datetime, timezone

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from PIL import Image


def utc_now() -> str:
    return datetime.now(timezone.utc).isoformat().replace("+00:00", "Z")


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def sha256(path: Path) -> str:
    with path.open("rb") as handle:
        return sha256_bytes(handle.read())


def load_json(path: Path):
    with path.open("r", encoding="utf-8-sig") as handle:
        return json.load(handle)


def notes_text(slide) -> str:
    try:
        return slide.notes_slide.notes_text_frame.text
    except Exception:
        return ""


def snapshot(prs: Presentation) -> list[dict]:
    records = []
    for index, slide in enumerate(prs.slides, start=1):
        shapes = []
        for shape in slide.shapes:
            record = {
                "shape_id": shape.shape_id,
                "name": shape.name,
                "text": shape.text if getattr(shape, "has_text_frame", False) else "",
                "left": shape.left,
                "top": shape.top,
                "width": shape.width,
                "height": shape.height,
            }
            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                record["image_sha256"] = sha256_bytes(shape.image.blob)
            shapes.append(record)
        records.append({
            "position": index,
            "slide_id": slide.slide_id,
            "layout": slide.slide_layout.name,
            "notes": notes_text(slide),
            "shapes": shapes,
        })
    return records


def find_shape(slide, operation: dict):
    if "shape_id" in operation:
        for shape in slide.shapes:
            if shape.shape_id == int(operation["shape_id"]):
                return shape
    if "shape_name" in operation:
        for shape in slide.shapes:
            if shape.name == operation["shape_name"]:
                return shape
    raise ValueError("Target shape not found; supply a valid shape_id or shape_name")


def replace_text(slide, operation: dict) -> None:
    shape = find_shape(slide, operation)
    if not getattr(shape, "has_text_frame", False):
        raise ValueError(f"Shape {shape.name} has no text frame")
    new_text = operation.get("text")
    if not isinstance(new_text, str):
        raise ValueError("replace_text requires a string text field")
    paragraphs = shape.text_frame.paragraphs
    replacements = new_text.split("\n")
    if len(replacements) != len(paragraphs):
        raise ValueError("replace_text requires one newline-separated value per existing paragraph; use replace_run for mixed-format local edits")
    for paragraph, replacement in zip(paragraphs, replacements):
        if not paragraph.runs:
            raise ValueError(f"Shape {shape.name} has a paragraph without editable runs")
        paragraph.runs[0].text = replacement
        for run in paragraph.runs[1:]:
            run.text = ""


def replace_run(slide, operation: dict) -> None:
    shape = find_shape(slide, operation)
    if not getattr(shape, "has_text_frame", False):
        raise ValueError(f"Shape {shape.name} has no text frame")
    paragraph_index = int(operation["paragraph_index"])
    run_index = int(operation["run_index"])
    text = operation.get("text")
    if not isinstance(text, str) or "\n" in text:
        raise ValueError("replace_run requires a single-line string text field")
    run = shape.text_frame.paragraphs[paragraph_index].runs[run_index]
    run.text = text


def replace_picture(slide, operation: dict, operation_path: Path) -> None:
    shape = find_shape(slide, operation)
    if shape.shape_type != MSO_SHAPE_TYPE.PICTURE:
        raise ValueError(f"Shape {shape.name} is not a picture")
    raw_path = operation.get("path")
    if not raw_path:
        raise ValueError("replace_picture requires path")
    image_path = Path(raw_path)
    if not image_path.is_absolute():
        image_path = operation_path.parent / image_path
    if not image_path.is_file():
        raise FileNotFoundError(f"Replacement image not found: {image_path}")
    with Image.open(image_path) as image:
        pixel_width, pixel_height = image.size
    scale = min(shape.width / pixel_width, shape.height / pixel_height)
    width = max(1, int(pixel_width * scale))
    height = max(1, int(pixel_height * scale))
    left = int(shape.left + (shape.width - width) / 2)
    top = int(shape.top + (shape.height - height) / 2)
    replacement = slide.shapes.add_picture(str(image_path), left, top, width, height)
    shape._element.addprevious(replacement._element)
    shape._element.getparent().remove(shape._element)


def delete_slide(prs: Presentation, slide_number: int) -> None:
    slide_id = list(prs.slides._sldIdLst)[slide_number - 1]
    prs.part.drop_rel(slide_id.rId)
    prs.slides._sldIdLst.remove(slide_id)


def move_slide(prs: Presentation, source: int, destination: int) -> None:
    slide_ids = prs.slides._sldIdLst
    element = list(slide_ids)[source - 1]
    slide_ids.remove(element)
    slide_ids.insert(destination - 1, element)


def semantic_diff(before: list[dict], after: list[dict]) -> dict:
    before_by_id = {record["slide_id"]: record for record in before}
    after_by_id = {record["slide_id"]: record for record in after}
    common = before_by_id.keys() & after_by_id.keys()
    changed = []
    for slide_id in sorted(common):
        old = before_by_id[slide_id]
        new = after_by_id[slide_id]
        changes = []
        for key in ["position", "layout", "notes", "shapes"]:
            if old[key] != new[key]:
                changes.append({"field": key, "before": old[key], "after": new[key]})
        if changes:
            changed.append({"slide_id": slide_id, "before_position": old["position"], "after_position": new["position"], "changes": changes})
    return {
        "removed_slide_ids": sorted(before_by_id.keys() - after_by_id.keys()),
        "added_slide_ids": sorted(after_by_id.keys() - before_by_id.keys()),
        "changed_slides": changed,
        "unchanged_slide_ids": sorted(slide_id for slide_id in common if before_by_id[slide_id] == after_by_id[slide_id]),
    }


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--starting-deck", required=True, type=Path)
    parser.add_argument("--operations", required=True, type=Path, help="JSON array or object with an operations array")
    parser.add_argument("--output", required=True, type=Path)
    parser.add_argument("--change-log", required=True, type=Path)
    parser.add_argument("--report", required=True, type=Path)
    args = parser.parse_args()

    if not args.starting_deck.is_file():
        raise FileNotFoundError(f"Starting deck not found: {args.starting_deck}")
    if args.output.resolve() == args.starting_deck.resolve():
        raise ValueError("Output must not overwrite the starting deck")
    if args.output.exists():
        raise FileExistsError(f"Version already exists; choose a new output path: {args.output}")
    operation_data = load_json(args.operations)
    operations = operation_data.get("operations") if isinstance(operation_data, dict) else operation_data
    if not isinstance(operations, list) or not operations:
        raise ValueError("Operations must be a nonempty array")

    prs = Presentation(str(args.starting_deck))
    before = snapshot(prs)
    applied = []
    for operation in operations:
        if not isinstance(operation, dict) or not operation.get("action"):
            raise ValueError("Every operation requires an action")
        if not operation.get("reason"):
            raise ValueError("Every operation requires a reason for the change record")
        action = operation["action"]
        if action == "move_slide":
            source = int(operation["from"])
            destination = int(operation["to"])
            move_slide(prs, source, destination)
            slide_numbers = [source, destination]
        else:
            slide_number = int(operation["slide"])
            if slide_number < 1 or slide_number > len(prs.slides):
                raise ValueError(f"Slide number out of range: {slide_number}")
            slide_numbers = [slide_number]
            if action == "delete_slide":
                delete_slide(prs, slide_number)
            else:
                slide = prs.slides[slide_number - 1]
                if action == "replace_text":
                    replace_text(slide, operation)
                elif action == "replace_run":
                    replace_run(slide, operation)
                elif action == "replace_notes":
                    text = operation.get("text")
                    if not isinstance(text, str):
                        raise ValueError("replace_notes requires string text")
                    slide.notes_slide.notes_text_frame.text = text
                elif action == "replace_picture":
                    replace_picture(slide, operation, args.operations)
                else:
                    raise ValueError(f"Unsupported action: {action}")
        applied.append({**operation, "slides": slide_numbers})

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

    after = snapshot(prs)
    diff = semantic_diff(before, after)
    timestamp = utc_now()
    records = [{
        "version": args.output.stem,
        "timestamp": timestamp,
        "slides": operation["slides"],
        "action": operation["action"],
        "before": "See semantic diff in " + str(args.report),
        "after": "See semantic diff in " + str(args.report),
        "reason": operation["reason"],
        "evidence_ids": operation.get("evidence_ids", []),
        "reversible_to": str(args.starting_deck.resolve()),
    } for operation in applied]
    args.change_log.parent.mkdir(parents=True, exist_ok=True)
    with args.change_log.open("a", encoding="utf-8", newline="\n") as handle:
        for record in records:
            handle.write(json.dumps(record, ensure_ascii=False) + "\n")
    report = {
        "ok": True,
        "timestamp": timestamp,
        "starting_deck": str(args.starting_deck.resolve()),
        "starting_sha256": sha256(args.starting_deck),
        "output": str(args.output.resolve()),
        "output_sha256": sha256(args.output),
        "operations": applied,
        "diff": diff,
    }
    args.report.parent.mkdir(parents=True, exist_ok=True)
    args.report.write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(json.dumps({"ok": True, "output": str(args.output), "operations": len(applied), "changed_slides": len(diff["changed_slides"])}, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"edit_deck.py: {type(exc).__name__}: {exc}", file=sys.stderr)
        raise SystemExit(1)
