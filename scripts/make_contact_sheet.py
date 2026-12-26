#!/usr/bin/env python3
"""Create a page-numbered contact sheet from final PNG previews."""

from __future__ import annotations

import argparse
import math
from pathlib import Path
import re
import sys

from PIL import Image, ImageDraw


def page_number(path: Path) -> tuple[int, str]:
    numbers = re.findall(r"\d+", path.stem)
    return int(numbers[-1]) if numbers else 10**9, path.name


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--previews", required=True, type=Path)
    parser.add_argument("--output", required=True, type=Path)
    parser.add_argument("--columns", type=int, default=2)
    parser.add_argument("--thumb-width", type=int, default=640)
    parser.add_argument("--thumb-height", type=int, default=360)
    args = parser.parse_args()
    paths = sorted(args.previews.glob("*.png"), key=page_number)
    if not paths:
        raise ValueError("No PNG previews found")
    if args.columns < 1 or args.thumb_width < 160 or args.thumb_height < 90:
        raise ValueError("Invalid contact-sheet dimensions")
    rows = math.ceil(len(paths) / args.columns)
    label_height = 34
    sheet = Image.new("RGB", (args.thumb_width * args.columns, (args.thumb_height + label_height) * rows), "#d9dde3")
    draw = ImageDraw.Draw(sheet)
    for index, path in enumerate(paths):
        with Image.open(path) as source:
            image = source.convert("RGB")
            image.thumbnail((args.thumb_width, args.thumb_height))
            x = (index % args.columns) * args.thumb_width
            y = (index // args.columns) * (args.thumb_height + label_height)
            sheet.paste(image, (x, y))
        draw.text((x + 12, y + args.thumb_height + 8), f"Page {page_number(path)[0]} | {path.name}", fill="black")
    args.output.parent.mkdir(parents=True, exist_ok=True)
    sheet.save(args.output)
    print(f"contact_sheet={args.output} pages={len(paths)}")
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"make_contact_sheet.py: {type(exc).__name__}: {exc}", file=sys.stderr)
        raise SystemExit(1)
