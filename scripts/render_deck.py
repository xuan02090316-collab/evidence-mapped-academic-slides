#!/usr/bin/env python3
"""Render a PPTX and bind PDF/PNG artifacts to its SHA-256."""

from __future__ import annotations

import argparse
import hashlib
import json
import os
from pathlib import Path
import shutil
import re
import subprocess
import sys
import tempfile
from datetime import datetime, timezone

from PIL import Image


def utc_now() -> str:
    return datetime.now(timezone.utc).isoformat().replace("+00:00", "Z")


def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def run_command(command: list[str], timeout: int) -> dict:
    try:
        completed = subprocess.run(command, capture_output=True, text=True, timeout=timeout, check=False)
        return {
            "command": command,
            "exit_code": completed.returncode,
            "stdout": completed.stdout[-4000:],
            "stderr": completed.stderr[-4000:],
        }
    except Exception as exc:
        return {"command": command, "exit_code": None, "error": f"{type(exc).__name__}: {exc}"}


def within(path: Path, root: Path) -> bool:
    try:
        path.resolve().relative_to(root.resolve())
        return True
    except ValueError:
        return False


def preview_page_number(path: Path) -> int:
    matches = re.findall(r"(\d+)", path.stem)
    if not matches:
        raise ValueError(f"Preview filename has no page number: {path.name}")
    return int(matches[-1])


def normalize_previews(preview_dir: Path) -> list[Path]:
    previews = [path for path in preview_dir.iterdir() if path.is_file() and path.suffix.lower() == ".png"]
    previews.sort(key=preview_page_number)
    page_numbers = [preview_page_number(path) for path in previews]
    if page_numbers != list(range(1, len(previews) + 1)):
        raise ValueError(f"Preview page numbers are not consecutive from 1: {page_numbers}")
    normalized = []
    for index, path in enumerate(previews, start=1):
        target = preview_dir / f"slide-{index:03d}.png"
        if path != target:
            if target.exists():
                target.unlink()
            path.replace(target)
        normalized.append(target)
    for path in normalized:
        with Image.open(path) as image:
            image.verify()
    return normalized


def clean_previews(preview_dir: Path) -> None:
    for path in preview_dir.iterdir():
        if path.is_file() and path.suffix.lower() == ".png":
            path.unlink()


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--deck", required=True, type=Path)
    parser.add_argument("--output-dir", required=True, type=Path)
    parser.add_argument("--preview-dir", required=True, type=Path)
    parser.add_argument("--report", required=True, type=Path)
    parser.add_argument("--renderer", choices=["auto", "soffice", "powerpoint"], default="auto")
    parser.add_argument("--timeout", type=int, default=180)
    parser.add_argument("--overwrite", action="store_true")
    args = parser.parse_args()

    if not args.deck.is_file():
        raise FileNotFoundError(f"Deck not found: {args.deck}")
    if not within(args.preview_dir, args.output_dir):
        raise ValueError("Preview directory must be inside output-dir")
    args.output_dir.mkdir(parents=True, exist_ok=True)
    args.preview_dir.mkdir(parents=True, exist_ok=True)
    pdf_path = args.output_dir / "presentation.pdf"
    existing = pdf_path.exists() or any(args.preview_dir.iterdir())
    if existing and not args.overwrite:
        raise FileExistsError("Render targets exist; use --overwrite only for an intentional rerender")
    if args.overwrite:
        clean_previews(args.preview_dir)
        if pdf_path.exists():
            pdf_path.unlink()

    deck_hash = sha256(args.deck)
    attempts = []
    selected = "none"
    renderers = ["soffice", "powerpoint"] if args.renderer == "auto" else [args.renderer]
    if os.name != "nt" and "powerpoint" in renderers:
        renderers.remove("powerpoint")

    for renderer in renderers:
        clean_previews(args.preview_dir)
        if renderer == "soffice":
            executable = shutil.which("soffice") or shutil.which("libreoffice")
            if not executable:
                attempts.append({"renderer": "soffice", "ok": False, "error": "soffice/libreoffice not found"})
                continue
            command = [executable, "--headless", "--convert-to", "pdf", "--outdir", str(args.output_dir), str(args.deck.resolve())]
            result = run_command(command, args.timeout)
            generated = args.output_dir / (args.deck.stem + ".pdf")
            if result.get("exit_code") == 0 and generated.is_file():
                if generated != pdf_path:
                    os.replace(generated, pdf_path)
                preview_command = shutil.which("pdftoppm")
                if preview_command:
                    preview_result = run_command([preview_command, "-png", "-r", "144", str(pdf_path), str(args.preview_dir / "slide")], args.timeout)
                    result["preview_command"] = preview_result
                    result["ok"] = preview_result.get("exit_code") == 0 and any(args.preview_dir.iterdir())
                else:
                    result["ok"] = False
                    result["error"] = "pdftoppm not found; PDF exists but PNG route is incomplete"
            else:
                result["ok"] = False
            attempts.append({"renderer": "soffice", **result})
            if result.get("ok"):
                selected = "soffice+pdftoppm"
                break
        elif renderer == "powerpoint":
            powershell = shutil.which("pwsh") or shutil.which("powershell")
            helper_source = Path(__file__).with_name("render_powerpoint.ps1.txt")
            if not powershell or not helper_source.is_file():
                attempts.append({"renderer": "powerpoint", "ok": False, "error": "PowerShell or render_powerpoint.ps1.txt unavailable"})
                continue
            with tempfile.TemporaryDirectory(prefix="academic-slide-render-") as temp_dir:
                helper = Path(temp_dir) / "render_powerpoint.ps1"
                shutil.copyfile(helper_source, helper)
                command = [powershell, "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(helper), "-Deck", str(args.deck.resolve()), "-Pdf", str(pdf_path), "-PreviewDir", str(args.preview_dir)]
                result = run_command(command, args.timeout)
            result["ok"] = result.get("exit_code") == 0 and pdf_path.is_file() and any(args.preview_dir.iterdir())
            attempts.append({"renderer": "powerpoint", **result})
            if result.get("ok"):
                selected = "powerpoint"
                break

    previews = []
    errors = []
    if selected != "none":
        try:
            previews = normalize_previews(args.preview_dir)
            if not pdf_path.is_file() or pdf_path.stat().st_size == 0 or not previews:
                errors.append("Renderer returned without a nonempty PDF and PNG previews")
        except Exception as exc:
            errors.append(f"Rendered artifact validation failed: {type(exc).__name__}: {exc}")
    else:
        errors.append("All selected rendering routes failed")

    report = {
        "ok": not errors,
        "timestamp": utc_now(),
        "renderer": selected,
        "deck": str(args.deck.resolve()),
        "deck_sha256": deck_hash,
        "pdf": str(pdf_path.resolve()) if pdf_path.is_file() else "",
        "pdf_sha256": sha256(pdf_path) if pdf_path.is_file() else "",
        "page_count": len(previews),
        "previews": [{"slide": index, "path": str(path.resolve()), "sha256": sha256(path)} for index, path in enumerate(previews, start=1)],
        "attempts": attempts,
        "errors": errors,
        "visual_inspection_required": True,
    }
    args.report.parent.mkdir(parents=True, exist_ok=True)
    args.report.write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(json.dumps({"ok": report["ok"], "renderer": selected, "page_count": len(previews), "report": str(args.report), "errors": errors}, ensure_ascii=False, indent=2))
    return 2 if errors else 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"render_deck.py: {type(exc).__name__}: {exc}", file=sys.stderr)
        raise SystemExit(1)
