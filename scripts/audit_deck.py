#!/usr/bin/env python3
"""Audit science mappings, final-slide synchronization, and render provenance."""

from __future__ import annotations

import argparse
import hashlib
import json
from pathlib import Path
import re
import shutil
import subprocess
import sys
import zipfile

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from PIL import Image


def load_json(path: Path):
    with path.open("r", encoding="utf-8-sig") as handle:
        return json.load(handle)


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def normalize_text(value: str) -> str:
    return re.sub(r"\s+", " ", value.replace("\u00ad", "")).strip()


def shape_text_hash(shape) -> str:
    text = "\n".join(node.text or "" for node in shape._element.xpath(".//a:t"))
    return sha256_bytes(text.encode("utf-8"))


def claim_evidence_refs(claim: dict) -> list[dict]:
    primary = claim.get("evidence_id")
    declared = claim.get("evidence_ids") or ([primary] if primary else [])
    supporting = {item.get("evidence_id"): item for item in claim.get("supporting_evidence", [])}
    refs = []
    for evidence_id in declared:
        if evidence_id == primary:
            refs.append({**claim, "evidence_id": evidence_id})
        else:
            refs.append({**supporting.get(evidence_id, {}), "evidence_id": evidence_id})
    return refs


def pdf_page_count(path: Path) -> tuple[int | None, str | None]:
    pdfinfo = shutil.which("pdfinfo")
    if not pdfinfo:
        return None, None
    completed = subprocess.run([pdfinfo, str(path)], capture_output=True, text=True, encoding="utf-8", errors="replace", check=False)
    if completed.returncode != 0:
        return None, f"pdfinfo failed with exit {completed.returncode}"
    match = re.search(r"^Pages:\s+(\d+)", completed.stdout, re.MULTILINE)
    return (int(match.group(1)), None) if match else (None, "pdfinfo returned no page count")


def resolve_source(raw_path: str, input_root: Path | None, base_dir: Path) -> Path | None:
    if not raw_path:
        return None
    path = Path(raw_path)
    candidates = [path] if path.is_absolute() else [base_dir / path]
    if input_root and not path.is_absolute():
        candidates.extend([input_root / path, input_root / path.name])
    for candidate in candidates:
        if candidate.is_file():
            return candidate.resolve()
    return None


def extract_text(path: Path, cache: dict[Path, str | None]) -> str | None:
    if path in cache:
        return cache[path]
    text = None
    try:
        if path.suffix.lower() in {".txt", ".md", ".csv", ".json", ".jsonl", ".xml", ".html", ".py", ".tex"}:
            text = path.read_text(encoding="utf-8-sig")
        elif path.suffix.lower() == ".pdf":
            executable = shutil.which("pdftotext")
            if executable:
                completed = subprocess.run([executable, "-layout", str(path), "-"], capture_output=True, text=True, encoding="utf-8", errors="replace", check=False)
                if completed.returncode == 0:
                    text = completed.stdout
        elif path.suffix.lower() == ".pptx":
            source_prs = Presentation(str(path))
            text = "\n".join(shape.text for slide in source_prs.slides for shape in slide.shapes if getattr(shape, "has_text_frame", False))
    except Exception:
        text = None
    cache[path] = text
    return text


def load_jsonl(path: Path) -> list:
    records = []
    with path.open("r", encoding="utf-8-sig") as handle:
        for line_number, line in enumerate(handle, start=1):
            if line.strip():
                try:
                    records.append(json.loads(line))
                except json.JSONDecodeError as exc:
                    raise ValueError(f"Invalid JSONL at {path}:{line_number}: {exc}") from exc
    return records


def resolve_report_path(raw_path: str, report_path: Path) -> Path:
    path = Path(raw_path)
    return path if path.is_absolute() else report_path.parent / path


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--deck", required=True, type=Path)
    parser.add_argument("--evidence", required=True, type=Path)
    parser.add_argument("--source-evidence", type=Path)
    parser.add_argument("--input-root", type=Path)
    parser.add_argument("--pdf", type=Path)
    parser.add_argument("--preview-dir", type=Path)
    parser.add_argument("--render-report", type=Path)
    parser.add_argument("--visual-inspection", type=Path)
    parser.add_argument("--expected-slides", type=int)
    parser.add_argument("--report", required=True, type=Path)
    args = parser.parse_args()

    errors: list[str] = []
    warnings: list[str] = []
    unverified: list[str] = []
    slide_records = []
    slide_texts: dict[int, str] = {}
    slide_paragraphs: dict[int, list[str]] = {}
    slide_pictures: dict[int, dict[int, str]] = {}
    slide_tables: dict[int, dict[int, str]] = {}
    slide_table_paragraphs: dict[int, dict[int, set[str]]] = {}
    slide_notes: dict[int, str] = {}
    slide_count = 0
    deck_hash = ""

    if not args.deck.is_file():
        raise FileNotFoundError(f"Deck not found: {args.deck}")
    deck_hash = sha256(args.deck)
    try:
        with zipfile.ZipFile(args.deck) as archive:
            corrupt = archive.testzip()
            if corrupt:
                errors.append(f"Corrupt PPTX ZIP member: {corrupt}")
        prs = Presentation(str(args.deck))
        slide_count = len(prs.slides)
        tolerance = 20000
        for index, slide in enumerate(prs.slides, start=1):
            texts = []
            out_of_bounds = []
            for shape in slide.shapes:
                text = shape.text.strip() if getattr(shape, "has_text_frame", False) else ""
                if text:
                    texts.append(text)
                if getattr(shape, "has_table", False):
                    for row in shape.table.rows:
                        for cell in row.cells:
                            if cell.text.strip():
                                texts.append(cell.text)
                is_picture = shape.shape_type == MSO_SHAPE_TYPE.PICTURE
                if (text or is_picture) and (shape.left < -tolerance or shape.top < -tolerance or shape.left + shape.width > prs.slide_width + tolerance or shape.top + shape.height > prs.slide_height + tolerance):
                    full_bleed = bool(is_picture and not text and shape.left <= 0 and shape.top <= 0 and shape.left + shape.width >= prs.slide_width and shape.top + shape.height >= prs.slide_height and shape.width * shape.height >= 0.8 * prs.slide_width * prs.slide_height)
                    out_of_bounds.append({"shape": shape.name, "text": text[:80], "full_bleed_candidate": full_bleed})
                if re.search(r"\b(TODO|TBD|Lorem ipsum)\b|待补|占位", text, re.IGNORECASE):
                    errors.append(f"Slide {index}: unresolved placeholder text")
            unexpected_bounds = [item for item in out_of_bounds if not item["full_bleed_candidate"]]
            if unexpected_bounds:
                errors.append(f"Slide {index}: text/picture shapes outside slide bounds")
            if len(unexpected_bounds) != len(out_of_bounds):
                warnings.append(f"Slide {index}: full-bleed picture candidate requires visual confirmation")
            if not texts:
                errors.append(f"Slide {index}: no visible text")
            try:
                notes = slide.notes_slide.notes_text_frame.text.strip()
            except Exception as exc:
                notes = ""
                errors.append(f"Slide {index}: notes could not be read: {exc}")
            if not notes:
                errors.append(f"Slide {index}: empty speaker notes")
            slide_texts[index] = normalize_text("\n".join(texts))
            slide_paragraphs[index] = [normalize_text(paragraph.text) for shape in slide.shapes if getattr(shape, "has_text_frame", False) for paragraph in shape.text_frame.paragraphs if normalize_text(paragraph.text)]
            for shape in slide.shapes:
                if getattr(shape, "has_table", False):
                    slide_paragraphs[index].extend(normalize_text(paragraph.text) for row in shape.table.rows for cell in row.cells for paragraph in cell.text_frame.paragraphs if normalize_text(paragraph.text))
            slide_pictures[index] = {shape.shape_id: sha256_bytes(shape.image.blob) for shape in slide.shapes if shape.shape_type == MSO_SHAPE_TYPE.PICTURE}
            slide_tables[index] = {shape.shape_id: shape_text_hash(shape) for shape in slide.shapes if getattr(shape, "has_table", False)}
            slide_table_paragraphs[index] = {shape.shape_id: {normalize_text(paragraph.text) for row in shape.table.rows for cell in row.cells for paragraph in cell.text_frame.paragraphs if normalize_text(paragraph.text)} for shape in slide.shapes if getattr(shape, "has_table", False)}
            slide_notes[index] = normalize_text(notes)
            slide_records.append({"slide": index, "text_characters": sum(map(len, texts)), "out_of_bounds": out_of_bounds, "notes_characters": len(notes)})
    except Exception as exc:
        errors.append(f"Deck could not be opened: {type(exc).__name__}: {exc}")

    if args.expected_slides is None:
        unverified.append("Expected slide count was not supplied")
    elif slide_count != args.expected_slides:
        errors.append(f"Slide count {slide_count} does not match expected {args.expected_slides}")

    known_evidence_ids = None
    evidence_records = {}
    if args.source_evidence:
        if not args.source_evidence.is_file():
            errors.append(f"Source evidence JSONL not found: {args.source_evidence}")
        else:
            evidence_records = {record.get("evidence_id"): record for record in load_jsonl(args.source_evidence)}
            known_evidence_ids = set(evidence_records)
    text_cache: dict[Path, str | None] = {}
    evidence_summary = {"entries": 0, "covered_slides": [], "quote_checks": 0}
    if not args.evidence.is_file():
        errors.append(f"Evidence map not found: {args.evidence}")
    else:
        try:
            evidence = load_json(args.evidence)
            entries = evidence.get("entries", [])
            if not isinstance(entries, list):
                raise ValueError("entries must be an array")
            covered = [entry.get("slide") for entry in entries]
            evidence_summary["entries"] = len(entries)
            evidence_summary["covered_slides"] = covered
            if sorted(value for value in covered if isinstance(value, int)) != list(range(1, slide_count + 1)):
                errors.append("Evidence map does not cover each final slide exactly once")
            for entry in entries:
                number = entry.get("slide")
                if not isinstance(number, int) or number < 1 or number > slide_count:
                    errors.append(f"Invalid evidence slide number: {number}")
                    continue
                role = entry.get("narrative_role", "")
                claims = entry.get("claims", [])
                if role not in {"title", "transition"} and not claims:
                    errors.append(f"Slide {number}: scientific/narrative slide has no claim-level evidence")
                title = normalize_text(str(entry.get("title", "")))
                if title and title not in slide_texts[number]:
                    errors.append(f"Slide {number}: evidence title is stale or absent from the final deck")
                mapped_notes = normalize_text(str(entry.get("notes", "")))
                if mapped_notes and mapped_notes not in slide_notes[number]:
                    errors.append(f"Slide {number}: evidence notes do not match final speaker notes")
                ids = set(entry.get("evidence_ids", []))
                if role not in {"title", "transition"} and not ids:
                    errors.append(f"Slide {number}: no evidence_ids linked")
                if known_evidence_ids is not None:
                    missing_ids = ids - known_evidence_ids
                    if missing_ids:
                        errors.append(f"Slide {number}: unknown evidence_ids {sorted(missing_ids)}")
                elif ids:
                    unverified.append(f"Slide {number}: evidence_ids could not be checked without --source-evidence")
                mapped_claim_texts = []
                for claim in claims:
                    text = normalize_text(str(claim.get("text", "")))
                    if not text:
                        errors.append(f"Slide {number}: empty mapped claim")
                    elif text not in slide_texts[number]:
                        errors.append(f"Slide {number}: mapped claim is absent from final slide text")
                    mapped_claim_texts.append(text)
                    refs = claim_evidence_refs(claim)
                    if not refs:
                        errors.append(f"Slide {number}: claim lacks evidence_id")
                    assertion_type = claim.get("assertion_type", "source")
                    if assertion_type not in {"source", "calculation", "inference"}:
                        errors.append(f"Slide {number}: invalid assertion_type {assertion_type}")
                    if assertion_type == "calculation" and not claim.get("calculation"):
                        errors.append(f"Slide {number}: calculation claim lacks formula/inputs")
                    if assertion_type == "inference" and not claim.get("uncertainty"):
                        errors.append(f"Slide {number}: inference lacks an explicit uncertainty/scope qualifier")
                    for ref in refs:
                        claim_evidence_id = ref.get("evidence_id")
                        if claim_evidence_id not in ids:
                            errors.append(f"Slide {number}: claim evidence_id {claim_evidence_id} is not linked at slide level")
                        if evidence_records:
                            record = evidence_records.get(claim_evidence_id, {})
                            for field in ["source_file", "locator", "quote"]:
                                if normalize_text(str(record.get(field, ""))) != normalize_text(str(ref.get(field, ""))):
                                    errors.append(f"Slide {number}: claim {claim_evidence_id} {field} does not match source evidence")
                        source_file = ref.get("source_file", "")
                        locator = ref.get("locator", "")
                        quote = ref.get("quote", "")
                        if not source_file or not locator:
                            errors.append(f"Slide {number}: claim {claim_evidence_id} lacks source_file or locator")
                        if not quote:
                            errors.append(f"Slide {number}: claim {claim_evidence_id} lacks an exact supporting quote or calculation record")
                            continue
                        source_path = resolve_source(str(source_file), args.input_root, args.evidence.parent)
                        if source_path is None:
                            errors.append(f"Slide {number}: source file does not exist: {source_file}")
                            continue
                        extracted_text_path = None
                        if ref.get("extracted_text"):
                            extracted_text_path = resolve_source(str(ref["extracted_text"]), args.input_root, args.evidence.parent)
                            if extracted_text_path is None:
                                errors.append(f"Slide {number}: declared extracted_text does not exist for {claim_evidence_id}")
                        source_text = extracted_text_path.read_text(encoding="utf-8-sig") if extracted_text_path else extract_text(source_path, text_cache)
                        if source_text is None:
                            unverified.append(f"Slide {number}: quote could not be text-checked for {source_path.name}; supply an extracted text representation")
                        elif normalize_text(str(quote)) not in normalize_text(source_text):
                            errors.append(f"Slide {number}: exact quote not found in {source_path.name} for {claim_evidence_id}")
                        else:
                            evidence_summary["quote_checks"] += 1
                assets = entry.get("assets", [])
                if role not in {"title", "transition"}:
                    ignored = {normalize_text(str(value)) for value in entry.get("non_claim_text", [])}
                    ignored.add(title)
                    ignored.update(normalize_text(str(asset.get("caption", ""))) for asset in assets)
                    for asset in assets:
                        if asset.get("kind") == "table":
                            ignored.update(slide_table_paragraphs[number].get(asset.get("shape_id"), set()))
                    for segment in slide_paragraphs[number]:
                        candidate = re.sub(r"^[•\-–—]\s*", "", segment).strip()
                        if not candidate or candidate in ignored or candidate.casefold().startswith(("source:", "来源：")):
                            continue
                        if not any(candidate == mapped or candidate in mapped or mapped in candidate for mapped in mapped_claim_texts if mapped):
                            errors.append(f"Slide {number}: visible scientific text is not covered by the evidence map: {candidate[:100]}")
                for asset in assets:
                    if not asset.get("source_file") or not asset.get("locator"):
                        errors.append(f"Slide {number}: asset lacks source_file or locator")
                    elif resolve_source(str(asset["source_file"]), args.input_root, args.evidence.parent) is None:
                        errors.append(f"Slide {number}: asset source file does not exist")
                    asset_evidence_id = asset.get("evidence_id")
                    if not asset_evidence_id or asset_evidence_id not in ids:
                        errors.append(f"Slide {number}: asset evidence_id is missing or not linked at slide level")
                    elif evidence_records:
                        record = evidence_records.get(asset_evidence_id, {})
                        for field in ["source_file", "locator"]:
                            if normalize_text(str(record.get(field, ""))) != normalize_text(str(asset.get(field, ""))):
                                errors.append(f"Slide {number}: asset {asset_evidence_id} {field} does not match source evidence")
                    if asset.get("kind", "picture") == "picture":
                        shape_id = asset.get("shape_id")
                        if shape_id not in slide_pictures[number]:
                            errors.append(f"Slide {number}: asset shape_id does not identify a final-slide picture")
                        elif asset.get("sha256") != slide_pictures[number][shape_id]:
                            errors.append(f"Slide {number}: asset image hash does not match final-slide picture")
                    elif asset.get("kind") == "table":
                        shape_id = asset.get("shape_id")
                        if shape_id not in slide_tables[number]:
                            errors.append(f"Slide {number}: asset shape_id does not identify a final-slide table")
                        elif asset.get("sha256") != slide_tables[number][shape_id]:
                            errors.append(f"Slide {number}: asset table-content hash does not match final-slide table")
                declared_picture_ids = {asset.get("shape_id") for asset in assets if asset.get("kind", "picture") == "picture"}
                ignored_picture_ids = set()
                for ignored_asset in entry.get("non_evidence_assets", []):
                    if not ignored_asset.get("shape_id") or not ignored_asset.get("reason"):
                        errors.append(f"Slide {number}: non-evidence asset requires shape_id and reason")
                    else:
                        ignored_picture_ids.add(ignored_asset["shape_id"])
                unmapped_picture_ids = set(slide_pictures[number]) - declared_picture_ids - ignored_picture_ids
                if unmapped_picture_ids:
                    errors.append(f"Slide {number}: final-slide pictures lack evidence assets: {sorted(unmapped_picture_ids)}")
        except Exception as exc:
            errors.append(f"Evidence map could not be validated: {type(exc).__name__}: {exc}")

    pdf_pages = None
    preview_count = 0
    if args.pdf and args.pdf.is_file():
        pdf_pages, pdf_error = pdf_page_count(args.pdf)
        if pdf_error:
            errors.append(pdf_error)
        if pdf_pages is not None and pdf_pages != slide_count:
            errors.append(f"PDF page count {pdf_pages} does not match slide count {slide_count}")
        with args.pdf.open("rb") as handle:
            if handle.read(5) != b"%PDF-":
                errors.append("PDF header is invalid")
    else:
        unverified.append("Final PDF was not supplied")
    if args.preview_dir and args.preview_dir.is_dir():
        previews = sorted(path for path in args.preview_dir.iterdir() if path.is_file() and path.suffix.lower() == ".png")
        preview_count = len(previews)
        if preview_count != slide_count:
            errors.append(f"PNG preview count {preview_count} does not match slide count {slide_count}")
        for path in previews:
            try:
                with Image.open(path) as image:
                    image.verify()
            except Exception as exc:
                errors.append(f"Invalid PNG preview {path.name}: {exc}")
    else:
        unverified.append("Final PNG previews were not supplied")

    if args.render_report and args.render_report.is_file():
        render = load_json(args.render_report)
        if not render.get("ok") or render.get("errors"):
            errors.append("Render report records failure")
        if render.get("deck_sha256") != deck_hash:
            errors.append("Render report deck hash does not match the final PPTX")
        if args.pdf:
            reported_pdf = resolve_report_path(render.get("pdf", ""), args.render_report)
            if not reported_pdf.is_file() or reported_pdf.resolve() != args.pdf.resolve():
                errors.append("Render report PDF path does not match audited PDF")
            elif render.get("pdf_sha256") != sha256(args.pdf):
                errors.append("PDF hash does not match render report")
        rendered_previews = render.get("previews", [])
        if render.get("page_count") != slide_count or len(rendered_previews) != slide_count:
            errors.append("Render report page/preview count does not match slide count")
        for item in rendered_previews:
            path = resolve_report_path(item.get("path", ""), args.render_report)
            if not path.is_file() or sha256(path) != item.get("sha256"):
                errors.append(f"Rendered preview missing or hash mismatch: {path}")
    else:
        unverified.append("Render report was not supplied; PPTX/PDF/PNG same-source binding is unverified")

    visual_passed = False
    if args.visual_inspection and args.visual_inspection.is_file():
        visual = load_json(args.visual_inspection)
        if visual.get("deck_sha256") != deck_hash:
            errors.append("Visual inspection deck hash does not match final PPTX")
        pages = visual.get("pages", [])
        page_numbers = sorted(page.get("slide") for page in pages)
        if page_numbers != list(range(1, slide_count + 1)):
            errors.append("Visual inspection does not cover every final slide")
        failed_pages = [page.get("slide") for page in pages if not page.get("passed") or page.get("issues")]
        if failed_pages:
            errors.append(f"Visual inspection records unresolved issues on slides {failed_pages}")
        visual_passed = not failed_pages and page_numbers == list(range(1, slide_count + 1)) and visual.get("deck_sha256") == deck_hash
    else:
        unverified.append("Per-page visual inspection report was not supplied")

    report = {
        "ok": not errors and not unverified,
        "deck": str(args.deck.resolve()),
        "deck_sha256": deck_hash,
        "evidence_path": str(args.evidence.resolve()),
        "evidence_sha256": sha256(args.evidence) if args.evidence.is_file() else "",
        "pdf_path": str(args.pdf.resolve()) if args.pdf else "",
        "pdf_sha256": sha256(args.pdf) if args.pdf and args.pdf.is_file() else "",
        "render_report_path": str(args.render_report.resolve()) if args.render_report else "",
        "render_report_sha256": sha256(args.render_report) if args.render_report and args.render_report.is_file() else "",
        "visual_inspection_path": str(args.visual_inspection.resolve()) if args.visual_inspection else "",
        "visual_inspection_sha256": sha256(args.visual_inspection) if args.visual_inspection and args.visual_inspection.is_file() else "",
        "slide_count": slide_count,
        "expected_slide_count": args.expected_slides,
        "pdf_page_count": pdf_pages,
        "preview_count": preview_count,
        "evidence": evidence_summary,
        "slides": slide_records,
        "errors": errors,
        "unverified_critical_checks": sorted(set(unverified)),
        "warnings": warnings,
        "visual_inspection_required": True,
        "visual_inspection_passed": visual_passed,
    }
    args.report.parent.mkdir(parents=True, exist_ok=True)
    args.report.write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 2 if not report["ok"] else 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"audit_deck.py: {type(exc).__name__}: {exc}", file=sys.stderr)
        raise SystemExit(1)
