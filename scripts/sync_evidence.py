#!/usr/bin/env python3
"""Synchronize final slide evidence from a plan, source JSONL, and actual PPTX."""

from __future__ import annotations

import argparse
import hashlib
import json
from pathlib import Path
import sys

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE


def load_json(path: Path):
    with path.open("r", encoding="utf-8-sig") as handle:
        return json.load(handle)


def load_jsonl(path: Path) -> dict[str, dict]:
    records = {}
    with path.open("r", encoding="utf-8-sig") as handle:
        for line_number, line in enumerate(handle, start=1):
            if line.strip():
                record = json.loads(line)
                evidence_id = record.get("evidence_id")
                if not evidence_id or evidence_id in records:
                    raise ValueError(f"Missing/duplicate evidence_id at line {line_number}")
                records[evidence_id] = record
    return records


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def shape_text_hash(shape) -> str:
    text = "\n".join(node.text or "" for node in shape._element.xpath(".//a:t"))
    return sha256_bytes(text.encode("utf-8"))


def notes_text(slide) -> str:
    return slide.notes_slide.notes_text_frame.text.strip()


def claim_metadata(spec: dict, text: str) -> dict:
    metadata = spec.get("claim_metadata", {})
    return metadata.get(text, {}) if isinstance(metadata, dict) else {}


def evidence_for(spec: dict, text: str, is_claim: bool = False) -> list[str]:
    mapping = spec.get("claim_evidence", {})
    value = None
    if is_claim and mapping.get("claim"):
        value = mapping["claim"]
    elif text in mapping:
        value = mapping[text]
    else:
        for claim in spec.get("claims", []):
            if isinstance(claim, dict) and claim.get("text") == text:
                value = claim.get("evidence_ids") or claim.get("evidence_id")
                if value:
                    break
    if value is None:
        ids = spec.get("evidence_ids", [])
        if len(ids) == 1:
            value = ids[0]
    result = value if isinstance(value, list) else [value] if value else []
    if not result or not all(isinstance(item, str) and item for item in result):
        raise ValueError(f"Claim needs explicit evidence_id(s): {text[:100]}")
    return result


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--plan", required=True, type=Path)
    parser.add_argument("--source-evidence", required=True, type=Path)
    parser.add_argument("--deck", required=True, type=Path)
    parser.add_argument("--build-report", type=Path)
    parser.add_argument("--start-slide", type=int, default=1)
    parser.add_argument("--output", required=True, type=Path)
    args = parser.parse_args()

    plan = load_json(args.plan)
    records = load_jsonl(args.source_evidence)
    build = load_json(args.build_report) if args.build_report else {}
    build_records = build.get("slides", [])
    by_plan_slide = {record.get("plan_slide", record.get("slide")): record for record in build_records}
    prs = Presentation(str(args.deck))
    entries = []

    for plan_index, spec in enumerate(plan.get("slides", [])):
        plan_number = spec.get("number", plan_index + 1)
        actual_number = by_plan_slide.get(plan_number, {}).get("slide", args.start_slide + plan_index)
        if actual_number < 1 or actual_number > len(prs.slides):
            raise ValueError(f"Final slide {actual_number} for plan slide {plan_number} is out of range")
        slide = prs.slides[actual_number - 1]
        title = slide.shapes.title.text.strip() if slide.shapes.title is not None else spec.get("title", "")
        claims = []
        role = spec.get("narrative_role") or spec.get("kind")
        role_texts = ([spec.get("claim")] if spec.get("claim") else []) + list(spec.get("bullets", []))
        texts = [] if role in {"title", "transition"} and not spec.get("evidence_ids") else role_texts
        for text in texts:
            claim_evidence_ids = evidence_for(spec, text, is_claim=text == spec.get("claim"))
            selected_records = []
            for evidence_id in claim_evidence_ids:
                record = records.get(evidence_id)
                if record is None:
                    raise ValueError(f"Unknown evidence_id {evidence_id} on slide {actual_number}")
                selected_records.append(record)
            evidence_id = claim_evidence_ids[0]
            record = selected_records[0]
            metadata = claim_metadata(spec, text)
            claim = {
                "evidence_id": evidence_id,
                "evidence_ids": claim_evidence_ids,
                "text": text,
                "source_file": record.get("source_file", ""),
                "locator": record.get("locator", ""),
                "quote": record.get("quote", ""),
                "assertion_type": metadata.get("assertion_type", record.get("assertion_type", "source")),
                "uncertainty": metadata.get("uncertainty", record.get("uncertainty")),
            }
            for key in ["calculation", "extracted_text"]:
                value = metadata.get(key, record.get(key))
                if value:
                    claim[key] = value
            claim["supporting_evidence"] = [{"evidence_id": item["evidence_id"], "source_file": item.get("source_file", ""), "locator": item.get("locator", ""), "quote": item.get("quote", ""), **({"extracted_text": item["extracted_text"]} if item.get("extracted_text") else {})} for item in selected_records[1:]]
            claims.append(claim)

        assets = []
        figure_or_table = spec.get("figure") or spec.get("table")
        if figure_or_table:
            kind = "picture" if spec.get("figure") else "table"
            build_asset = by_plan_slide.get(plan_number, {}).get("asset") or {}
            shape_id = build_asset.get("shape_id")
            candidates = [shape for shape in slide.shapes if (shape.shape_type == MSO_SHAPE_TYPE.PICTURE if kind == "picture" else getattr(shape, "has_table", False))]
            matching = [shape for shape in candidates if shape.shape_id == shape_id]
            if not matching and len(candidates) == 1:
                matching = candidates
            if not matching:
                raise ValueError(f"Cannot bind {kind} asset on final slide {actual_number}")
            shape = matching[0]
            evidence_id = figure_or_table.get("evidence_id") or build_asset.get("evidence_id")
            if not evidence_id:
                ids = spec.get("evidence_ids", [])
                if len(ids) == 1:
                    evidence_id = ids[0]
            record = records.get(evidence_id)
            if record is None:
                raise ValueError(f"Asset needs a valid evidence_id on slide {actual_number}")
            assets.append({
                "kind": kind,
                "shape_id": shape.shape_id,
                "sha256": sha256_bytes(shape.image.blob) if kind == "picture" else shape_text_hash(shape),
                "path": build_asset.get("path", figure_or_table.get("path", "")),
                "caption": figure_or_table.get("caption", ""),
                "evidence_id": evidence_id,
                "source_file": record.get("source_file", ""),
                "locator": record.get("locator", ""),
            })

        evidence_ids = []
        for item in claims + assets:
            for evidence_id in item.get("evidence_ids", [item["evidence_id"]]):
                if evidence_id not in evidence_ids:
                    evidence_ids.append(evidence_id)
        entries.append({
            "slide": actual_number,
            "title": title,
            "narrative_role": role or "",
            "evidence_ids": evidence_ids,
            "claims": claims,
            "assets": assets,
            "non_claim_text": list(spec.get("non_claim_text", [])) + (role_texts if not texts and role in {"title", "transition"} else []),
            "non_evidence_assets": spec.get("non_evidence_assets", []),
            "notes": notes_text(slide),
            "uncertainty": spec.get("uncertainty"),
        })

    expected_numbers = list(range(args.start_slide, args.start_slide + len(entries)))
    if [entry["slide"] for entry in entries] != expected_numbers:
        raise ValueError("Final evidence slide numbers are not consecutive")
    result = {"case_id": plan.get("case_id", ""), "deck": str(args.deck.resolve()), "entries": entries}
    args.output.parent.mkdir(parents=True, exist_ok=True)
    args.output.write_text(json.dumps(result, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(json.dumps({"ok": True, "slides": len(entries), "claims": sum(len(entry["claims"]) for entry in entries), "assets": sum(len(entry["assets"]) for entry in entries), "output": str(args.output)}, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"sync_evidence.py: {type(exc).__name__}: {exc}", file=sys.stderr)
        raise SystemExit(1)
