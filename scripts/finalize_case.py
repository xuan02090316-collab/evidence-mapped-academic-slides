#!/usr/bin/env python3
"""Finalize result.json with schema, artifact, and audit validation."""

from __future__ import annotations

import argparse
import hashlib
import json
import os
from pathlib import Path
import sys
import tempfile
from datetime import datetime, timezone

from contract_utils import fields, nested_allows, validate_result


def utc_now() -> str:
    return datetime.now(timezone.utc).isoformat().replace("+00:00", "Z")


def load_json(path: Path):
    with path.open("r", encoding="utf-8-sig") as handle:
        return json.load(handle)


def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def atomic_json(path: Path, value: object) -> None:
    fd, temp_name = tempfile.mkstemp(prefix=path.name + ".", dir=path.parent)
    try:
        with os.fdopen(fd, "w", encoding="utf-8", newline="\n") as handle:
            json.dump(value, handle, ensure_ascii=False, indent=2)
            handle.write("\n")
        os.replace(temp_name, path)
    except Exception:
        try:
            os.unlink(temp_name)
        except OSError:
            pass
        raise


def read_jsonl(path: Path) -> list:
    if not path.is_file():
        return []
    records = []
    with path.open("r", encoding="utf-8-sig") as handle:
        for line_number, line in enumerate(handle, start=1):
            if line.strip():
                try:
                    records.append(json.loads(line))
                except json.JSONDecodeError as exc:
                    raise ValueError(f"Invalid JSONL at {path}:{line_number}: {exc}") from exc
    return records


def within(path: Path, root: Path) -> bool:
    try:
        path.resolve().relative_to(root.resolve())
        return True
    except ValueError:
        return False


def set_path_field(result: dict, aliases: list[str], path: Path | None, structured: object = None) -> None:
    if path is None:
        return
    for key in aliases:
        if key not in result:
            continue
        current = result[key]
        if isinstance(current, list):
            if structured is not None and key in {"evidence", "evidence_map", "page_evidence"} and isinstance(structured, dict):
                result[key] = structured.get("entries", [])
            else:
                result[key] = [str(path.resolve())]
        elif isinstance(current, dict) and structured is not None:
            result[key] = structured
        elif current is None or isinstance(current, str):
            result[key] = str(path.resolve())


def set_previews(result: dict, preview_dir: Path, previews: list[str]) -> None:
    if "previews" not in result:
        return
    current = result["previews"]
    if isinstance(current, list) or current is None:
        result["previews"] = previews
    elif isinstance(current, str):
        result["previews"] = str(preview_dir.resolve())


def set_uncertainty(result: dict, values: list[str]) -> None:
    if "uncertainty" not in result:
        return
    if isinstance(result["uncertainty"], str):
        result["uncertainty"] = "; ".join(values)
    elif isinstance(result["uncertainty"], list) or result["uncertainty"] is None:
        result["uncertainty"] = values


def mapped_status(contract: dict, current: object, status: str) -> str:
    spec = fields(contract).get("status")
    enum = spec.get("enum", []) if isinstance(spec, dict) else []
    candidates = {
        "complete": ["complete", "completed", "success", "done"],
        "partial": ["partial", "incomplete"],
        "failed": ["failed", "error"],
    }[status]
    if enum:
        for candidate in candidates:
            if candidate in enum:
                return candidate
        raise ValueError(f"Status {status!r} has no compatible enum value in {enum}")
    return status if isinstance(current, str) or current is None else status


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output-dir", required=True, type=Path)
    parser.add_argument("--case", type=Path, help="Original case.json; required for complete status")
    parser.add_argument("--status", required=True, choices=["partial", "complete", "failed"])
    parser.add_argument("--deck", type=Path)
    parser.add_argument("--pdf", type=Path)
    parser.add_argument("--evidence", type=Path)
    parser.add_argument("--preview-dir", type=Path)
    parser.add_argument("--audit", type=Path)
    parser.add_argument("--render-report", type=Path)
    parser.add_argument("--uncertainty", action="append", default=[])
    args = parser.parse_args()

    result_path = args.output_dir / "result.json"
    if not result_path.is_file():
        raise FileNotFoundError("Run bootstrap_case.py first; result.json is missing")
    result = load_json(result_path)
    if not isinstance(result, dict) or not result.get("case_id"):
        raise ValueError("result.json must be an object containing case_id")
    contract = {}
    if args.case:
        case = load_json(args.case)
        if result["case_id"] != case.get("case_id", case.get("id")):
            raise ValueError("result.json case_id does not match original case")
        contract = case.get("output_contract", {})
    elif args.status == "complete":
        raise ValueError("Complete status requires --case with the original output_contract")

    for label, path in [("deck", args.deck), ("PDF", args.pdf), ("evidence", args.evidence), ("audit", args.audit), ("render report", args.render_report)]:
        if path is not None and not within(path, args.output_dir):
            raise ValueError(f"Declared {label} must be inside output-dir: {path}")
        if path is not None and not path.is_file():
            if args.status == "complete":
                raise FileNotFoundError(f"Declared {label} does not exist: {path}")
            args.uncertainty.append(f"Declared {label} does not exist: {path}")
    if args.preview_dir is not None:
        if not within(args.preview_dir, args.output_dir):
            raise ValueError("Preview directory must be inside output-dir")
        if not args.preview_dir.is_dir():
            if args.status == "complete":
                raise FileNotFoundError(f"Declared preview directory does not exist: {args.preview_dir}")
            args.uncertainty.append(f"Declared preview directory does not exist: {args.preview_dir}")

    current_uncertainty = result.get("uncertainty", [])
    if isinstance(current_uncertainty, str):
        uncertainties = [current_uncertainty] if current_uncertainty else []
    elif isinstance(current_uncertainty, list):
        uncertainties = current_uncertainty
    else:
        uncertainties = []
    for item in args.uncertainty:
        if item not in uncertainties:
            uncertainties.append(item)

    evidence_value = load_json(args.evidence) if args.evidence and args.evidence.is_file() else None
    previews = sorted(str(path.resolve()) for path in args.preview_dir.iterdir() if path.is_file() and path.suffix.lower() == ".png") if args.preview_dir and args.preview_dir.is_dir() else []
    set_path_field(result, ["presentation", "presentation_path", "editable_presentation", "pptx", "pptx_path", "deck_path"], args.deck)
    set_path_field(result, ["pdf", "pdf_path", "rendered_pdf", "export_pdf"], args.pdf)
    set_path_field(result, ["evidence_map", "evidence", "page_evidence"], args.evidence, evidence_value)
    if args.preview_dir:
        set_previews(result, args.preview_dir, previews)

    if "status" in result:
        result["status"] = mapped_status(contract, result["status"], args.status)
    set_uncertainty(result, uncertainties)
    change_records = read_jsonl(args.output_dir / "changes.jsonl")
    if "changes" in result:
        if isinstance(result["changes"], str):
            result["changes"] = str((args.output_dir / "changes.jsonl").resolve())
        elif isinstance(result["changes"], list) or result["changes"] is None:
            result["changes"] = change_records
    if "artifacts" in result and isinstance(result["artifacts"], dict):
        for key, path in [
            ("audit_report", args.audit),
            ("render_report", args.render_report),
            ("run_log", args.output_dir / "run_log.jsonl"),
            ("change_log", args.output_dir / "changes.jsonl"),
        ]:
            if path and path.is_file() and nested_allows(contract, "artifacts", key):
                result["artifacts"][key] = str(path.resolve())

    if args.status == "complete":
        required = {"deck": args.deck, "PDF": args.pdf, "evidence": args.evidence, "audit": args.audit, "render report": args.render_report}
        missing = [label for label, path in required.items() if path is None]
        if not previews:
            missing.append("PNG previews")
        if missing:
            raise ValueError("Complete status requires " + ", ".join(missing))
        audit = load_json(args.audit)
        if not audit.get("ok") or audit.get("errors") or audit.get("unverified_critical_checks"):
            raise ValueError("Complete status rejected: audit has errors or unverified critical checks")
        if audit.get("deck_sha256") != sha256(args.deck):
            raise ValueError("Complete status rejected: audit is not bound to the current deck hash")
        for prefix, path in [("evidence", args.evidence), ("pdf", args.pdf), ("render_report", args.render_report)]:
            if audit.get(prefix + "_sha256") != sha256(path):
                raise ValueError(f"Complete status rejected: audit is not bound to the current {prefix} hash")
            if Path(audit.get(prefix + "_path", "")).resolve() != path.resolve():
                raise ValueError(f"Complete status rejected: audit is not bound to the current {prefix} path")
        if audit.get("expected_slide_count") is None:
            raise ValueError("Complete status rejected: expected slide count was not audited")
        if not audit.get("visual_inspection_passed"):
            raise ValueError("Complete status rejected: per-page visual inspection has not passed")

    contract_errors = validate_result(result, contract, strict_content=args.status == "complete") if args.case else []
    if contract_errors:
        raise ValueError("Output contract validation failed: " + " | ".join(contract_errors))

    atomic_json(result_path, result)
    with (args.output_dir / "run_log.jsonl").open("a", encoding="utf-8", newline="\n") as handle:
        handle.write(json.dumps({"timestamp": utc_now(), "event": "finalize", "status": args.status}, ensure_ascii=False) + "\n")
    print(json.dumps({"ok": True, "status": args.status, "result": str(result_path), "preview_count": len(previews), "uncertainty_count": len(uncertainties), "contract_checks": bool(args.case)}, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"finalize_case.py: {type(exc).__name__}: {exc}", file=sys.stderr)
        raise SystemExit(1)
