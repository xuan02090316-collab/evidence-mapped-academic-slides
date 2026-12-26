#!/usr/bin/env python3
"""Initialize a case workspace without inventing scientific or result content."""

from __future__ import annotations

import argparse
import importlib.util
import json
import os
from pathlib import Path
import shutil
import sys
import tempfile
from datetime import datetime, timezone

from contract_utils import allows_extra, initial_result


def utc_now() -> str:
    return datetime.now(timezone.utc).isoformat().replace("+00:00", "Z")


def atomic_text(path: Path, text: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, temp_name = tempfile.mkstemp(prefix=path.name + ".", dir=path.parent)
    try:
        with os.fdopen(fd, "w", encoding="utf-8", newline="\n") as handle:
            handle.write(text)
        os.replace(temp_name, path)
    except Exception:
        try:
            os.unlink(temp_name)
        except OSError:
            pass
        raise


def write_json(path: Path, value: object) -> None:
    atomic_text(path, json.dumps(value, ensure_ascii=False, indent=2) + "\n")


def append_jsonl(path: Path, value: object) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("a", encoding="utf-8", newline="\n") as handle:
        handle.write(json.dumps(value, ensure_ascii=False) + "\n")


def inventory_files(root: Path) -> list[dict]:
    records = []
    if not root.exists():
        return records
    for path in sorted(root.rglob("*")):
        if path.is_file() and not path.is_symlink():
            try:
                stat = path.stat()
            except OSError:
                continue
            records.append({
                "path": str(path.resolve()),
                "relative_path": str(path.relative_to(root)),
                "size_bytes": stat.st_size,
                "suffix": path.suffix.lower(),
            })
    return records


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--case", required=True, type=Path)
    parser.add_argument("--task", type=Path)
    parser.add_argument("--input-root", required=True, type=Path)
    parser.add_argument("--work", required=True, type=Path)
    parser.add_argument("--output", required=True, type=Path)
    args = parser.parse_args()

    if not args.case.is_file():
        raise FileNotFoundError(f"Case JSON not found: {args.case}")
    with args.case.open("r", encoding="utf-8-sig") as handle:
        case = json.load(handle)
    if not isinstance(case, dict):
        raise ValueError("case.json must contain a JSON object")
    case_id = case.get("case_id", case.get("id"))
    if not case_id:
        raise ValueError("case.json lacks case_id (or id)")

    args.work.mkdir(parents=True, exist_ok=True)
    args.output.mkdir(parents=True, exist_ok=True)
    warnings = []
    if args.task and not args.task.is_file():
        warnings.append(f"Task file not found at supplied path: {args.task}")
    if not args.input_root.is_dir():
        warnings.append(f"Input root is not a directory: {args.input_root}")

    inventory = inventory_files(args.input_root)
    environment = {
        "timestamp": utc_now(),
        "python": sys.version,
        "commands": {name: shutil.which(name) for name in ["pdftotext", "pdftoppm", "pdfinfo", "soffice", "libreoffice"]},
        "python_modules": {name: importlib.util.find_spec(name) is not None for name in ["pptx", "PIL"]},
    }
    write_json(args.work / "inventory.json", {"case_id": case_id, "files": inventory})
    write_json(args.work / "environment.json", environment)

    plan_path = args.work / "deck_plan.json"
    if not plan_path.exists():
        write_json(plan_path, {
            "case_id": case_id,
            "title": "",
            "audience": "",
            "language": "",
            "slide_count": 0,
            "slides": [],
        })

    evidence_path = args.output / "evidence_map.json"
    if not evidence_path.exists():
        write_json(evidence_path, {"case_id": case_id, "deck": "", "entries": []})

    result_path = args.output / "result.json"
    if not result_path.exists():
        contract = case.get("output_contract", {})
        result = initial_result(contract, case_id)
        if allows_extra(contract, "sources") or "sources" in result:
            result["sources"] = [
                {"source_file": item["path"], "role": "supplied_input"}
                for item in inventory
                if item["path"] not in {str(args.case.resolve()), str(args.task.resolve()) if args.task else ""}
            ]
        if ("uncertainty" in result) and isinstance(result["uncertainty"], list):
            result["uncertainty"] = warnings.copy()
        write_json(result_path, result)
    else:
        warnings.append("Existing result.json preserved; verify its contract and status before finalization.")

    run_log = args.output / "run_log.jsonl"
    append_jsonl(run_log, {
        "timestamp": utc_now(),
        "event": "bootstrap",
        "case_id": case_id,
        "input_files": len(inventory),
        "warnings": warnings,
    })
    changes_path = args.output / "changes.jsonl"
    if not changes_path.exists():
        atomic_text(changes_path, "")

    print(json.dumps({
        "ok": True,
        "case_id": case_id,
        "input_files": len(inventory),
        "result": str(result_path),
        "deck_plan": str(plan_path),
        "warnings": warnings,
    }, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"bootstrap_case.py: {type(exc).__name__}: {exc}", file=sys.stderr)
        raise SystemExit(1)
