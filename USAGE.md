# Usage and method

## Purpose

This Skill converts actual research materials into an editable academic presentation with a claim-oriented slide sequence, speaker notes, page-level evidence mapping, template-preserving editing, rendering previews, and version records. It supports new decks, append-only additions, and scoped edits to existing decks. It does not replace paper analysis, scientific plotting, manuscript editing, or PowerPoint itself.

## Inputs

Required:

- a case JSON containing `case_id` and `output_contract`;
- the actual task instructions and research materials;
- the requested audience, language, duration, and slide count when applicable.

Optional:

- a PPTX template or starting deck;
- source figures, tables, datasets, OCR text, and existing presentation assets;
- an environment resource manifest describing PDF and Office tools.

The Skill reads source content rather than relying on topic labels. Missing inputs produce a partial result, not invented content. Direct field mappings and common JSON Schema contracts are supported, including required fields, types, enums, nested objects, local `$ref`, and `additionalProperties` restrictions.

## Outputs

The exact `output_contract` controls `result.json`. Typical artifacts are:

- `presentation.pptx`: final editable deck;
- `presentation.pdf` and `previews/slide-*.png`: actual final render;
- `evidence_map.json`: claim- and asset-level source locations for every slide;
- `render_report.json`: renderer commands plus deck/PDF/PNG hashes;
- `audit_report.json`: scientific, structural, contract, and provenance checks;
- `run_log.jsonl` and `changes.jsonl`: execution and version history;
- `result.json`: case ID, status, artifacts, sources, uncertainties, and all original contract fields.

Generic result fields are added only when the contract permits them. Final paths must be inside the output directory and refer to existing files.

## Invocation

Resolve `SKILL_DIR` to the loaded Skill directory. In the standard evaluator:

```bash
python /skills/weekly-skill/scripts/bootstrap_case.py \
  --case /input/case.json --task /input/task.md \
  --input-root /input --work /app/work --output /app/output
```

Read the sources, create `/app/work/source_evidence.jsonl`, and write `/app/work/deck_plan.json`. Build an early draft by 300 seconds:

```bash
python /skills/weekly-skill/scripts/build_deck.py \
  --plan /app/work/deck_plan.json --template /input/template.pptx \
  --asset-root /input --output /app/output/versions/v001.pptx \
  --report /app/work/build-v001.json
```

For append-only changes, use `--starting-deck /app/work/original.pptx --mode append` instead of `--template`. The report maps plan page numbers to actual page numbers after the append offset. A slide may specify a native editable `table` instead of a `figure`; `claim_evidence` binds the main claim and each bullet to source IDs.

After selecting the final version, generate the page map directly from actual slide text, notes, pictures and tables:

```bash
python /skills/weekly-skill/scripts/sync_evidence.py \
  --plan /app/work/deck_plan.json \
  --source-evidence /app/work/source_evidence.jsonl \
  --deck /app/output/presentation.pptx \
  --build-report /app/work/build-v001.json \
  --output /app/output/evidence_map.json
```

### Scoped editing

Create an operations JSON according to `references/output-contract.md`, then run:

```bash
python /skills/weekly-skill/scripts/edit_deck.py \
  --starting-deck /app/output/versions/v001.pptx \
  --operations /app/work/edit-operations.json \
  --output /app/output/versions/v002.pptx \
  --change-log /app/output/changes.jsonl \
  --report /app/work/edit-v002-diff.json
```

Supported operations are paragraph-aware text replacement, single-run replacement, notes replacement, uncropped picture replacement, slide deletion, and slide reordering. Each operation requires a reason. Use `replace_run` for mixed formatting. The output is a new version with starting/final hashes, semantic diff, and rollback target; the input is never overwritten.

### Render and inspect

Identify the selected final version as `/app/output/presentation.pptx`, then run:

```bash
python /skills/weekly-skill/scripts/render_deck.py \
  --deck /app/output/presentation.pptx \
  --output-dir /app/output --preview-dir /app/output/previews \
  --report /app/output/render_report.json --renderer auto --overwrite
```

`auto` tries LibreOffice/`pdftoppm` and, on Windows, PowerPoint. Use `--renderer soffice` or `--renderer powerpoint` to select one route. `--overwrite` is only for an intentional rerender. The script rejects missing/empty outputs and records every attempt. A different provided Office renderer may be used if it produces the same hash-bound manifest.

Create `/app/work/contact-sheet.png` with `make_contact_sheet.py --previews /app/output/previews --output /app/work/contact-sheet.png`, then inspect every final PNG at readable resolution. Write `/app/work/visual_inspection.json` with the final deck SHA-256 and one `passed`/`issues` record per page. Automated bounds checks and contact sheets do not replace this inspection.

### Audit and finalize

```bash
python /skills/weekly-skill/scripts/audit_deck.py \
  --deck /app/output/presentation.pptx \
  --evidence /app/output/evidence_map.json \
  --source-evidence /app/work/source_evidence.jsonl \
  --input-root /input \
  --pdf /app/output/presentation.pdf \
  --preview-dir /app/output/previews \
  --render-report /app/output/render_report.json \
  --visual-inspection /app/work/visual_inspection.json \
  --expected-slides SLIDE_COUNT_FROM_CASE \
  --report /app/output/audit_report.json

python /skills/weekly-skill/scripts/finalize_case.py \
  --output-dir /app/output --case /input/case.json --status complete \
  --deck /app/output/presentation.pptx --pdf /app/output/presentation.pdf \
  --evidence /app/output/evidence_map.json \
  --preview-dir /app/output/previews --audit /app/output/audit_report.json \
  --render-report /app/output/render_report.json
```

The audit rejects missing or inconsistent claim/asset evidence IDs, unmapped visible scientific paragraphs, nonexistent sources, absent or mismatched exact quotes, stale slide text/title/notes, empty scientific evidence, empty notes, wrong page counts, missing previews, image/render hash mismatches, and incomplete visual inspection. For scanned sources, set the claim's `extracted_text` to the retained UTF-8 OCR/extraction file.

Use `--status partial --uncertainty "specific limitation"` when required inputs or checks are unavailable. A partial result still undergoes contract type validation. `complete` requires the original case, all required artifacts, a clean strict audit, expected slide count, same-source rendering, and passed per-page visual inspection.

See `examples/minimal-example.md` for a synthetic interface invocation and `TESTING.md` for the actual synthetic test scope.

## Dependencies

- Python 3.10+ for all scripts.
- Python standard library for contract handling, bootstrap, and finalization.
- `python-pptx` and Pillow for PPTX construction, editing, rendering validation, and structural auditing.
- LibreOffice plus `pdftoppm`, or Microsoft PowerPoint on Windows, for the automated renderer; an equivalent provided Office renderer is also supported.
- `pdftotext` for direct PDF quote checks, or retained OCR/extracted text for scanned sources.
- `pdfinfo` is optional; render-manifest page counts and PNG validation remain available without it.

Install Python dependencies only when permitted and not already supplied:

```bash
python -m pip install -r "$SKILL_DIR/requirements.txt"
```

No script requires an API key or sends source material to an external service. If dependencies cannot be installed, use supplied Office tools or return an honest partial result.

## Method and scope

The workflow separates scientific evidence extraction, narrative planning, editable construction, source mapping, rendering, and final contract validation. This separation prevents slide edits from silently rewriting evidence and makes each revision reviewable. The builder handles common title/content/figure layouts and multiple masters; complex template-specific editing should use the scoped editor or provided Office tooling.

Known limits:

- bitmap-only figures do not provide reliable underlying numerical data;
- automatic bounds checks cannot detect every visual overlap or font substitution;
- unusual placeholders and long content may require manual layout selection and render correction;
- arithmetic calculations and scientific inference still require Agent/source verification beyond schema checks;
- the organizer's frozen cases and baseline comparisons are not bundled and no benchmark score is claimed.

## Self-check

Before delivery, verify:

1. every original result field and `case_id` is present with a compatible type and value;
2. the deck opens and matches the required slide count and order;
3. every scientific claim and figure has a retrievable source and verified exact quote;
4. notes, evidence entries, and slide numbers match the final version;
5. PDF/PNG hashes bind them to the final deck and every page has been inspected;
6. all output paths exist, uncertainty is explicit, and prior versions remain recoverable;
7. no credentials, prepared formal answers, or unsupported scores are included.
