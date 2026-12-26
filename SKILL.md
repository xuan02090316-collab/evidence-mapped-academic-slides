---
name: evidence-mapped-academic-slides
description: Use when turning papers, research notes, figures, or an existing deck into an editable academic presentation with a slide-level narrative, speaker notes, source/evidence mapping, template preservation, and rendered QA. Also use for slide-count adaptation, audience/language revision, figure insertion, or iterative deck editing where scientific claims must remain traceable. Do not use for manuscript-only copyediting, literature review without slides, or standalone data visualization that is not part of a presentation.
---

# Evidence-mapped academic slides

Produce an editable, verifiable presentation from the actual case materials. A slide is a claim-organized unit of communication, not a repository for copied paragraphs. Preserve the source's quantitative values, qualifiers, figure identities, and uncertainty. Save a usable partial deliverable early, then improve it.

## Non-negotiable rules

1. Read `/input/case.json`, the supplied `task.md`, `environment/resources.yaml` when present, and the actual source files before planning. Never infer scientific content from a filename, topic label, or this instruction file.
2. The case's `output_contract` is authoritative. `result.json` must contain `case_id` and every original contract field. Do not replace the contract with a preferred schema.
3. Use only supplied or explicitly cited materials. Never invent results, citations, source locations, template features, software state, rendering success, or benchmark scores.
4. Preserve exact numerical values and significant qualifiers. Distinguish source statements, direct calculations, and inference. Mark unreadable or missing evidence instead of guessing.
5. Use real source figures or reproducible redraws from supplied data. Do not create decorative charts that could be mistaken for results. Do not use image generation as a substitute for a missing scientific figure.
6. Treat the template and any starting deck as constraints. Preserve slide size, theme, master/layout relationships, footer conventions, and required existing slides. Edit the requested scope only.
7. All delivered slide text must remain editable. Keep speaker notes and evidence mappings synchronized with the final slide order.
8. Render the actual final deck to PDF and page images when the environment provides a renderer. Inspect every page. A generated PPTX without render inspection is not a completed visual deliverable.
9. Keep versions and change records. Never overwrite the only copy of a starting deck or a prior iteration.
10. If time or dependencies run out, deliver honest partial artifacts with explicit limitations. Do not claim completion when a required artifact or check is missing.

## Resolve paths and tools

Set `SKILL_DIR` to the directory containing this loaded `SKILL.md`, not to the process working directory. In the evaluator this is normally `/skills/weekly-skill`. Resolve all scripts relative to that directory.

Use `/app/work` for intermediate files and `/app/output` for final artifacts when these directories exist. For other hosts, choose explicit work and output directories. Input is normally under `/input`; do not write into it.

Inspect available tools before use. PDF parsing receives the actual PDF without a pre-extracted answer layer. Prefer the provided PDF, Office, and font tools described by `environment/resources.yaml`; otherwise detect documented local commands such as `pdftotext`, `pdftoppm`, `pdfinfo`, and `soffice`. Record unavailable tools and degraded checks in `run_log.jsonl` and `result.json`.

## Execution workflow

### 1. Bootstrap and preserve the contract immediately

Run:

```bash
python "$SKILL_DIR/scripts/bootstrap_case.py" \
  --case /input/case.json \
  --task /input/task.md \
  --input-root /input \
  --work /app/work \
  --output /app/output
```

If `task.md` is at another supplied path, pass that path. The script inventories inputs, records available tools, initializes the evidence map and change log, and writes an in-progress `result.json` containing all contract fields. Inspect its warnings before continuing.

Read the complete case constraints: requested operation, audience, language, duration, exact slide count or range, required sections, template, starting deck, output fields, and prohibitions. Resolve conflicting instructions explicitly; do not silently choose a convenient interpretation.

### 2. Build a source inventory and evidence table

Extract text from each actual PDF or document. Record page count and extraction failures. For each source, assign a stable identifier based on its real path. Inspect figures and tables visually when extraction is ambiguous.

Create `/app/work/source_evidence.jsonl`, one record per candidate claim or asset:

```json
{"evidence_id":"E001","source_file":"/input/paper.pdf","locator":"p. 4, Results, Fig. 2","quote":"Exact supporting text or caption","kind":"result|method|limitation|figure|table","usable":true,"uncertainty":null}
```

A locator must support independent retrieval: PDF page plus section/figure/table, document heading, worksheet/cell range, or data-file row/query. A filename alone is insufficient for a scientific claim. Keep quotes short and exact. For visual evidence, record the figure number, panel, caption, and PDF page.

Do not promote a statement to a slide claim until it has evidence. A computed value must also record formula, inputs, and rounding. An inference must be labeled as inference on the slide or in its notes.

For the first complete-order draft, cover the required narrative with a small set of decisive claims rather than exhaustively encoding the paper. A native table is one evidence-mapped asset; do not create a separate evidence record for every cell. Add secondary claims only when the slide budget and remaining time permit.

### 3. Plan the narrative before editing slides

Write `/app/work/deck_plan.json` using the schema in `references/output-contract.md`. Start from the requested audience and time. Allocate slides to the research problem, methods, principal results, limitations, and conclusion according to the case; do not force a generic section order when the task specifies one.

Each slide must have:

- one explicit narrative role and one defensible title or claim;
- no more content than can be presented in its allotted time;
- exact source-backed bullets, numbers, labels, and units;
- real figure/table assets with caption and source, where needed;
- speaker notes that explain transitions and qualifications rather than repeat every bullet;
- evidence IDs covering every substantive claim and asset.

Preserve important negative or unfavorable results and source qualifiers. Do not strengthen a conclusion for presentation impact. Put detailed derivations, secondary results, and backup evidence in appendix slides only when the slide budget permits.

For an editing task, map each requested change to existing slide numbers and shape identifiers before modifying anything. Keep unchanged slides byte-for-byte where practical and record any unavoidable normalization by the editing library.

### 4. Create an early editable deck

Use the supplied template or starting deck. For a new deck based on a template:

```bash
python "$SKILL_DIR/scripts/build_deck.py" \
  --plan /app/work/deck_plan.json \
  --template /input/template.pptx \
  --asset-root /input \
  --output /app/output/versions/v001.pptx \
  --report /app/work/build-v001.json
```

For append-only work on a starting deck, replace `--template` with `--starting-deck` and add `--mode append`; the build report records actual page numbers after the offset. For scoped substitutions, deletion, reordering, picture replacement, or notes edits, use `edit_deck.py` against a new version:

```bash
python "$SKILL_DIR/scripts/edit_deck.py" \
  --starting-deck /app/work/v001.pptx \
  --operations /app/work/edit-operations.json \
  --output /app/output/versions/v002.pptx \
  --change-log /app/output/changes.jsonl \
  --report /app/work/edit-v002-diff.json
```

The operations schema is in `references/output-contract.md`. Do not rebuild unrelated slides. The builder/editor is optional only when a provided Office tool performs the operation more faithfully and produces equivalent version and diff records.

The builder requires `python-pptx` and Pillow. If unavailable, use the environment's Office editing route. If no editable presentation route exists, retain the plan and evidence map, mark the presentation missing, and report the dependency failure. Never substitute a text outline renamed as `.pptx`.

Copy the starting deck to `/app/work` before direct edits. Save successive versions as `v001.pptx`, `v002.pptx`, and so on. Add one JSON record per revision to `changes.jsonl` with `version`, `timestamp`, `slides`, `before`, `after`, `reason`, `evidence_ids`, and `reversible_to`. Do not overwrite the supplied original.

### 5. Synchronize page-level evidence

Create `/app/output/evidence_map.json` from the finalized plan and slide order. For a deck described by `deck_plan.json`, synchronize claims, notes, picture/table shape IDs and hashes automatically:

```bash
python "$SKILL_DIR/scripts/sync_evidence.py" \
  --plan /app/work/deck_plan.json \
  --source-evidence /app/work/source_evidence.jsonl \
  --deck /app/output/presentation.pptx \
  --build-report /app/work/build-v001.json \
  --output /app/output/evidence_map.json
```

Use `claim_evidence` in the plan to bind the main claim and each bullet. When several evidence IDs occur on one slide, do not rely on implicit assignment. Split compound claims when practical; if one claim requires several sources, bind an array of all required evidence IDs rather than only the first source. Custom layout scripts must preserve the plan's claim text and notes or update the plan before synchronization; manually written maps require the same checks.

Use one entry per slide with `slide`, `title`, `narrative_role`, `evidence_ids`, `claims`, `assets`, `notes`, and `uncertainty`. Each claim has an `evidence_id` and records its source file, locator, exact quote or calculation, and `assertion_type` (`source`, `calculation`, or `inference`), matching the corresponding source-evidence record. Picture assets record final shape IDs and embedded-image hashes; native tables record shape IDs and table-text hashes. Cover every visible scientific paragraph, including bullets; table cells are covered by their mapped table asset. Use `non_claim_text` only for genuine non-claim template text. Title-only and transition slides may have no scientific claims, but must state that no external evidence is required.

Check both directions:

- every substantive slide statement and asset maps to evidence;
- every selected key source result is either presented or intentionally omitted for a documented scope reason.

After any edit or reordering, regenerate the map and verify slide numbers. Do not leave stale evidence from a previous version.

### 6. Render and inspect all pages

Render a copied final candidate, not the supplied original. Produce:

- `/app/output/presentation.pptx` as the identified final editable version;
- `/app/output/presentation.pdf` when rendering is available;
- `/app/output/previews/slide-001.png`, etc., for every page;
- `/app/output/render_report.json` with commands, tool versions, fonts, page counts, warnings, and failures.

Prefer the provided Office renderer. Otherwise run the hash-binding renderer:

```bash
python "$SKILL_DIR/scripts/render_deck.py" \
  --deck /app/output/presentation.pptx \
  --output-dir /app/output \
  --preview-dir /app/output/previews \
  --report /app/output/render_report.json \
  --renderer auto --overwrite
```

Use `--overwrite` only for an intentional rerender of the same output version. The script records every attempted command, exit status, output hash, and preview hash. If the environment supplies a more faithful renderer, produce an equivalent `render_report.json` with `deck_sha256`, `pdf_sha256`, page count, per-preview hashes, commands, and failures. If rendering is unavailable or fails, retain prior logs, set the appropriate uncertainty, and do not claim visual QA passed.

Generate a page-numbered contact sheet to make the first inspection efficient, then open any page whose text or figure is too small to verify at contact-sheet scale:

```bash
python "$SKILL_DIR/scripts/make_contact_sheet.py" \
  --previews /app/output/previews \
  --output /app/work/contact-sheet.png
```

Inspect the rendered pages at readable resolution. Check text overflow and overlap, clipping, image aspect ratio and cropping, figure legibility, font substitution, formula rendering, master/footer consistency, blank pages, and slide order. Compare against the template and source figures. Fix the cause and rerender; do not merely suppress an audit warning.

Write `/app/work/visual_inspection.json` after actual inspection, using the final deck hash and one record per page:

```json
{"deck_sha256":"SHA256_OF_FINAL_PPTX","pages":[{"slide":1,"passed":true,"issues":[],"checked":["overflow","clipping","fonts","figure","footer"]}]}
```

A failed page has `passed: false` and a nonempty `issues` list. Do not copy this illustrative JSON without replacing the hash and performing the inspection.

### 7. Audit, diff, and finalize

Run:

```bash
python "$SKILL_DIR/scripts/audit_deck.py" \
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
```

For scanned PDFs or figures whose source text needs OCR, add the claim's `extracted_text` path to a retained UTF-8 OCR/extraction file. The audit verifies exact quotes against that file; it does not treat an unreadable source as verified.

Then finalize the structured result:

```bash
python "$SKILL_DIR/scripts/finalize_case.py" \
  --output-dir /app/output \
  --case /input/case.json \
  --status complete \
  --deck /app/output/presentation.pptx \
  --pdf /app/output/presentation.pdf \
  --evidence /app/output/evidence_map.json \
  --preview-dir /app/output/previews \
  --audit /app/output/audit_report.json \
  --render-report /app/output/render_report.json
```

Use `--status partial` when any required artifact or check is unavailable; add every limitation with `--uncertainty "..."`. `complete` is rejected when the deck, evidence map, audit, PDF, previews, or declared uncertainties are inconsistent with completion. If the case does not require a renderer, document that scope explicitly rather than bypassing the check silently.

Before stopping, reread `result.json`, the final deck, and the rendered contact sheet or every page. Confirm that the final file is the intended version and that all paths exist. Keep `result.json`, artifacts, logs, and change records mutually consistent.

## Quality gates and failure handling

Follow `references/quality-gates.md` for evidence, layout, template, rendering, and version acceptance rules. Common failures require specific handling:

- **Missing or unreadable paper:** produce the contract-preserving partial result and identify exactly what could not be read; do not draft scientific claims.
- **Missing figure or bitmap-only figure:** use a faithful cropped original with source locator when permitted; do not infer unreadable data. Mark redraw impossible without underlying data.
- **Template has too few layouts:** select the closest existing layout and use aligned editable shapes without altering the master; record the constraint.
- **Missing fonts:** identify the font and substitution from actual render logs; choose an available metrically reasonable alternative only if allowed, then rerender.
- **Slide count exceeded:** move secondary detail to permitted backup slides or remove lower-priority claims; never shrink text below legibility to force fit.
- **Export failure:** preserve the editable version and logs, attempt a documented alternative renderer once, and mark visual verification incomplete if it still fails.
- **Ambiguous case instruction or source conflict:** preserve both interpretations in uncertainty and choose only when the task provides a precedence rule; otherwise narrow the deliverable and state the ambiguity.

Use hard checkpoints under the 900-second budget. By 300 seconds, save an editable `v001.pptx` containing the title and every slide that already has verified content; a title-only or section-partial deck is acceptable only while `result.json` remains `in_progress`/`partial`. By 600 seconds, save a complete-order candidate and obtain the first full render. Reserve at least 120 seconds for correction, evidence synchronization, contract validation, and finalization. After each successful build or edit, copy or identify the current best version immediately; do not hold the only usable deck in memory.

Plan one concentrated layout revision after the first render when needed. Do not repeatedly rebuild the whole deck for stylistic exploration; subsequent revisions must repair an identified scientific, template, overflow, or synchronization defect. Synchronize evidence after the selected final edit rather than maintaining parallel copies by hand. On timeout or an unrecoverable exception, run `finalize_case.py --case /input/case.json --status partial` with the actual available artifacts and specific uncertainty.
