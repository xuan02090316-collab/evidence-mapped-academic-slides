# Output and intermediate contracts

The original `/input/case.json` and its `output_contract` always take precedence. The structures below are reusable intermediate contracts; they do not authorize dropping or renaming original result fields.

## `deck_plan.json`

```json
{
  "case_id": "example-case",
  "title": "Presentation title",
  "audience": "Specified audience",
  "language": "zh-CN",
  "slide_count": 2,
  "template": "/input/template.pptx",
  "slides": [
    {
      "number": 1,
      "title": "Slide title",
      "claim": "One source-qualified message",
      "narrative_role": "context|problem|method|result|limitation|conclusion|transition|backup",
      "layout": "Title and Content",
      "bullets": ["Exact, concise source-backed point"],
      "notes": "Speaker explanation and transition.",
      "evidence_ids": ["E001"],
      "claim_evidence": {"claim":"E001","Exact, concise source-backed point":"E001"},
      "figure": {
        "path": "/input/figure.png",
        "caption": "Original figure number and faithful caption",
        "source_file": "/input/paper.pdf",
        "locator": "p. 4, Fig. 2a",
        "evidence_id": "E001",
        "mode": "original|redraw"
      },
      "uncertainty": null
    }
  ]
}
```

`number` is consecutive and agrees with final slide order. `layout` may be a template layout name; `layout_index` is an optional zero-based fallback. `subtitle` is available for title slides. `figure` is optional. Relative asset paths are resolved against the plan directory and explicit asset roots.

Use `assertion_type` in the evidence map to distinguish source statements, calculations, and inferences. `mode: redraw` is allowed only when the underlying data and transformation are available and documented.

For an editable native table, replace `figure` with `table` on that slide:

```json
{"table":{"columns":["Model","BLEU"],"rows":[["Model A","1.0"]],"caption":"Faithful table caption","evidence_id":"E002"}}
```

Every row must match the columns length; a layout accepts one figure or one table. `merges` is optional and uses zero-based `[row,column]` coordinates including the header row. `claim_evidence.claim` binds the main slide claim; other keys are exact bullet strings. `claim_metadata` may specify `assertion_type`, `calculation`, `extracted_text`, and `uncertainty` by exact claim text. These fields let `sync_evidence.py` regenerate the final map without duplicating source quotes by hand.

## `evidence_map.json`

```json
{
  "case_id": "example-case",
  "deck": "/app/output/presentation.pptx",
  "entries": [
    {
      "slide": 1,
      "title": "Slide title",
      "narrative_role": "result",
      "evidence_ids": ["E001", "E002"],
      "claims": [
        {
          "evidence_id": "E001",
          "text": "Claim as shown on the slide",
          "source_file": "/input/paper.pdf",
          "locator": "p. 4, Results, Fig. 2",
          "quote": "Exact supporting source text",
          "assertion_type": "source",
          "extracted_text": "/app/work/ocr/paper-page-004.txt",
          "uncertainty": null
        }
      ],
      "assets": [{"kind":"picture","shape_id":5,"sha256":"SHA256_OF_EMBEDDED_IMAGE","caption":"Fig. 2a caption","evidence_id":"E002","source_file":"/input/paper.pdf","locator":"p. 4, Fig. 2a"}],
      "non_claim_text": ["Template footer or other explicitly non-claim text"],
      "non_evidence_assets": [{"shape_id":2,"reason":"Decorative template logo; no scientific content"}],
      "notes": "Final speaker notes",
      "uncertainty": null
    }
  ]
}
```

Every claim and asset has an `evidence_id` included in the slide's `evidence_ids`; its `source_file`, `locator`, and `quote` (for claims) must match the corresponding `source_evidence.jsonl` record. A compound claim also sets `evidence_ids` to all required IDs and stores each non-primary reference in `supporting_evidence` with the same `evidence_id`, `source_file`, `locator`, `quote`, and optional `extracted_text` fields. `sync_evidence.py` accepts either a string or a string array in `claim_evidence`; splitting into atomic claims is preferred when the components need separate presentation. Picture assets also carry the final slide's `shape_id` and embedded-image `sha256`, available in the builder report. Every final-slide picture must be mapped as an asset; only genuinely decorative template images may be listed under `non_evidence_assets` with a shape ID and reason. Every visible scientific paragraph must be covered by a mapped claim; use `non_claim_text` only for genuine template/footer/caption text that makes no scientific claim.

For calculations, put the formula, exact inputs, and rounding in `calculation` and retain the supporting source quote in `quote`. For inferences, state the inference's scope or uncertainty explicitly. `extracted_text` is optional when direct extraction from the source is available; for scanned PDFs or OCR, it points to the retained UTF-8 text used for exact quote verification. For title/transition slides with no external claim, use an empty `claims` list and set `notes` or `uncertainty` to explain that no external evidence is required. An empty map is invalid for a scientific results deck.

## `result.json`

Always preserve all fields from the original `output_contract` and `case_id`. The bootstrap and finalize scripts additionally maintain these fields unless the original contract defines stricter types:

```json
{
  "case_id": "example-case",
  "status": "in_progress|partial|complete|failed",
  "presentation": "/app/output/presentation.pptx",
  "pdf": "/app/output/presentation.pdf",
  "previews": ["/app/output/previews/slide-001.png"],
  "evidence_map": "/app/output/evidence_map.json",
  "sources": [
    {"source_file": "/input/paper.pdf", "role": "primary research material"}
  ],
  "uncertainty": ["Specific unresolved limitation"],
  "changes": [
    {"version": "v001", "reversible_to": null, "summary": "Initial editable draft"}
  ],
  "artifacts": {
    "audit_report": "/app/output/audit_report.json",
    "render_report": "/app/output/render_report.json",
    "run_log": "/app/output/run_log.jsonl",
    "change_log": "/app/output/changes.jsonl"
  }
}
```

Paths in final results must point to existing delivered files. A planned path is not a delivered artifact. `status: complete` requires honest completion of the actual case requirements, not merely the presence of these generic keys.

## Version and change records

Store `changes.jsonl` as UTF-8 JSON Lines, one independent record per line:

```json
{"version":"v002","timestamp":"2026-01-01T00:00:00Z","slides":[3],"before":"Original claim","after":"Source-qualified claim","reason":"Restore population qualifier","evidence_ids":["E014"],"reversible_to":"v001"}
```

Keep slide-level before/after text and asset hashes in `/app/work` when direct shape editing is used. Final delivery should identify the selected version and retain sufficient records to reproduce or reverse each requested edit.

## Scoped editing operations

`edit_deck.py` accepts a JSON array or an object containing `operations`. Operations apply sequentially, so page numbers refer to the deck state at that operation. Every operation requires `reason`; `evidence_ids` is recommended for scientific changes.

```json
{
  "operations": [
    {"action":"replace_text","slide":2,"shape_id":4,"text":"Source-qualified title","reason":"Restore scope","evidence_ids":["E014"]},
    {"action":"replace_run","slide":2,"shape_id":4,"paragraph_index":0,"run_index":1,"text":"qualified","reason":"Edit only one formatted run"},
    {"action":"replace_notes","slide":2,"text":"Updated speaker notes","reason":"Synchronize explanation"},
    {"action":"replace_picture","slide":3,"shape_name":"Picture 7","path":"figure-2.png","reason":"Replace with supplied original"},
    {"action":"move_slide","from":4,"to":3,"reason":"Present baseline before result"},
    {"action":"delete_slide","slide":5,"reason":"Remove duplicate transition"}
  ]
}
```

`replace_text` requires one newline-separated value per existing paragraph and preserves paragraph/first-run formatting. `replace_run` changes only the zero-based paragraph/run target and is preferred for mixed formatting, superscripts, or subscripts. Picture replacement retains the old bounding region, fits the new image without cropping, and records the resulting shape change. The report contains starting/final hashes and semantic diffs for text, notes, layout, position, shape geometry, and image assets.

## Render provenance

`render_report.json` must describe the actual final candidate:

```json
{
  "ok": true,
  "renderer": "soffice+pdftoppm",
  "deck": "/app/output/presentation.pptx",
  "deck_sha256": "SHA256",
  "pdf": "/app/output/presentation.pdf",
  "pdf_sha256": "SHA256",
  "page_count": 1,
  "previews": [{"slide":1,"path":"/app/output/previews/slide-001.png","sha256":"SHA256"}],
  "attempts": [],
  "errors": []
}
```

`visual_inspection.json` is separate from automated checks:

```json
{
  "deck_sha256": "SHA256_OF_FINAL_PPTX",
  "pages": [{"slide":1,"passed":true,"issues":[],"checked":["overflow","clipping","fonts","figure","footer"]}]
}
```

Every page needs one inspection record. Any unresolved issue or hash mismatch prevents `complete`.
