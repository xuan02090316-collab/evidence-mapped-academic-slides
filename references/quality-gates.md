# Quality gates

## Scientific and evidence acceptance

- Reproduce numbers, signs, units, uncertainty intervals, sample sizes, dataset names, model names, and citation numbers exactly unless a documented calculation requires otherwise.
- Preserve population, condition, baseline, metric, and evaluation-scope qualifiers near the claim they constrain.
- Do not silently round. When the task permits rounding, retain the original value in speaker notes or evidence mapping and state the rounding rule.
- Verify that figure number, panel, axis, legend, caption, and unit agree with the source. Never replace a missing result with a synthetic curve or unrelated stock image.
- Use original figures when exact visual identity matters. Redraw only from supplied underlying data or unambiguous tabulated values; label the redraw and preserve the original source.
- Keep limitations, negative results, conflicting findings, and causal-versus-correlational scope. Do not upgrade an association, pilot result, or model prediction into a general conclusion.
- Every substantive slide and every displayed asset must have bidirectionally consistent evidence mappings after the final reorder.
- Split compound claims into atomic claims when practical. If one displayed claim combines facts from multiple locations, bind every supporting evidence ID and verify each quote; a page-level ID alone is insufficient.
- A slide title must not omit a core mechanism or add an absolute qualifier that contradicts its body or source. For example, an architecture using attention and feed-forward layers must not be titled as consisting entirely of attention.

## Narrative and page acceptance

- The deck follows the requested audience, time, language, slide count, and required sections.
- Each slide has one narrative role and one main message. Titles state a claim where the evidence supports one; neutral titles are appropriate for methods, outlines, and transitions.
- Bullets are concise and parallel where appropriate, but not at the cost of dropping essential qualifiers. Speaker notes carry transitions, caveats, and explanation.
- The research problem, method, main results, limitations, and conclusion are covered in proportion to the case. Secondary detail does not displace the principal result.
- Text and figures are editable or replaceable where the format permits. A slide-sized screenshot of a whole page is not an editable deck.

## Template and layout acceptance

- Slide dimensions, theme, master/layout links, required logos, footers, and background remain consistent with the supplied template.
- Use existing placeholders before adding text boxes. Do not override theme fonts or colors without a case requirement or a documented legibility problem.
- Maintain safe margins and alignment. Avoid shape overlap except intentional template elements. Check the rendered result rather than trusting object coordinates alone.
- Figures retain aspect ratio. Captions and source locators are legible and associated with the correct asset. Use a concise source filename plus page/section/figure/table locator on slides; keep full local paths in the evidence files, not in presentation footers.
- Do not reduce body text below the case's minimum or, absent an explicit minimum, a normally legible presentation size merely to fit excess content.

## Render acceptance

- The final identified PPTX opens successfully after saving.
- PDF and PNG previews derive from the same final candidate. Page counts agree with slide count unless the case documents hidden slides or exporter behavior.
- Inspect every page for missing glyphs, substituted fonts, overflow, clipping, unintended cropping, low-resolution images, empty placeholders, and broken formulas.
- Record renderer and font diagnostics. Absence of a renderer is an explicit limitation, not a passed render check.
- After any correction, rerender and repeat the relevant visual and evidence checks.

## Iteration acceptance

- Keep the original input and each meaningful version. Use deterministic version names and identify one final delivery version.
- For local edits, record slide number, shape identifier where available, before/after content, reason, evidence, and rollback target.
- Compare final and previous versions slide by slide. Detect unintended changes to unchanged slides, masters, notes, and evidence mappings.
- A partial result distinguishes missing input, ambiguous judgment, unavailable software, and execution failure; these states are not interchangeable.

## Deterministic completion gates

- Re-read the original case during finalization and validate all original fields, types, enums, nested structures, required values, and additional-property restrictions.
- Verify source quotes against direct text extraction or a retained OCR/extraction file. A source pathname or locator string alone is not verification.
- Match every mapped claim, title, and notes entry to the actual final slide; stale mappings are errors.
- Bind the render report and visual inspection to the final PPTX SHA-256, and verify every PDF/PNG hash. Artifact counts alone are insufficient.
- Wrong slide count, empty scientific evidence, empty notes, missing render provenance, and uninspected pages prevent `complete`; they are not warnings that can be ignored.
