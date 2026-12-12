---
name: editable-evidence-slides
description: Build or edit an academic PowerPoint from supplied research material while preserving template rules, source evidence and unaffected slide objects.
---

Read the actual `/input/task.md`, `/input/case.json`, paper, template and starting PPTX. Decide whether the work order calls for a new deck, an adaptation or a local edit. Use `/app/work` for plans and `/app/output` for the final editable deck, rendered preview and case-specific `result.json`. Preserve the actual required page count, audience and template constraints.

Create a page ledger before editing: destination slide and claim; source page/figure/table; exact figures, units and comparison conditions; intended visual; spoken note; planned change. Inspect every source chart: redraw from supplied numeric data only. If only a raster image is available, cite and use that image without inventing data values. Distinguish missing evidence from a negative result. Prefer one defensible claim per page and allocate space to the decisive visual.

For a new deck, inspect template layouts with `slides.py inspect`; write the compact JSON plan described in `README.md`, then call `slides.py build PLAN OUT --template TEMPLATE`. For an existing deck, render and inspect it first. Write guarded edits with page, shape index when needed, exact previous content, replacement and source locator. Apply `slides.py revise START EDITS OUT`. The helper supports text across rich-text runs, a specific table cell, speaker notes and source-backed chart data; use a native editor for unsupported diagrams or edits that require reshaping the layout. Keep the starting deck and unaffected pages intact.

Render the final PPTX with `slides.py render`. Inspect changed pages and all affected neighboring pages for clipped text, missing fonts, chart labels, visual overlap and template deviations. Verify the displayed numbers, citations and speaker notes against the paper. Compare the before and after deck, and record the actual edit list, source locators, unresolved items and file paths in `result.json` using all original output-contract fields and `case_id`. Report a partial result when evidence or rendering is missing. The bundled example is synthetic, not a formal case answer.


## Structural self-check (required before publishing)

Run the deck audit on the built file and do not report completion while it fails:

```
python /skills/weekly-skill/deckcheck.py /app/output/<deck>.pptx /app/output
```

It reads the real PPTX rather than the preview and reports what a preview hides: shapes running outside the canvas, type below 8 pt, pictures stretched away from their native aspect ratio, missing title slots and missing page numbers, together with master and layout counts. It writes `deck-audit.json` and exits non-zero on a hard defect — fix the deck and rerun instead of shipping a deck that fails it. A pass proves structure and provenance only; the numbers, captions and claims still need a read against the source paper.
