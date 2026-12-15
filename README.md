# Editable slide interface

Use Python 3.10+, python-pptx 1.0+, Pillow, and LibreOffice (`soffice`) for headless PDF export. Windows PowerPoint export is also supported. PyMuPDF adds per-page PNGs.

`python slides.py inspect template.pptx template.json` lists master count, layout names/indexes, placeholder boxes and existing slide objects. `python slides.py build plan.json output.pptx [--template template.pptx]` creates a native editable deck, removing template example slides while retaining its masters and layouts. `python slides.py render output.pptx preview-dir` exports a real PDF and optional PNGs. `python slides.py revise start.pptx edits.json output.pptx` applies guarded edits to existing slides.

The UTF-8 plan has `slides` and optional `required_slides`. Each slide needs `title`, and may have `role`, `body` (short strings), `notes`, `transition`, `seconds`, `evidence` (paper locators), `layout_index`, and one `visual`. Visuals accept `type: image` plus `path`, `type: table` plus `rows`, or `type: bar`/`line` plus `categories` and `series`. A visual may include `caption` and `box` in inches `[left, top, width, height]`. Image `path` is resolved relative to the **plan file**, not the working directory. The optional `evidence_map`, `audience`, `duration_seconds`, `page_numbers` (default `true` for 3+ slides) and `qa` fields stay in the editable plan. Validate the total time and Q&A against the task. The build report records page layouts, hashes, final visual boxes, whether a page number was drawn and per-page warnings; it does not claim scientific correctness.

### Plan fields

| Field | Where | Type | Required | Meaning |
| --- | --- | --- | --- | --- |
| `slides` | top | array | yes | One object per slide, in order; must be non-empty |
| `required_slides` | top | int | no | If set, `build` fails unless `len(slides)` matches |
| `page_numbers` | top | bool | no | Draw page numbers bottom-right on non-cover slides; default `true` when there are 3+ slides |
| `audience`, `duration_seconds`, `evidence_map`, `qa` | top | any | no | Kept in the plan/report for the reviewer; not rendered |
| `title` | slide | string | yes | Non-empty; shortened by reducing point size if it cannot fit the placeholder |
| `role` | slide | string | no | `cover`/`title` uses title-slide layout and is left unnumbered; otherwise body |
| `body` | slide | string or string[] | no | Each string is one paragraph/bullet |
| `notes` | slide | string | no | Speaker note; `evidence` is appended as `Sources: …` |
| `evidence` | slide | string[] | no (strongly expected) | Paper locators (section/table/figure) for this page |
| `layout_index` | slide | int | no | Force a layout by index from `inspect` |
| `seconds`, `transition` | slide | number / string | no | Timing and hand-over line recorded in notes/report |
| `visual.type` | visual | `image`/`table`/`bar`/`line` | — | Anything else is rejected before a slide is written |
| `visual.path` | visual | string (image) | for image | Relative to the directory of the plan file |
| `visual.rows` | visual | string[][] (table) | for table | First row is treated as the header |
| `visual.categories` / `visual.series` | visual | string[] / `[{name, values}]` | for bar/line | `len(values)` must equal `len(categories)` |
| `visual.caption` | visual | string | no | Placed under the visual at 10 pt with a height fitted to its text |
| `visual.box` | visual | `[left, top, width, height]` inches | no | Requested position; may be nudged to avoid overlap |

`build` validates all of this first and fails with `slide N ("title…"): reason`, e.g. `slide 4: unknown visual type 'pie'; allowed: image, table, bar, line`, or `slide 5 ("…"): image not found: …/nope.png (resolved relative to plan); fix "path" or add the file`. No output file is written when it fails.

## Layout guards run during build

- **Title and body type are fitted to the box they own.** With a template, the size inherited from the layout/master is kept when it fits and reduced one point at a time until the estimated wrapped height fits the placeholder; the reduction is logged as a `warnings` entry. Without a template the same fit runs from 26/22 pt. Text is measured with a greedy wrap over the run sizes in the file (CJK glyphs counted as 1 em, Latin as ~0.52 em) and a 1.25 line factor.
- **A visual never lands on existing content.** Before placing an image, table or chart the requested `box` is tested against every shape that already has text, a chart, a table or a picture. If it collides, the nearest non-overlapping position on a 0.25 in grid is used instead and a `moved visual from [...] to [...]` warning is recorded. If nothing fits, the command raises `ValueError` and writes no file.
- **Tables are sized to their content.** Row heights are computed from the cells' wrapped text so PowerPoint does not silently grow the table later; the table's box height becomes the sum of its rows, and that height takes part in the collision test.
- **Empty placeholders are dropped.** A layout such as "Two Content" leaves an extra empty content placeholder on the slide; it is removed after the build so it cannot show an edit prompt or overlap the visual.
- **Page numbers are drawn when the layout only defines a slot.** `add_slide` never clones a layout's `SLIDE_NUMBER` placeholder, so `build` writes a 10 pt right-aligned number bottom-right on non-cover slides (skipped if the slide already shows one or if its layout supplied a real slide-number placeholder). Each page's report entry carries `page_number: true/false`.

Because build and audit share the same measurement, a deck that passes `deckcheck.py` should stay inside its boxes when rendered.

## Audit report (`deck-audit.json`)

Keys: `slides`, `size_inch`, `masters`, `layout_count`, `page_number_slides`, `fonts_explicit`, `theme` (`part`, `fonts_major`, `fonts_minor`, `fonts_major_ea`, `fonts_minor_ea`, `colors`), `hard_defects`, `warnings`, `ok`, `pages` (per page: shape count, text-run count, smallest point size, title-slot flag, overflow list, picture distortions, per-text needed/available height). Pass `--require-page-numbers` to make missing page numbers a hard defect; otherwise it stays a warning.

## `result.json` contract check

`python check_result.py /input/case.json /output/result.json` verifies the record, not the science:

- **hard** `case_id` equals the case file's `case_id`;
- **hard** every key of the case's `output_contract` appears in the result (top level or under `output_contract`) and is not empty/null;
- **hard** the file is strict JSON (no `NaN`/`Infinity`) and an object;
- **hard** no GitHub tokens, API keys, Bearer headers or similar credentials in any string;
- **warn** no `status`/`state` field, pages with no evidence locator, and no uncertainty field.

It prints `{"ok", "hard", "soft", "fields_checked"}` and exits non-zero on any hard item. The result itself is still written by you from what actually ran; this script only rejects a contract that would be invalid.

For revision, `edits.json` is an array of `{page, type, ...}`. `replace_text` uses `before`, `after` and preserves unrelated rich-text runs; `table_cell` adds zero-based `row`, `column`; `notes` sets `after` and optional `before`; `add_table` uses `rows`; `add_bar` uses `categories`, `series`; `chart_data` uses exact `before_categories`, `before_series` plus replacement `categories`, `series`. For multiple tables, charts or text shapes, pass the zero-based `shape_index` from `inspect`. Added visuals may provide `box` in inches and follow the same collision rule as build: the box is moved to the nearest free position when it would cover existing content, and the final box plus a warning are written into the report's `changes`. Every edit should include `evidence`. The script refuses ambiguous selectors, chart snapshots that do not match the starting file, and visuals that cannot be placed without overlapping anything (raising before anything is written). Native editing is needed for unsupported grouped or drawing objects.

Use original files as evidence, review actual exported pages, and populate the case-specific `result.json` independently. `example.json` is synthetic and only illustrates the interface.

## Files and order of work

| File | Role |
| --- | --- |
| `SKILL.md` | Workflow the agent follows: plan, build, audit, revise, record |
| `slides.py` | `inspect`, `build`, `revise`, `render` (all edits are guard-checked; errors name the slide/edit) |
| `deckcheck.py` | Reads the real `.pptx`; writes `deck-audit.json`; exit 1 on hard defects |
| `check_result.py` | Validates `result.json` against `case.json` identity and `output_contract` |
| `example.json` | Synthetic 2-slide plan showing the interface; not a formal case |

Typical order: `inspect` template → write `plan.json` → `build` → `deckcheck` (fix and rebuild until clean) → `render` and read the pages → `revise` for later changes (new file each time; keep the old one for rollback) → `check_result` on the recorded `result.json`.

## Revision edit fields

| Edit `type` | Required keys | Optional |
| --- | --- | --- |
| `replace_text` | `page`, `before`, `after` | `shape_index`, `evidence` |
| `notes` | `page`, `after` | `before`, `evidence` |
| `table_cell` | `page`, `row`, `column`, `before`, `after` | `shape_index`, `evidence` |
| `chart_data` | `page`, `before_categories`, `before_series`, `categories`, `series` | `shape_index`, `evidence` |
| `add_table` | `page`, `rows` | `box`, `evidence` |
| `add_bar` | `page`, `categories`, `series` | `box`, `evidence` |

Failures read like `edit chart_data on page 4 failed: chart source differs from the edit plan snapshot` or `edit replace_text on page 2 failed: expected exactly one matching text shape, got 2 (add shape_index from inspect)`; nothing is written when any edit fails.
