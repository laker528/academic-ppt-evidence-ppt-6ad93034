# Authoring and verification

## Tools

Use Python 3.10+ and python-pptx 1.0.2. Check the environment first with `python -c "import pptx; print(pptx.__version__)"`. If missing and installation is available, use `python -m pip install python-pptx==1.0.2`. The helper supports PPTX, and converts the main package type of a POTX template before opening it. The build keeps inputs intact and writes a separate deck. LibreOffice or the case-provided renderer is needed for PDF, and Poppler or the case-provided rasterizer for preview images. Source figures must be supplied by the case or cut from its original materials.

## Inspect and build

```sh
python /skills/weekly-skill/slide_ops.py inspect /input/template.pptx --json /app/work/template.json
python /skills/weekly-skill/slide_ops.py inspect /input/starting.pptx --json /app/work/starting.json
python /skills/weekly-skill/slide_ops.py build --base /input/template.pptx --plan /app/work/plan.json --out /app/output/talk.pptx --report /app/output/build-report.json
```

For edit mode pass the starting deck as `--base`. For new decks use `mode: "generate"`, the actual template as base, and choose each slide's `master_index` and `layout_index` from the inventory (both zero-based). The helper appends slides from those layouts and removes sample slides. If required decorations exist on sample slides only, preserve the deck and use scoped editing or explicitly replicate authorized objects. For existing decks use `mode: "edit"` and the stable `slide_id` for each requested target. Every action identifies a stable `shape_id` or a numeric placeholder index `slot`. Select from the real inventory. Omit untouched slides and actions. For reorder/insert/delete or deep nested objects outside the supported edit interface, use a targeted native authoring operation and verify actual diffs.

Every plan has `mode`, `expected_slide_count` and `slides`. For each page use `role`, `claim`, `seconds`, `notes`, `evidence` and `actions`. Role and claim may be omitted on a notes-free, formatting-only edit. Evidence entries carry `file`, `locator`, `supports`, optionally `qualification`. For generated pages supply nonempty notes and at least one real locator for each scientific claim or visual. Use case-required additional evidence fields in the exported evidence map. In edit mode leave `notes` absent to preserve existing notes. The helper appends plan evidence to authored notes when notes are supplied.

| Action | Fields and behavior |
|---|---|
| `text` | `slot` or `shape_id`, `paragraphs` (strings or objects with `text` and optional bullet `level`). Creates editable text, preserving inherited formatting and first-run styles for homogeneous paragraphs. For mixed formatting target an individual run or use exact replacement. |
| `replace_text` | `slot` or `shape_id`, `old` and `new`. Replaces exactly one match within one native run. Rejects ambiguity and matches crossing formatted runs. |
| `picture` | `path` relative to plan or absolute. Use `slot` or explicit `box_in` as `[left,top,width,height]`. Fits within the reserved box without cropping. Use `shape_id` to replace an existing picture, only when authorized and at its original object position in the stack. |
| `table` | `rows` as a rectangular list (use strings to retain printed precision), `slot` or `box_in`. Creates a native table. For independent regions set `font_pt` when specified by the template. |
| `chart` | `chart_type` is `column`, `bar` or `line`, `categories`, `series` as objects with `name` and `values`, `unit`, `slot` or `box_in`. Charts accept verified finite values; nulls indicate missing values. Add a visible source/caption in an appropriate slot. |

No supplied slot for a figure? Use inspected blank space only when permitted. Compare the callout and source figure against the render. Retain a verified source panel instead of estimating labels from pixels. Keep caption and reference text editable. Fonts come from the template by default. Use `fc-match` on Linux to log the resolved fonts and show any substitution.

## Rendering and case result

Example rendering commands on Linux, using a fresh LibreOffice profile and the actual deck:

```sh
mkdir -p /app/output/previews
libreoffice -env:UserInstallation=file:///app/work/lo-profile --headless --convert-to pdf --outdir /app/output /app/output/talk.pptx
pdfinfo /app/output/talk.pdf
pdftoppm -r 120 -png /app/output/talk.pdf /app/output/previews/slide
```

Use the exact case output paths if specified. On round two write the PDF in a fresh directory before replacing the previous export. If available, use the intended target renderer for the final pass. Compare the before/after target slides, check known font substitutions and inspect individual pages. Record for each page its status, review findings and fixes. A render failure is a runtime issue. Preserve the PPTX and record the failed command and relevant error, then try the available alternate official renderer.

The helper checks evidence metadata in a generation plan, output count, master/layout/theme parts, other slides, slide order/layout for edit mode, unrequested object changes, and requested object bounds. It records source and final file hashes plus the actual changes. Review detected differences and continue only when deliberate or corrected. Keep the plan or an equivalent version record where the contract permits. Page evidence should capture exact displayed values with qualifiers and distinguish original versus redrawn assets. Use the contract's status enum and all required fields. If paths or requested visual content are missing, resolve them before marking done. No guessed preview path or claimed review based on a file that failed to render.
