---
name: pptx-from-layouts
description: Generate, validate, visually lint, and repair editable enterprise PowerPoint reports from Markdown, JSON, Excel, images, raw materials, DeckPlan JSON, or SlideIR JSON using local PPTX template packs and deterministic rendering.
---

# PPTX From Layouts

Use this skill when the user asks to generate, beautify, validate, repair, or iterate an enterprise PPTX report. The default path is local and deterministic:

```text
Input material / Markdown / JSON / Excel / image
  -> optional DeckPlan
  -> Content Model
  -> Layout Plan
  -> optional SlideIR
  -> PPTX Renderer
  -> structural quality gate
  -> optional visual lint and repair
```

## Main Commands

Fast path from structured Markdown:

```bash
python scripts/generate.py input.md -o output.pptx --verbose
python scripts/validate.py output.pptx
```

Raw material to auditable DeckPlan:

```bash
python scripts/plan.py input.txt --out deck_plan.json --audience executive --slides 12 --mock
python scripts/generate.py input.txt -o output.pptx --llm-plan --audience executive --slides 12 --emit-deck-plan deck_plan.json
```

Render from intermediate artifacts:

```bash
python scripts/generate.py deck_plan.json -o output.pptx --from-deck-plan
python scripts/generate.py input.md -o output.pptx --emit-ir slide_ir.json --use-ir
python scripts/generate.py slide_ir.json -o output.pptx --from-ir
```

Visual lint and repair:

```bash
python scripts/visual_lint.py output.pptx --out visual_report.json --render-dir render/
python scripts/generate.py input.md -o output.pptx --use-ir --visual-lint --visual-report visual_report.json --auto-repair
python scripts/repair.py output.pptx --ir slide_ir.json --report visual_report.json --out output_fixed.pptx
```

Analyze a new template:

```bash
python scripts/analyze_template.py templates/company.pptx --out-dir templates/company_profile
```

## Inputs

Supported source formats:

- Markdown outline with optional `**Visual:**`, `[Chart]`, `[Image: path]`, Markdown tables, and `[Column N: title]` cards.
- JSON `DocumentModel`.
- JSON `DeckPlan` with `--from-deck-plan`.
- JSON `SlideIR` with `--from-ir`.
- Excel workbooks converted into tables or simple charts.
- Image files converted into image slides.

## Templates And Assets

Keep complete named style packs in `templates/`:

- `enterprise-blue-20260530`: default enterprise reporting template.
- `tech-blue-3042`: technology and architecture reports.
- `chuxin-zhiqixinpian-v1`: brand narrative and strategic reports.

Do not reintroduce `template1`. Each style pack should keep `pptx`, `config`, `profile`, `digest`, and `backgrounds`.

Background pictures belong beside their style pack as `templates/<style-name>-backgrounds/*.jpg`. Reference them from the same style config under `auto_beautify.background_images`; paths are relative to `templates/`.

Local reusable elements live in `assets/`:

- `assets/icons/` and `assets/motifs/` keep editable SVG sources.
- `assets/raster/` keeps PNG runtime assets inserted into PPTX.
- `assets/manifest.json` maps business semantics to assets.

Layout definitions live in `layouts/default/*.json`; renderer coordinates should migrate there rather than being added as new hard-coded Python layout logic.

## Safety

- Default behavior does not browse the web or download external images.
- Do not silently truncate business-critical text. If truncation is unavoidable, emit diagnostics or warnings.
- Keep user-provided images, templates, and outputs within user-requested paths.
- If LibreOffice or PDF rendering tools are unavailable, visual lint should warn and fall back to structural validation.
- LLM planning must output DeckPlan-like structure only; do not let LLM decide coordinates, font sizes, or colors.

## Quality Rules

Run `scripts/validate.py` after generation. A deck should have:

- no inherited template sections;
- no missing image/chart/table relationships;
- no meaningful text overlap;
- no text outside slide bounds;
- full-slide background pictures ignored by density and overlap checks.

