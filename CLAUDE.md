# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Repository Layout

This repo is a **Hermes skill** named `pptx-from-layouts` — a Python CLI toolkit that generates editable enterprise PowerPoint decks from Markdown outlines (with planned JSON/Excel/image inputs). All code lives inside the nested `pptx-from-layouts/` subdirectory; the outer directory only wraps the skill bundle. **Always `cd pptx-from-layouts/` before running scripts.**

The skill is **template-centric**: every deck is generated against a `.pptx` template plus a JSON config that describes its theme, layout mappings, and asset paths. Three style packs ship in [templates/](pptx-from-layouts/templates/), each kept as a complete group (`*.pptx`, `*-config.json`, `*-profile.json`, `*-digest.json`, `*-backgrounds/`):

- `enterprise-blue-20260530` — **default**, for enterprise reporting.
- `tech-blue-3042` — technology and architecture reports.
- `chuxin-zhiqixinpian-v1` — brand narrative and strategic reports.

`template1.pptx` and the old `auto_beautify_layout.py`/`ingest.py`/`generate_pptx.py`/`quality_check.py` pipeline have been **removed**. Do not reintroduce them. All rendering goes through the gamma pipeline in [lib/gamma_pptx/](pptx-from-layouts/lib/gamma_pptx/).

## Common Commands

All commands assume `pptx-from-layouts/` as cwd. On Windows use `py` instead of `python` — the bare `python` command is a Windows Store placeholder and will hang or exit 49.

```bash
# Install deps (now includes pypdfium2 for thumbnail rasterization)
pip install -r requirements.txt

# Generate with default template
py scripts/generate.py outline.md -o output.pptx --verbose

# Use a different style pack
py scripts/generate.py outline.md -o output.pptx \
    --template templates/tech-blue-3042.pptx \
    --config templates/tech-blue-3042-config.json

# Visual style variants (merge override on top of template theme)
py scripts/generate.py outline.md -o out.pptx --variant minimal   # white bg, thin lines
py scripts/generate.py outline.md -o out.pptx --variant bold       # high-contrast orange

# Dump intermediate artifacts for debugging
py scripts/generate.py outline.md -o out.pptx \
    --content-model model.json --layout-plan plan.json

# Cache-aware regeneration (skip render when slide signatures unchanged)
py scripts/generate.py outline.md -o out.pptx --auto-cache

# Standalone validate
py scripts/validate.py output.pptx

# Self-tests (use PYTHON=py on Windows bash; ps1 handles Store-stub detection itself)
PYTHON=py bash scripts/hermes_self_test.sh
.\scripts\hermes_self_test.ps1

# Pytest suite (21 tests, ~4s)
py -m pytest tests/ -x
```

Note: `scripts/generate.py` is now a thin wrapper that shells out to [scripts/gamma_generate.py](pptx-from-layouts/scripts/gamma_generate.py) — they accept the same flags.

## Architecture: The Four-Stage Gamma Pipeline

[scripts/gamma_generate.py](pptx-from-layouts/scripts/gamma_generate.py) orchestrates four stages, all in-process (no sub-shelling):

```
input.md ──► load_document ──► ContentDoc
         ──► plan_document  ──► [SlidePlan, ...]
         ──► PptxRenderer.render ──► output.pptx
         ──► validate_pptx ──► QualityReport
```

| Stage | Module | Responsibility |
|---|---|---|
| 1. Content | [lib/gamma_pptx/markdown.py](pptx-from-layouts/lib/gamma_pptx/markdown.py) + [model.py](pptx-from-layouts/lib/gamma_pptx/model.py) | Parse Markdown → `ContentDoc(slides=[SlideModel])`. Each SlideModel carries `title`, `body_blocks` (text/bullets/metrics/cards/chart/table/image), explicit `visual` (or `"auto"`). |
| 2. Layout | [lib/gamma_pptx/planner.py](pptx-from-layouts/lib/gamma_pptx/planner.py) | When `visual == "auto"`, infer `layout_kind` from block composition (chart → `chart-bar`, ≥3 metrics → `kpi-dashboard`, N Column blocks → `cards-N`, etc.). Routes to a background category and selects assets. |
| 3. Render | [lib/gamma_pptx/renderer.py](pptx-from-layouts/lib/gamma_pptx/renderer.py) | Opens template, strips inherited slides/sections, then per plan calls `_render_<kind>` to draw native python-pptx text/chart/table/image. Theme dict is merged from `config['auto_beautify']['theme']` + variant overrides. |
| 4. Quality | [lib/gamma_pptx/quality.py](pptx-from-layouts/lib/gamma_pptx/quality.py) | Checks overlap, out-of-bounds, missing rels, orphan sections. Returns 0–100 score. Full-slide background pictures are excluded from density math. |

### Critical invariants for editing the renderer

- **Theme dict required keys**: `primary`, `accent`, `cyan`, `white`, `dark_text`, `muted`, `panel`, `bg`. Missing keys raise KeyError mid-render.
- **Sections must stay removed** — `_strip_inherited_sections()` exists because templates ship with default sections that confuse PowerPoint's outline view.
- **No hardcoded English decoration text** (no `FOCUS`/`PHASE`/`CURRENT`/`TARGET` chips). Output is Chinese-first by convention.
- **Variants merge, not replace**: [variants.py](pptx-from-layouts/lib/gamma_pptx/variants.py) returns partial dicts that overlay on top of the template config theme; never assume the variant supplies every key.

## Template Config Contract

A template config JSON has these sections used by the gamma pipeline (older fields like `content_type_routing` are vestigial and ignored):

1. **`brand`** — primary/secondary/accent colors + header/body fonts.
2. **`auto_beautify.theme`** — the **load-bearing** color palette consumed by the renderer (see required keys above).
3. **`auto_beautify.background_images`** — maps slide categories (`cover`/`section`/`content`/`cards`/`process`/`timeline`/`table`/`chart`/`kpi`/`action`/`risk`/`summary`/`closing`/`image`/`project`/`default`) to background image paths. Paths are resolved **relative to the config file's directory** first, then to the skill root.
4. **`layout_mappings`** — semantic name → `{layout_index, layout_name}` in the master. Kept for reference; the renderer mostly draws from scratch on a blank layout.

**Naming convention**: each style pack's `background_images` directory **must match the template stem** (e.g. `tech-blue-3042.pptx` → `tech-blue-3042-backgrounds/`). The historic `3042-backgrounds/` was renamed for consistency.

## Outline Format

Critical to get right — outlines that don't follow the structure will collapse content. The parser supports both `---` separators and bare heading-based splits (verified by `test_markdown_splits_on_headings_without_hr`). `---` is recommended for clarity:

```markdown
# Slide 1: 核心指标看板
**Visual: kpi-dashboard**

可用性：99.96%
平均响应时长：82ms
告警闭环率：97.2%

---

# Slide 2: 趋势分析
**Visual: chart-bar**

[Chart]
type: bar
categories: [一月, 二月, 三月]
- 本期: [120, 145, 168]
- 上期: [98, 132, 151]

---

# Slide 3: 多列分析
**Visual: cards-3**

[Column 1: 稳定性]
- 核心系统可用性 99.97%

[Column 2: 效率]
- 工单闭环率 92.96%

[Column 3: 风险]
- 容量水位偏高
```

`**Visual:**` is **optional** — when omitted, the planner infers visual type from block composition. Explicit `**Visual:**` always wins. Supported visual types include `hero-statement`, `kpi-dashboard`, `cards-N` (N=2..6), `comparison-2`, `data-contrast`, `process-N-phase`, `timeline-horizontal`, `chart-bar`, `chart-line`, `chart-pie`, `table`, `image-right`, `image-full`.

The integer `N` in `cards-N`/`process-N-phase`/`comparison-N` must match the number of `[Column N: ...]` blocks.

## HTML Export & Thumbnails

`--export-html out.html` produces a self-contained HTML viewer (PNG thumbnails embedded as base64). The pipeline is **PPTX → PDF (LibreOffice headless) → per-page PNG (pypdfium2)** because `soffice --convert-to png` only exports the first slide.

Two new dependencies:
- **LibreOffice** (binary) — discovered via `$SOFFICE_BIN` / `$LIBREOFFICE_BIN` env vars, then PATH (`soffice`/`libreoffice`), then common install paths (`C:\Program Files\LibreOffice\...`).
- **pypdfium2** (Python, in `requirements.txt`) — pure-Python PDFium binding, no poppler needed.

Local LibreOffice install (no admin) lives at `tools/LibreOffice/program/soffice.exe` — export `SOFFICE_BIN` to point at it if not on PATH. The `tools/` directory should remain `.gitignore`d (~700 MB).

If LibreOffice is unavailable, `--export-html` still produces HTML, but with no slide previews — the quality report includes a warning.

## Caveats / Known Issues

- **`--regenerate-slide N` currently rebuilds the whole deck** — the flag is accepted and the index list is reported, but local single-slide rewrite (`renderer.regenerate_slides`, [renderer.py:120](pptx-from-layouts/lib/gamma_pptx/renderer.py#L120)) is no longer wired into the CLI. Treat the flag as informational until restored.
- **SKILL.md claims JSON/Excel/image inputs** — only Markdown is verified end-to-end today. Confirm via `load_document` before extending tests with these inputs.
- **CLAUDE.md (this file) and SKILL.md (user-facing)** serve different audiences. Keep SKILL.md focused on what a calling agent needs; keep this file focused on internal architecture.

## Platform Notes

- **Windows**: `python` is the Store stub — use `py` or full path. Bash on Windows in this repo uses Unix-style paths (`/dev/null`, forward slashes). `scripts/hermes_self_test.sh` needs `PYTHON=py` because its Python detection doesn't filter the WindowsApps stub (the `.ps1` version does).
- **sys.path bootstrap**: `gamma_generate.py` inserts `<skill_dir>`, `<skill_dir>/lib`, `<skill_dir>/scripts` into `sys.path` so `from gamma_pptx import ...` resolves. Standalone scripts that import `gamma_pptx` must do the same — there is no `pip install -e .` setup.
- **No linter configured**. Validate changes by running the pytest suite (`py -m pytest tests/`) plus regenerating one deck with `--verbose` and a `validate.py` pass.
