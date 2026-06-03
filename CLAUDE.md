# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Repository Layout

This repo is a **Hermes skill** named `pptx-from-layouts` — a Python CLI toolkit that generates PowerPoint decks from Markdown outlines. All code lives inside the nested `pptx-from-layouts/` subdirectory; the outer directory only wraps the skill bundle. Always `cd pptx-from-layouts/` before running scripts.

The skill is **template-centric**: every deck is generated against a `.pptx` template plus a JSON config that describes its layouts, theme, and asset paths. The primary template is `templates/template1.pptx`; alternate enterprise templates (`enterprise-blue-20260530`, `tech-blue-3042`, `chuxin-zhiqixinpian-v1`) live alongside it with matching `-config.json` files.

## Common Commands

All commands assume `pptx-from-layouts/` as cwd. On Windows use `py` instead of `python` — the bare `python` command is a Windows Store placeholder and will exit 49.

```bash
# Install deps
pip install -r requirements.txt

# Generate a deck (auto-uses assets/template1/template1.config.json if present)
py scripts/generate.py outline.md -o output.pptx --validate

# Use a different template
py scripts/generate.py outline.md -o output.pptx \
    --template templates/enterprise-blue-20260530.pptx \
    --config templates/enterprise-blue-20260530-config.json

# Two-stage debugging: outline → layout JSON, then JSON → pptx
py scripts/generate.py outline.md --layout-only -o layout.json
py scripts/generate.py layout.json -o output.pptx --from-layout

# Quality check only (no generation)
py scripts/quality_check.py output.pptx --template templates/template1.pptx

# Edit an existing deck in place (text replace, slide reorder, etc.)
py scripts/edit.py deck.pptx --replace "old=new"

# Re-extract template assets after replacing template1.pptx
py scripts/extract_template_assets.py \
    --template templates/template1.pptx \
    --output assets/template1 --force

# Self-test
./scripts/hermes_self_test.sh        # Linux
./scripts/hermes_self_test.ps1       # Windows
```

There is no test suite or linter configured. Validation of changes is done by regenerating a deck and inspecting the quality_check report.

## Architecture: The Three-Stage Pipeline

[scripts/generate.py](pptx-from-layouts/scripts/generate.py) is a thin orchestrator that shells out to three stages. Understanding this flow is essential before editing any rendering logic:

```
outline.md ──► ingest.py ──► layout_plan.json ──► generate_pptx.py ──► output.pptx ──► quality_check.py
```

**Stage 1 — [scripts/ingest.py](pptx-from-layouts/scripts/ingest.py)**: Parses Markdown using a state machine. Each slide is delimited by `# Slide N:` headers + `---` separators, with `**Visual: cards-3**` declaring the visual type. The parser normalizes visual type aliases (`normalize_visual_type`), infers `content_type` (`framework_3col`, `comparison`, `hero`, etc.), then uses the config's `content_type_routing` to assign a `layout_index`. Output is `layout_plan.json`.

**Stage 2 — [scripts/generate_pptx.py](pptx-from-layouts/scripts/generate_pptx.py)**: Opens the template `.pptx` and walks each slide. The critical fork is at line ~5291: `should_auto_beautify(slide_data, placeholders, template_config)` decides whether to fill the template's native placeholders OR to invoke the auto-beautify engine. Native rendering also runs through `content_fitter`/`content_splitter` which auto-shrink text and split overflowing slides into continuation pages (`--split-overflow`, on by default).

**Stage 3 — [scripts/quality_check.py](pptx-from-layouts/scripts/quality_check.py)**: Loads the produced PPTX, checks text overflow vs. shape bounds, content density (shape area / slide area), layout-variety repetition, and emits a 0-100 Core Quality score. Note: density calculation **sums overlapping shape areas**, so reports of 150–270% density are normal for auto-beautified slides with layered backgrounds + cards and are not a real defect.

## The Auto-Beautify Engine ([lib/auto_beautify_layout.py](pptx-from-layouts/lib/auto_beautify_layout.py))

This is where most visual quality work happens. It's a fallback renderer that ignores the template's placeholders entirely and draws everything from scratch using shapes + textboxes from `python-pptx`. Two entry points:

- `should_auto_beautify()` (line ~1081): returns True when `content_type` matches one of the framework/comparison/cards/timeline set, OR when the resolved layout has no body placeholder.
- `render_auto_beautify()` (line ~1109): dispatches by `visual_type` / `content_type` to `_render_cover` / `_render_hero` / `_render_cards` / `_render_process` / `_render_comparison` / `_render_kpi_dashboard` / `_render_timeline` / `_render_table` / `_render_content`.

**Dark/light mode is determined per-slide by `_image_is_dark()`** — it samples a 32×32 grayscale downscale of the background image. If mean luminance < 128, `theme["_mode"] = "dark"` and text uses `theme["white"]`; otherwise `theme["dark_text"]`. This is the load-bearing mechanism that prevents black-text-on-dark-background failures. When adding new background images or theme keys, make sure both modes still produce readable text.

When editing this file, watch for:
- Hardcoded English decorations (e.g. status chips like `FOCUS`/`PHASE`/`CURRENT`/`TARGET`) — the current direction is to remove these, since the user produces Chinese decks.
- Theme dict access — required keys are `primary`, `accent`, `cyan`, `white`, `dark_text`, `muted`, `panel`, `panel_2`, `bg`, `bg_2`. Missing keys in a config will KeyError at render time.

## Template Config Contract ([schemas/template_config.py](pptx-from-layouts/schemas/template_config.py))

A template config JSON has four critical sections:

1. **`brand`** — primary/secondary/accent colors + header/body fonts. Used by the native renderer.
2. **`layout_mappings`** — semantic name (`title_cover`, `two_column`, `comparison`, etc.) → `{layout_index, layout_name}` in the template's master.
3. **`content_type_routing`** — content kind from outline (`framework_3col`, `comparison`, `timeline`, ...) → semantic layout name above. Note: when auto-beautify takes over, this routing is largely cosmetic since the engine ignores placeholders, but it still determines which layout's geometry is selected.
4. **`auto_beautify`** — the actually-load-bearing config for visual output:
   - `enabled: true` is required for the engine to run at all.
   - `theme` provides the color palette consumed by `_theme()`.
   - `background_images` maps slide categories (`cover`/`section`/`content`/`cards`/`process`/`timeline`/`table`/`default`) to image paths.
   - Paths can be relative to the config file OR to the skill root. `_resolve_bg_path()` tries both.

Path resolution rules used by `generate.py`:
- If `--template` is not given, `generate.py` reads `template_path` from the config (resolved relative to the config's directory), OR falls back to `<config_stem_without_-config>.pptx` next to the config, OR finally to `templates/template1.pptx`.

## Outline Format ([rules/outline-format.md](pptx-from-layouts/rules/outline-format.md))

Critical to get right — outlines that don't follow the exact format will collapse all content into one slide. Required structure:

```markdown
# Slide 1: 标题
**Visual: hero-statement**

正文段落或要点。
---

# Slide 2: 多列页
**Visual: cards-3**

[Column 1: 子标题]
- 要点 1
- 要点 2

[Column 2: 子标题]
- 要点 1
---
```

The `---` separator finalizes each slide. `[Column N: title]` blocks define column data for multi-column visual types. Tables use standard Markdown table syntax under `**Visual: table**`.

## Visual Type Conventions ([rules/visual-types.md](pptx-from-layouts/rules/visual-types.md))

Decision order when picking a visual type for a slide:
1. Sequence/phases → `process-N-phase`
2. Side-by-side comparison → `comparison-N`
3. Parallel modules → `cards-N`
4. Number tension → `data-contrast`
5. One headline statement → `hero-statement`
6. Tabular data → `table`
7. KPI rollup → `kpi-dashboard` or `metric-cards`
8. Default fallback → `bullets`

The integer `N` in `cards-N`/`process-N-phase`/`comparison-N` must match the number of `[Column N: ...]` blocks; mismatch produces a validation error in `quality_check.py`.

## Platform Notes

- **Windows**: `python` is the Store stub — use `py` or full path to Python. Bash on Windows in this repo uses Unix paths (`/dev/null`, forward slashes).
- **PYTHONPATH**: `generate.py` injects `skill_dir`, `skill_dir/lib`, `skill_dir/schemas`, `skill_dir/scripts` into PYTHONPATH before invoking sub-scripts. Standalone invocations of `ingest.py` / `generate_pptx.py` need the same setup or will fail to import `schemas.template_config` / `lib.auto_beautify_layout`.
- **template1.pptx is ~84MB** (over GitHub's 50MB recommendation). Pushes will warn but succeed; LFS migration is not currently set up.
