#!/usr/bin/env python3
from __future__ import annotations

import argparse
import json
import os
import sys
from dataclasses import asdict, is_dataclass
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

SCRIPT_DIR = Path(__file__).resolve().parent
SKILL_DIR = SCRIPT_DIR.parent
LIB_DIR = SKILL_DIR / "lib"
for path in (SKILL_DIR, LIB_DIR, SCRIPT_DIR):
    if str(path) not in sys.path:
        sys.path.insert(0, str(path))

from gamma_pptx import variants as gamma_variants
from gamma_pptx.cache import SlideCache, default_cache_root
from gamma_pptx.deck_plan import deck_plan_to_document, document_to_deck_plan, load_deck_plan
from gamma_pptx.html_export import export_html
from gamma_pptx.ir_builder import build_ir_deck
from gamma_pptx.layout_registry import default_layout_registry
from gamma_pptx.llm_planner import HeuristicPlanner
from gamma_pptx.markdown import load_document
from gamma_pptx.model import DocumentModel, SlideModel
from gamma_pptx.planner import plan_document
from gamma_pptx.quality import QualityReport, validate_content_model, validate_pptx
from gamma_pptx.renderer import PptxRenderer
from gamma_pptx.repair import RepairEngine
from gamma_pptx.slide_ir import load_ir_deck, save_ir_deck
from gamma_pptx.visual_lint import analyze_pngs, export_pptx_to_pngs


def _thumbnails_unavailable(_pptx_path, _out_dir):
    return [], "thumbnail module removed; install pypdfium2 + LibreOffice and restore lib/gamma_pptx/thumbnail.py to re-enable"


try:
    from gamma_pptx.thumbnail import generate_thumbnails
except ImportError:
    generate_thumbnails = _thumbnails_unavailable


DEFAULT_TEMPLATE = SKILL_DIR / "templates" / "enterprise-blue-20260530.pptx"
DEFAULT_CONFIG = SKILL_DIR / "templates" / "enterprise-blue-20260530-config.json"


def main() -> int:
    parser = argparse.ArgumentParser(description="Generate PPTX using the Gamma-like enterprise pipeline.")
    parser.add_argument("input", help="Markdown, JSON, Excel, or image input")
    parser.add_argument("--output", "-o", required=True, help="Output .pptx path")
    parser.add_argument("--template", "-t", help="Template PPTX path")
    parser.add_argument("--config", "-c", help="Template asset config path")
    parser.add_argument("--content-model", help="Write parsed content model JSON")
    parser.add_argument("--layout-plan", help="Write layout plan JSON")
    parser.add_argument("--llm-plan", action="store_true", help="Plan raw material into deck_plan.json using the local heuristic planner")
    parser.add_argument("--from-deck-plan", action="store_true", help="Treat input as deck_plan.json")
    parser.add_argument("--emit-deck-plan", help="Write deck_plan.json")
    parser.add_argument("--audience", choices=["executive", "technical", "sales", "operation", "general"], default="general")
    parser.add_argument("--slides", type=int, help="Target slide count for --llm-plan")
    parser.add_argument("--language", default="zh-CN", help="Deck language for --llm-plan")
    parser.add_argument("--emit-ir", help="Write slide_ir.json")
    parser.add_argument("--use-ir", action="store_true", help="Render through SlideIR instead of the legacy direct renderer")
    parser.add_argument("--from-ir", action="store_true", help="Treat input as slide_ir.json and render it directly")
    parser.add_argument("--visual-lint", action="store_true", help="Run optional PNG-based visual lint after structural validation")
    parser.add_argument("--visual-report", help="Write visual_report.json")
    parser.add_argument("--render-dir", help="Directory for visual lint rendered PNGs")
    parser.add_argument("--auto-repair", action="store_true", help="Attempt IR-based repair when visual lint reports issues")
    parser.add_argument("--max-repair-rounds", type=int, default=1, help="Maximum repair rounds for --auto-repair")
    parser.add_argument("--strict", action="store_true", help="Fail on warnings as well as errors")
    parser.add_argument("--validate", action="store_true", help="Compatibility flag; quality gate always runs")
    parser.add_argument("--json", action="store_true", help="Print machine-readable result")
    parser.add_argument("--verbose", "-v", action="store_true", help="Print pipeline progress")
    parser.add_argument("--regenerate-slide", metavar="SPEC", help="Rebuild the deck and report selected 1-based slides, e.g. 1,3,5-7")
    parser.add_argument("--auto-cache", action="store_true", help="Skip rendering when all slide signatures are unchanged")
    parser.add_argument("--cache-dir", help="Override cache root")
    parser.add_argument("--thumbnails", action="store_true", help="Generate PNG thumbnails when LibreOffice is available")
    parser.add_argument("--export-html", metavar="PATH", help="Export a self-contained HTML viewer. Requires thumbnails for visual preview.")
    parser.add_argument("--variant", choices=gamma_variants.available(), default="default", help="Visual style variant")
    args = parser.parse_args()

    input_path = resolve(args.input)
    output_path = resolve(args.output)
    template_path = resolve(args.template, DEFAULT_TEMPLATE)
    config_path = resolve(args.config, DEFAULT_CONFIG if DEFAULT_CONFIG.exists() else None)
    assert input_path and output_path and template_path

    if not input_path.exists():
        return fail(f"input not found: {input_path}", args.json, output_path)
    if not template_path.exists():
        return fail(f"template not found: {template_path}", args.json, output_path)

    deck_plan = None
    ir_deck = None

    if args.verbose:
        print("Stage 1: Content Planner")
    if args.from_ir:
        ir_deck = load_ir_deck(input_path)
        doc = DocumentModel(title=ir_deck.title, slides=[SlideModel(title=slide.title, source_line=slide.slide_no) for slide in ir_deck.slides])
    elif args.from_deck_plan:
        deck_plan = load_deck_plan(input_path)
        doc = deck_plan_to_document(deck_plan)
    elif args.llm_plan:
        text = input_path.read_text(encoding="utf-8-sig")
        deck_plan = HeuristicPlanner().plan(text, audience=args.audience, slides=args.slides, language=args.language)
        doc = deck_plan_to_document(deck_plan)
    else:
        doc = load_document(input_path)

    content_report = validate_content_model(doc, input_path.parent, SKILL_DIR)
    if args.content_model:
        write_json(resolve(args.content_model), doc)
    if args.emit_deck_plan and not args.from_ir:
        write_json(resolve(args.emit_deck_plan), deck_plan or document_to_deck_plan(doc, audience=args.audience, language=args.language))
    if content_report.errors or (args.strict and content_report.warnings):
        return finish(False, output_path, content_report, None, args.json)

    plans = []
    if args.verbose and not args.from_ir:
        print("Stage 2: Layout Planner")
    if not args.from_ir:
        plans = plan_document(doc)
    if args.layout_plan and not args.from_ir:
        write_json(resolve(args.layout_plan), plans)
    if (args.emit_ir or args.use_ir) and not args.from_ir:
        ir_deck = build_ir_deck(doc, plans, default_layout_registry(SKILL_DIR))
    if args.emit_ir and ir_deck:
        save_ir_deck(ir_deck, resolve(args.emit_ir))

    renderer = PptxRenderer(template_path=template_path, config_path=config_path, variant=args.variant)
    cache_root = resolve(args.cache_dir) if args.cache_dir else default_cache_root(SKILL_DIR)
    cache = SlideCache(cache_root, template_path, config_path)
    requested = parse_indices(args.regenerate_slide, len(plans)) if args.regenerate_slide else []
    changed = cache.changed_slides(doc.slides) if args.auto_cache and output_path.exists() else list(range(len(plans)))
    skipped_render = False

    if args.verbose:
        print("Stage 3: PPTX Renderer")
    if args.auto_cache and output_path.exists() and not changed and not requested:
        skipped_render = True
        if args.verbose:
            print("  auto-cache: no slide changes; existing PPTX kept")
    else:
        render_targets = requested or changed
        if requested and args.verbose:
            print(f"  requested slide rebuild: {[i + 1 for i in requested]}")
        if args.auto_cache and args.verbose and output_path.exists():
            print(f"  auto-cache: {len(changed)}/{len(plans)} slides changed; rebuilding coherent deck")
        if args.from_ir or args.use_ir:
            assert ir_deck is not None
            renderer.render_ir_deck(ir_deck, output_path)
        else:
            renderer.render(doc, plans, output_path)
        for idx, slide in enumerate(doc.slides):
            cache.write_meta(idx, slide)

    thumb_paths: list[Path] = []
    thumb_error: str | None = None
    if args.thumbnails or args.export_html:
        if args.verbose:
            print("Stage 3b: Thumbnails")
        thumb_dir = output_path.with_suffix("") / "thumbnails"
        thumb_paths, thumb_error = generate_thumbnails(output_path, thumb_dir)
        if thumb_error:
            content_report.warnings.append(thumb_error)
            if args.verbose:
                print(f"  thumbnails unavailable: {thumb_error}")
        elif args.verbose:
            print(f"  wrote {len(thumb_paths)} thumbnails to {thumb_dir}")

    html_path: Path | None = None
    if args.export_html:
        html_path = resolve(args.export_html)
        export_html(doc, thumb_paths, html_path, title=doc.title or None)
        if not thumb_paths:
            content_report.warnings.append(f"HTML exported without slide thumbnails: {html_path}")
        if args.verbose:
            print(f"Stage 3c: HTML Export -> {html_path}")

    if args.verbose:
        print("Stage 4: Quality Gate")
    pptx_report = validate_pptx(output_path)
    visual_report = None
    repair_rounds = 0
    if args.visual_lint:
        if args.verbose:
            print("Stage 5: Visual Lint")
        render_dir = resolve(args.render_dir) if args.render_dir else output_path.with_suffix("") / "visual_lint"
        images, visual_error = export_pptx_to_pngs(output_path, render_dir)
        visual_report = analyze_pngs(images)
        if visual_error:
            content_report.warnings.append(visual_error)
            if args.verbose:
                print(f"  visual lint unavailable: {visual_error}")
        if args.visual_report:
            visual_report.write(resolve(args.visual_report))

        visual_has_issues = any(slide.issues for slide in visual_report.slides)
        if args.auto_repair and visual_has_issues and ir_deck and args.max_repair_rounds > 0:
            if args.verbose:
                print("Stage 6: Auto Repair")
            engine = RepairEngine()
            ir_deck = engine.repair_ir(ir_deck, visual_report.to_json())
            renderer.render_ir_deck(ir_deck, output_path)
            repair_rounds = 1
            pptx_report = validate_pptx(output_path)
        elif args.auto_repair and not ir_deck:
            content_report.warnings.append("auto-repair skipped: no IR deck available; use --use-ir or --emit-ir")

    ok = not content_report.errors and not pptx_report.errors and not (args.strict and (content_report.warnings or pptx_report.warnings))
    extra = []
    if skipped_render:
        extra.append("render=skipped_by_cache")
    if requested:
        extra.append(f"requested_slides={[i + 1 for i in requested]}")
    if args.auto_cache:
        extra.append(f"changed_slides={[i + 1 for i in changed]}")
    if html_path:
        extra.append(f"html_export={html_path}")
    if visual_report:
        extra.append(f"visual_score={visual_report.score}")
    if repair_rounds:
        extra.append(f"repair_rounds={repair_rounds}")
    return finish(ok, output_path, content_report, pptx_report, args.json, extra)


def resolve(path: str | None, default: Path | None = None) -> Path | None:
    if not path:
        return default
    p = Path(os.path.expandvars(path)).expanduser()
    return p if p.is_absolute() else (Path.cwd() / p).resolve()


def parse_indices(raw: str | None, total: int) -> list[int]:
    if not raw:
        return []
    out: set[int] = set()
    for chunk in raw.split(","):
        chunk = chunk.strip()
        if not chunk:
            continue
        if "-" in chunk:
            try:
                lo, hi = [int(x) for x in chunk.split("-", 1)]
            except ValueError:
                continue
            for number in range(lo, hi + 1):
                if 1 <= number <= total:
                    out.add(number - 1)
        else:
            try:
                number = int(chunk)
            except ValueError:
                continue
            if 1 <= number <= total:
                out.add(number - 1)
    return sorted(out)


def write_json(path: Path | None, obj) -> None:
    if path is None:
        return
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(to_json(obj), ensure_ascii=False, indent=2), encoding="utf-8")


def to_json(obj):
    if is_dataclass(obj):
        return to_json(asdict(obj))
    if isinstance(obj, list):
        return [to_json(x) for x in obj]
    if isinstance(obj, dict):
        return {str(k): to_json(v) for k, v in obj.items()}
    if isinstance(obj, Path):
        return str(obj)
    return obj


def fail(message: str, as_json: bool, output_path: Path | None) -> int:
    report = QualityReport(errors=[message])
    return finish(False, output_path or Path(""), report, None, as_json)


def finish(ok: bool, output_path: Path, content_report: QualityReport, pptx_report: QualityReport | None, as_json: bool, extra_info: list[str] | None = None) -> int:
    errors = list(content_report.errors)
    warnings = list(content_report.warnings)
    info = list(content_report.info)
    if pptx_report:
        errors.extend(pptx_report.errors)
        warnings.extend(pptx_report.warnings)
        info.extend(pptx_report.info)
    if extra_info:
        info.extend(extra_info)
    result = {"success": ok, "output": str(output_path), "errors": errors, "warnings": warnings, "info": info}
    if as_json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        print(f"{'Generated' if ok else 'Generation failed'}: {output_path}", file=sys.stdout if ok else sys.stderr)
        for err in errors:
            print(f"ERROR: {err}", file=sys.stderr)
        for warning in warnings:
            print(f"WARNING: {warning}", file=sys.stderr)
        for item in info:
            if item.startswith(("render=", "changed_slides=", "requested_slides=", "html_export=", "visual_score=", "repair_rounds=")):
                print(f"INFO: {item}")
    return 0 if ok else 1


if __name__ == "__main__":
    raise SystemExit(main())
