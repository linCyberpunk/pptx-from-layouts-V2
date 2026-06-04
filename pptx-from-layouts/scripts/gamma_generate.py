#!/usr/bin/env python3
"""Gamma-like, PowerPoint-native PPTX generation entrypoint."""

from __future__ import annotations

import argparse
import json
import os
import sys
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

from gamma_pptx.markdown import load_document
from gamma_pptx.planner import plan_document
from gamma_pptx.quality import validate_content_model, validate_pptx
from gamma_pptx.renderer import PptxRenderer
from gamma_pptx.cache import SlideCache, default_cache_root
from gamma_pptx.thumbnail import generate_thumbnails
from gamma_pptx.html_export import export_html
from gamma_pptx import variants as gamma_variants


DEFAULT_TEMPLATE = SKILL_DIR / "templates" / "enterprise-blue-20260530.pptx"
DEFAULT_CONFIG = SKILL_DIR / "templates" / "enterprise-blue-20260530-config.json"


def resolve(path: str | None, default: Path | None = None) -> Path | None:
    if not path:
        return default
    p = Path(os.path.expandvars(path)).expanduser()
    return p if p.is_absolute() else (Path.cwd() / p).resolve()


def _parse_indices(raw: str | None, total: int) -> list[int]:
    """Parse '1,3,5-7' into 0-based indices, clamped to [0, total)."""
    if not raw:
        return []
    out: set[int] = set()
    for chunk in raw.split(","):
        chunk = chunk.strip()
        if not chunk:
            continue
        if "-" in chunk:
            a, b = chunk.split("-", 1)
            try:
                lo, hi = int(a), int(b)
            except ValueError:
                continue
            for n in range(lo, hi + 1):
                if 1 <= n <= total:
                    out.add(n - 1)
        else:
            try:
                n = int(chunk)
            except ValueError:
                continue
            if 1 <= n <= total:
                out.add(n - 1)
    return sorted(out)


def main() -> int:
    parser = argparse.ArgumentParser(description="Generate PPTX using the Gamma-like enterprise pipeline.")
    parser.add_argument("input", help="Markdown or JSON content input")
    parser.add_argument("--output", "-o", required=True, help="Output .pptx path")
    parser.add_argument("--template", "-t", help="Template PPTX path")
    parser.add_argument("--config", "-c", help="Template asset config path")
    parser.add_argument("--content-model", help="Write parsed content model JSON")
    parser.add_argument("--layout-plan", help="Write Gamma-like layout plan JSON")
    parser.add_argument("--strict", action="store_true", help="Fail on content diagnostics and quality warnings")
    parser.add_argument("--json", action="store_true", help="Print machine-readable result")
    parser.add_argument("--verbose", "-v", action="store_true", help="Print pipeline progress")
    parser.add_argument(
        "--regenerate-slide",
        metavar="SPEC",
        help="Regenerate only listed slides (1-based, comma+range, e.g. '3' or '1,3,5-7'). "
             "Other slides are kept from the existing --output pptx. If output doesn't exist, full render runs.",
    )
    parser.add_argument(
        "--auto-cache",
        action="store_true",
        help="Auto-detect changed slides via content-hash cache and regenerate only those.",
    )
    parser.add_argument(
        "--thumbnails",
        action="store_true",
        help="Generate per-slide PNG thumbnails next to the output (requires soffice/libreoffice).",
    )
    parser.add_argument(
        "--cache-dir",
        help="Override cache root (default: $GAMMA_CACHE_DIR or <skill>/.cache/gamma)",
    )
    parser.add_argument(
        "--export-html",
        metavar="PATH",
        help="Export a self-contained HTML viewer (thumbnails embedded as base64). Implies --thumbnails.",
    )
    parser.add_argument(
        "--variant",
        choices=gamma_variants.available(),
        default="default",
        help="Visual style variant. default=template-native, minimal=white+thin, bold=high-contrast.",
    )
    args = parser.parse_args()

    input_path = resolve(args.input)
    output_path = resolve(args.output)
    template_path = resolve(args.template, DEFAULT_TEMPLATE)
    config_path = resolve(args.config, DEFAULT_CONFIG if DEFAULT_CONFIG.exists() else None)
    assert input_path is not None and output_path is not None and template_path is not None

    if not input_path.exists():
        print(f"Error: input not found: {input_path}", file=sys.stderr)
        return 1
    if not template_path.exists():
        print(f"Error: template not found: {template_path}", file=sys.stderr)
        return 1

    if args.verbose:
        print("Stage 1: Content Planner")
    doc = load_document(input_path)
    content_report = validate_content_model(doc, input_path.parent, SKILL_DIR)
    if args.content_model:
        Path(args.content_model).write_text(
            json.dumps(doc, default=lambda o: getattr(o, "__dict__", str(o)), ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
    if content_report.errors or (args.strict and content_report.warnings):
        return _finish(False, output_path, content_report, None, args.json)

    if args.verbose:
        print("Stage 2: Layout Planner")
    plans = plan_document(doc)
    if args.layout_plan:
        Path(args.layout_plan).write_text(
            json.dumps([p.__dict__ | {"slide": p.slide.__dict__} for p in plans], default=str, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )

    if args.verbose:
        print("Stage 3: PPTX Renderer")
    renderer = PptxRenderer(template_path=template_path, config_path=config_path, variant=args.variant)

    cache_root = resolve(args.cache_dir) if args.cache_dir else default_cache_root(SKILL_DIR)
    cache = SlideCache(root=cache_root, template_path=template_path, config_path=config_path)

    regen_indices: list[int] = []
    if args.regenerate_slide:
        regen_indices = _parse_indices(args.regenerate_slide, len(plans))
        if not regen_indices:
            print(f"Warning: --regenerate-slide '{args.regenerate_slide}' did not match any slide (total={len(plans)})", file=sys.stderr)
    elif args.auto_cache and output_path.exists():
        regen_indices = cache.changed_slides(doc.slides)
        if args.verbose:
            print(f"  auto-cache: {len(regen_indices)}/{len(plans)} slides need regeneration")

    if regen_indices and output_path.exists():
        replaced = renderer.regenerate_slides(doc, plans, output_path, output_path, regen_indices)
        if args.verbose:
            human = ", ".join(str(i + 1) for i in replaced) or "(none)"
            print(f"  regenerated slides: {human}")
    else:
        renderer.render(doc, plans, output_path)
        if args.verbose and (args.regenerate_slide or args.auto_cache):
            print("  full render (no prior output to patch)")

    for i, s in enumerate(doc.slides):
        cache.write_meta(i, s)

    thumb_paths: list[Path] = []
    thumb_error: str | None = None
    if args.thumbnails or args.export_html:
        if args.verbose:
            print("Stage 3b: Thumbnails")
        thumb_dir = output_path.with_suffix("") / "thumbnails"
        thumb_paths, thumb_error = generate_thumbnails(output_path, thumb_dir)
        if args.verbose:
            if thumb_error:
                print(f"  thumbnails skipped: {thumb_error}")
            else:
                print(f"  wrote {len(thumb_paths)} thumbnails to {thumb_dir}")

    html_path: Path | None = None
    if args.export_html:
        if args.verbose:
            print("Stage 3c: HTML Export")
        html_path = resolve(args.export_html)
        export_html(doc, thumb_paths, html_path, title=doc.title or doc.slides[0].title if doc.slides else None)
        if args.verbose:
            print(f"  wrote HTML viewer: {html_path}")

    if args.verbose:
        print("Stage 4: Quality Gate")
    pptx_report = validate_pptx(output_path)
    ok = not pptx_report.errors and not (args.strict and (pptx_report.warnings or content_report.warnings))
    extra_info = []
    if regen_indices:
        extra_info.append(f"regenerated_slides={[i+1 for i in regen_indices]}")
    if args.thumbnails:
        extra_info.append(f"thumbnails={len(thumb_paths)}")
        if thumb_error:
            extra_info.append(f"thumbnail_error={thumb_error}")
    if html_path:
        extra_info.append(f"html_export={html_path}")
    return _finish(ok, output_path, content_report, pptx_report, args.json, extra_info)


def _finish(ok, output_path: Path, content_report, pptx_report, as_json: bool, extra_info: list[str] | None = None) -> int:
    errors = list(content_report.errors)
    warnings = list(content_report.warnings)
    info = list(content_report.info)
    if pptx_report:
        errors.extend(pptx_report.errors)
        warnings.extend(pptx_report.warnings)
        info.extend(pptx_report.info)
    if extra_info:
        info.extend(extra_info)
    result = {
        "success": ok,
        "output": str(output_path),
        "errors": errors,
        "warnings": warnings,
        "info": info,
    }
    if as_json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        if ok:
            print(f"Generated: {output_path}")
        else:
            print(f"Generation failed: {output_path}", file=sys.stderr)
        for e in errors:
            print(f"ERROR: {e}", file=sys.stderr)
        for w in warnings:
            print(f"WARNING: {w}", file=sys.stderr)
    return 0 if ok else 1


if __name__ == "__main__":
    raise SystemExit(main())
