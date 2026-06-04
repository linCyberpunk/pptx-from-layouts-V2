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


DEFAULT_TEMPLATE = SKILL_DIR / "templates" / "enterprise-blue-20260530.pptx"
DEFAULT_CONFIG = SKILL_DIR / "templates" / "enterprise-blue-20260530-config.json"


def resolve(path: str | None, default: Path | None = None) -> Path | None:
    if not path:
        return default
    p = Path(os.path.expandvars(path)).expanduser()
    return p if p.is_absolute() else (Path.cwd() / p).resolve()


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
    renderer = PptxRenderer(template_path=template_path, config_path=config_path)
    renderer.render(doc, plans, output_path)

    if args.verbose:
        print("Stage 4: Quality Gate")
    pptx_report = validate_pptx(output_path)
    ok = not pptx_report.errors and not (args.strict and (pptx_report.warnings or content_report.warnings))
    return _finish(ok, output_path, content_report, pptx_report, args.json)


def _finish(ok, output_path: Path, content_report, pptx_report, as_json: bool) -> int:
    errors = list(content_report.errors)
    warnings = list(content_report.warnings)
    info = list(content_report.info)
    if pptx_report:
        errors.extend(pptx_report.errors)
        warnings.extend(pptx_report.warnings)
        info.extend(pptx_report.info)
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
