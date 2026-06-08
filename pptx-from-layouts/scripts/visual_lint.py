#!/usr/bin/env python3
from __future__ import annotations

import argparse
import json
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

from gamma_pptx.visual_lint import analyze_pngs, export_pptx_to_pngs


def main() -> int:
    parser = argparse.ArgumentParser(description="Run visual lint on a PPTX by rendering slides to PNG when possible.")
    parser.add_argument("pptx")
    parser.add_argument("--out", help="Write visual_report.json")
    parser.add_argument("--render-dir", help="Directory for rendered PNGs")
    args = parser.parse_args()

    pptx = Path(args.pptx).expanduser()
    if not pptx.exists():
        print(json.dumps({"ok": False, "score": 0, "warnings": [], "errors": [f"PPTX not found: {pptx}"]}, ensure_ascii=False, indent=2))
        return 1
    render_dir = Path(args.render_dir).expanduser() if args.render_dir else pptx.with_suffix("") / "visual_lint"
    images, error = export_pptx_to_pngs(pptx, render_dir)
    report = analyze_pngs(images)
    if error:
        report.warnings.append(error)
    if args.out:
        report.write(Path(args.out).expanduser())
    print(json.dumps(report.to_json(), ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

