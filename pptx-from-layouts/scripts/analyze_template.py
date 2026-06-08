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

from gamma_pptx.template_analyzer import analyze_template


def main() -> int:
    parser = argparse.ArgumentParser(description="Analyze a PPTX template and emit profile JSON files.")
    parser.add_argument("template")
    parser.add_argument("--out-dir", required=True)
    args = parser.parse_args()

    template = Path(args.template).expanduser()
    if not template.exists():
        print(f"ERROR: template not found: {template}", file=sys.stderr)
        return 1
    outputs = analyze_template(template, Path(args.out_dir).expanduser())
    print(json.dumps({key: str(path) for key, path in outputs.items()}, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

