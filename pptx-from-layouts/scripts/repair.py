#!/usr/bin/env python3
from __future__ import annotations

import argparse
import json
import shutil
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

from gamma_pptx.renderer import PptxRenderer
from gamma_pptx.repair import RepairEngine
from gamma_pptx.slide_ir import load_ir_deck, save_ir_deck


DEFAULT_TEMPLATE = SKILL_DIR / "templates" / "enterprise-blue-20260530.pptx"
DEFAULT_CONFIG = SKILL_DIR / "templates" / "enterprise-blue-20260530-config.json"


def main() -> int:
    parser = argparse.ArgumentParser(description="Repair a generated PPTX using IR and a lint report when available.")
    parser.add_argument("pptx")
    parser.add_argument("--ir", help="slide_ir.json")
    parser.add_argument("--report", required=True, help="visual_report.json or compatible report")
    parser.add_argument("--out", required=True, help="Output repaired PPTX")
    parser.add_argument("--template", default=str(DEFAULT_TEMPLATE))
    parser.add_argument("--config", default=str(DEFAULT_CONFIG))
    parser.add_argument("--emit-ir", help="Write repaired IR")
    parser.add_argument("--repair-report", help="Write repair_report.json")
    args = parser.parse_args()

    report = json.loads(Path(args.report).read_text(encoding="utf-8-sig"))
    engine = RepairEngine()
    out = Path(args.out).expanduser()
    if args.ir:
        ir = load_ir_deck(Path(args.ir).expanduser())
        repaired = engine.repair_ir(ir, report)
        if args.emit_ir:
            save_ir_deck(repaired, Path(args.emit_ir).expanduser())
        PptxRenderer(Path(args.template), Path(args.config)).render_ir_deck(repaired, out)
    else:
        shutil.copyfile(Path(args.pptx).expanduser(), out)
        engine.report.warnings.append("No IR provided; copied PPTX without geometric repair.")
    if args.repair_report:
        Path(args.repair_report).expanduser().write_text(json.dumps(engine.report.to_json(), ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({"ok": True, "output": str(out), "repair": engine.report.to_json()}, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

