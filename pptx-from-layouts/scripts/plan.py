#!/usr/bin/env python3
from __future__ import annotations

import argparse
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

from gamma_pptx.deck_plan import save_deck_plan
from gamma_pptx.llm_planner import HeuristicPlanner


def main() -> int:
    parser = argparse.ArgumentParser(description="Create a deck_plan.json from raw material or markdown.")
    parser.add_argument("input", help="Input text or markdown file")
    parser.add_argument("--out", required=True, help="Output deck_plan.json")
    parser.add_argument("--audience", choices=["executive", "technical", "sales", "operation", "general"], default="general")
    parser.add_argument("--slides", type=int, help="Target slide count")
    parser.add_argument("--language", default="zh-CN")
    parser.add_argument("--mock", action="store_true", help="Compatibility flag; heuristic planner is always local and no-network")
    args = parser.parse_args()

    input_path = Path(args.input).expanduser()
    if not input_path.exists():
        print(f"ERROR: input not found: {input_path}", file=sys.stderr)
        return 1
    text = input_path.read_text(encoding="utf-8-sig")
    plan = HeuristicPlanner().plan(text, audience=args.audience, slides=args.slides, language=args.language)
    out = Path(args.out).expanduser()
    save_deck_plan(plan, out)
    print(f"DeckPlan written: {out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

