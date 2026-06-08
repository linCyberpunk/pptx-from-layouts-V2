from __future__ import annotations

from copy import deepcopy
from dataclasses import dataclass, field
from typing import Any

from .deck_plan import DeckPlan
from .slide_ir import IRDeck


@dataclass
class RepairReport:
    actions: list[dict[str, Any]] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)

    def to_json(self) -> dict:
        return {"actions": self.actions, "warnings": self.warnings}


class RepairEngine:
    def __init__(self):
        self.report = RepairReport()

    def repair_deck_plan(self, plan: DeckPlan, report: dict) -> DeckPlan:
        repaired = deepcopy(plan)
        issue_codes = _issue_codes(report)
        if {"high_visual_density", "text_overflow"} & issue_codes:
            for slide in repaired.slides:
                for block in slide.blocks:
                    for card in block.cards:
                        card["bullets"] = [_compact(str(item), 80) for item in card.get("bullets", [])[:3]]
                    block.bullets = [_compact(str(item), 92) for item in block.bullets[:5]]
            self.report.actions.append({"type": "compact_text", "reason": sorted(issue_codes)})
        if "low_content_density" in issue_codes:
            for slide in repaired.slides:
                slide.constraints["increase_visual_weight"] = True
            self.report.actions.append({"type": "increase_visual_weight", "reason": "low_content_density"})
        repaired.diagnostics.append("repair_engine_applied")
        return repaired

    def repair_ir(self, ir: IRDeck, report: dict) -> IRDeck:
        repaired = deepcopy(ir)
        issue_codes = _issue_codes(report)
        if {"high_visual_density", "text_overflow"} & issue_codes:
            for slide in repaired.slides:
                for element in slide.elements:
                    if element.type in {"title", "text", "card", "metric"}:
                        element.style["font_scale"] = min(float(element.style.get("font_scale", 1.0)), 0.92)
                slide.diagnostics.append("repair: compact font scale")
            self.report.actions.append({"type": "compact_ir_text", "reason": sorted(issue_codes)})
        if "low_content_density" in issue_codes:
            for slide in repaired.slides:
                slide.diagnostics.append("repair: low density marked for visual weight")
            self.report.actions.append({"type": "mark_low_density", "reason": "low_content_density"})
        return repaired


def _issue_codes(report: dict) -> set[str]:
    codes: set[str] = set()
    for slide in report.get("slides", []):
        for issue in slide.get("issues", []):
            code = issue.get("code")
            if code:
                codes.add(str(code))
    for issue in report.get("issues", []):
        code = issue.get("code")
        if code:
            codes.add(str(code))
    return codes


def _compact(text: str, limit: int) -> str:
    text = text.strip()
    if len(text) <= limit:
        return text
    return text[: limit - 3].rstrip() + "..."

