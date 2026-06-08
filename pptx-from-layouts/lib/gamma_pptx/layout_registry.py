from __future__ import annotations

import json
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from .slide_ir import Rect


@dataclass
class LayoutDefinition:
    layout_id: str
    kind: str
    description: str = ""
    page_size: dict[str, float] = field(default_factory=lambda: {"w": 13.333, "h": 7.5})
    safe_margin: dict[str, float] = field(default_factory=dict)
    slots: dict[str, Rect] = field(default_factory=dict)
    rules: dict[str, Any] = field(default_factory=dict)
    intents: list[str] = field(default_factory=list)


class LayoutRegistry:
    def __init__(self, layouts: dict[str, LayoutDefinition] | None = None):
        self.layouts = layouts or {}

    @classmethod
    def from_dirs(cls, dirs: list[Path]) -> "LayoutRegistry":
        registry = cls()
        for directory in dirs:
            if not directory.exists():
                continue
            for path in sorted(directory.glob("*.json")):
                registry.add(load_layout_definition(path))
        return registry

    def add(self, definition: LayoutDefinition) -> None:
        self.layouts[definition.layout_id] = definition

    def get(self, layout_id: str) -> LayoutDefinition:
        if layout_id not in self.layouts:
            raise KeyError(f"unknown layout_id: {layout_id}")
        return self.layouts[layout_id]

    def choose(self, *, intent: str, content_stats: dict, template_profile: dict | None = None) -> LayoutDefinition:
        intent = (intent or "").lower()
        for layout in self.layouts.values():
            if intent in layout.intents:
                return layout
        kind = _kind_from_intent(intent, content_stats)
        candidates = [layout for layout in self.layouts.values() if layout.kind == kind]
        if candidates:
            return _best_by_capacity(candidates, content_stats)
        fallback_id = "content_basic" if "content_basic" in self.layouts else next(iter(self.layouts))
        return self.layouts[fallback_id]


def default_layout_registry(project_root: Path | None = None) -> LayoutRegistry:
    root = project_root or Path(__file__).resolve().parents[2]
    return LayoutRegistry.from_dirs([root / "layouts" / "default"])


def load_layout_definition(path: Path) -> LayoutDefinition:
    data = json.loads(path.read_text(encoding="utf-8-sig"))
    slots = {name: Rect(**value) for name, value in data.get("slots", {}).items()}
    return LayoutDefinition(
        layout_id=str(data["layout_id"]),
        kind=str(data.get("kind", data["layout_id"])),
        description=str(data.get("description", "")),
        page_size=dict(data.get("page_size", {"w": 13.333, "h": 7.5})),
        safe_margin=dict(data.get("safe_margin", {})),
        slots=slots,
        rules=dict(data.get("rules", {})),
        intents=list(data.get("intents", [])),
    )


def _kind_from_intent(intent: str, stats: dict) -> str:
    if intent in {"cover", "section", "closing"}:
        return "hero"
    if intent in {"metrics_dashboard"}:
        return "metrics"
    if intent in {"data_chart"}:
        return "chart"
    if intent in {"table_report"}:
        return "table"
    if intent in {"architecture"}:
        return "image"
    if intent in {"process_flow", "root_cause"}:
        return "process"
    if intent in {"timeline", "roadmap"}:
        return "timeline"
    if intent in {"comparison"}:
        return "comparison"
    if intent in {"risk_matrix", "problem_analysis"}:
        return "cards"
    if stats.get("metrics", 0) >= 3:
        return "metrics"
    if stats.get("cards", 0) > 0:
        return "cards"
    return "content"


def _best_by_capacity(candidates: list[LayoutDefinition], stats: dict) -> LayoutDefinition:
    cards = int(stats.get("cards", 0))
    metrics = int(stats.get("metrics", 0))
    target = max(cards, metrics)
    if target <= 0:
        return candidates[0]
    ranked = sorted(candidates, key=lambda layout: abs(int(layout.rules.get("max_cards", layout.rules.get("max_metrics", target))) - target))
    return ranked[0]

