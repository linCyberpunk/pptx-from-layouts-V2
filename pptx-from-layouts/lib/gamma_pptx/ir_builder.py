from __future__ import annotations

from dataclasses import asdict
from typing import Any

from .layout_registry import LayoutDefinition, LayoutRegistry
from .model import ContentBlock, DocumentModel, SlidePlan
from .slide_ir import IRDeck, IRElement, IRSlide, Rect


def build_ir_deck(doc: DocumentModel, plans: list[SlidePlan], registry: LayoutRegistry, template_profile: dict | None = None) -> IRDeck:
    ir = IRDeck(title=doc.title or (doc.slides[0].title if doc.slides else "Enterprise Report"))
    for index, plan in enumerate(plans, start=1):
        stats = _content_stats(plan.slide.blocks)
        layout = registry.choose(intent=_intent_from_plan(plan), content_stats=stats, template_profile=template_profile)
        slide_ir = IRSlide(slide_no=index, title=plan.slide.title, layout_id=layout.layout_id, background_kind=plan.background_kind, notes=list(plan.slide.notes))
        _add_title(slide_ir, layout, plan)
        _add_blocks(slide_ir, layout, plan)
        ir.slides.append(slide_ir)
    return ir


def _add_title(slide_ir: IRSlide, layout: LayoutDefinition, plan: SlidePlan) -> None:
    rect = _slot(layout, "title")
    slide_ir.elements.append(IRElement(id=f"s{slide_ir.slide_no}_title", type="title", slot="title", rect=rect, text=plan.slide.title, style={"font_size": layout.rules.get("title_font_size", 22)}))
    if plan.slide.subtitle and "subtitle" in layout.slots:
        slide_ir.elements.append(IRElement(id=f"s{slide_ir.slide_no}_subtitle", type="subtitle", slot="subtitle", rect=_slot(layout, "subtitle"), text=plan.slide.subtitle, style={"font_size": 12}))


def _add_blocks(slide_ir: IRSlide, layout: LayoutDefinition, plan: SlidePlan) -> None:
    cards = []
    metrics = []
    bullets: list[str] = []
    text = ""
    for block in plan.slide.blocks:
        cards.extend(block.cards)
        metrics.extend(block.metrics)
        bullets.extend(block.bullets)
        if block.text and not text:
            text = block.text
        if block.chart:
            slide_ir.elements.append(IRElement(id=f"s{slide_ir.slide_no}_chart", type="chart", slot="chart", rect=_slot(layout, "chart"), data=asdict(block.chart)))
        if block.table:
            slide_ir.elements.append(IRElement(id=f"s{slide_ir.slide_no}_table", type="table", slot="table", rect=_slot(layout, "table"), data=asdict(block.table)))
        if block.image:
            slide_ir.elements.append(IRElement(id=f"s{slide_ir.slide_no}_image", type="image", slot="image", rect=_slot(layout, "image"), data=asdict(block.image)))

    if metrics:
        for idx, metric in enumerate(metrics[: int(layout.rules.get("max_metrics", 6))], start=1):
            slot = f"metric_{idx}"
            slide_ir.elements.append(IRElement(id=f"s{slide_ir.slide_no}_{slot}", type="metric", slot=slot, rect=_slot(layout, slot), data=asdict(metric)))
        if len(metrics) > int(layout.rules.get("max_metrics", 6)):
            slide_ir.diagnostics.append(f"metrics overflow: {len(metrics)} items")
        return

    if cards:
        for idx, card in enumerate(cards[: int(layout.rules.get("max_cards", 6))], start=1):
            slot = f"card_{idx}"
            slide_ir.elements.append(IRElement(id=f"s{slide_ir.slide_no}_{slot}", type="card", slot=slot, rect=_slot(layout, slot), data=asdict(card)))
        if len(cards) > int(layout.rules.get("max_cards", 6)):
            slide_ir.diagnostics.append(f"cards overflow: {len(cards)} items")
        return

    if text or bullets:
        slide_ir.elements.append(IRElement(id=f"s{slide_ir.slide_no}_body", type="text", slot="body", rect=_slot(layout, "body"), text=text, data={"bullets": bullets}, style={"font_size": layout.rules.get("body_font_size", 12)}))


def _slot(layout: LayoutDefinition, name: str) -> Rect:
    if name in layout.slots:
        return layout.slots[name]
    return layout.slots.get("body") or layout.slots.get("content") or Rect(0.75, 1.55, 11.8, 5.2)


def _intent_from_plan(plan: SlidePlan) -> str:
    visual = (plan.visual or "").lower()
    if plan.layout_kind == "hero":
        return "cover" if "closing" not in visual else "closing"
    if plan.layout_kind == "metrics":
        return "metrics_dashboard"
    if plan.layout_kind == "chart":
        return "data_chart"
    if plan.layout_kind == "table":
        return "table_report"
    if plan.layout_kind == "image":
        return "architecture"
    if plan.layout_kind == "process":
        return "process_flow"
    if plan.layout_kind == "timeline":
        return "roadmap"
    if plan.layout_kind in {"comparison", "contrast"}:
        return "comparison"
    if plan.background_kind == "risk":
        return "risk_matrix"
    return "key_points"


def _content_stats(blocks: list[ContentBlock]) -> dict[str, Any]:
    return {
        "cards": sum(len(block.cards) for block in blocks),
        "metrics": sum(len(block.metrics) for block in blocks),
        "charts": sum(1 for block in blocks if block.chart),
        "tables": sum(1 for block in blocks if block.table),
        "images": sum(1 for block in blocks if block.image),
        "bullets": sum(len(block.bullets) for block in blocks),
    }

