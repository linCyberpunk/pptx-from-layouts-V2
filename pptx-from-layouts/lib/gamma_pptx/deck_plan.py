from __future__ import annotations

import json
from dataclasses import asdict, dataclass, field, is_dataclass
from pathlib import Path
from typing import Any, Literal

from .model import Card, ChartSpec, ContentBlock, DocumentModel, ImageSpec, Metric, SlideModel, TableSpec


Audience = Literal["executive", "technical", "sales", "operation", "general"]
SlideIntent = Literal[
    "cover",
    "agenda",
    "section",
    "executive_summary",
    "key_points",
    "metrics_dashboard",
    "problem_analysis",
    "root_cause",
    "risk_matrix",
    "timeline",
    "roadmap",
    "architecture",
    "process_flow",
    "comparison",
    "data_chart",
    "table_report",
    "resource_request",
    "conclusion",
    "closing",
]


@dataclass
class DeckBlock:
    kind: str
    title: str = ""
    text: str = ""
    bullets: list[str] = field(default_factory=list)
    metrics: list[dict[str, Any]] = field(default_factory=list)
    cards: list[dict[str, Any]] = field(default_factory=list)
    chart: dict[str, Any] | None = None
    table: dict[str, Any] | None = None
    image: dict[str, Any] | None = None


@dataclass
class DeckSlide:
    intent: SlideIntent
    title: str
    key_message: str = ""
    subtitle: str = ""
    blocks: list[DeckBlock] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)
    constraints: dict[str, Any] = field(default_factory=dict)


@dataclass
class DeckPlan:
    title: str
    audience: Audience = "general"
    tone: str = "enterprise"
    language: str = "zh-CN"
    slides: list[DeckSlide] = field(default_factory=list)
    diagnostics: list[str] = field(default_factory=list)


INTENT_TO_VISUAL: dict[str, str] = {
    "cover": "hero-statement",
    "agenda": "cards-4",
    "section": "hero-statement",
    "executive_summary": "cards-4",
    "key_points": "cards-4",
    "metrics_dashboard": "kpi-dashboard",
    "problem_analysis": "cards-4",
    "root_cause": "process-4-phase",
    "risk_matrix": "cards-4",
    "timeline": "timeline-horizontal",
    "roadmap": "timeline-horizontal",
    "architecture": "image-right",
    "process_flow": "process-4-phase",
    "comparison": "data-contrast",
    "data_chart": "chart-bar",
    "table_report": "table",
    "resource_request": "cards-3",
    "conclusion": "hero-statement",
    "closing": "closing",
}


def deck_plan_to_document(plan: DeckPlan) -> DocumentModel:
    doc = DocumentModel(title=plan.title, diagnostics=list(plan.diagnostics))
    for index, deck_slide in enumerate(plan.slides, start=1):
        slide = SlideModel(
            title=deck_slide.title,
            visual=INTENT_TO_VISUAL.get(deck_slide.intent, "content"),
            subtitle=deck_slide.subtitle,
            notes=list(deck_slide.notes),
            source_line=index,
        )
        if deck_slide.key_message:
            slide.blocks.append(ContentBlock(type="text", text=deck_slide.key_message))
        for block in deck_slide.blocks:
            slide.blocks.extend(_deck_block_to_content_blocks(block))
        if not slide.blocks:
            slide.blocks.append(ContentBlock(type="text", text=deck_slide.key_message or deck_slide.subtitle))
        doc.slides.append(slide)
    return doc


def document_to_deck_plan(doc: DocumentModel, *, audience: Audience = "general", language: str = "zh-CN") -> DeckPlan:
    plan = DeckPlan(title=doc.title or _title_from_doc(doc), audience=audience, language=language)
    for index, slide in enumerate(doc.slides):
        intent = _intent_from_visual(slide.visual, index, len(doc.slides))
        deck_slide = DeckSlide(intent=intent, title=slide.title, subtitle=slide.subtitle, notes=list(slide.notes))
        for block in slide.blocks:
            deck_slide.blocks.append(_content_block_to_deck_block(block))
        plan.slides.append(deck_slide)
    plan.diagnostics.extend(doc.diagnostics)
    return plan


def load_deck_plan(path: Path) -> DeckPlan:
    return deck_plan_from_dict(json.loads(path.read_text(encoding="utf-8-sig")))


def save_deck_plan(plan: DeckPlan, path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(to_json(plan), ensure_ascii=False, indent=2), encoding="utf-8")


def deck_plan_from_dict(data: dict[str, Any]) -> DeckPlan:
    slides = []
    for raw_slide in data.get("slides", []):
        blocks = [DeckBlock(**raw_block) for raw_block in raw_slide.get("blocks", [])]
        slide_data = {k: v for k, v in raw_slide.items() if k != "blocks"}
        slides.append(DeckSlide(blocks=blocks, **slide_data))
    plan_data = {k: v for k, v in data.items() if k != "slides"}
    return DeckPlan(slides=slides, **plan_data)


def to_json(obj):
    if is_dataclass(obj):
        return to_json(asdict(obj))
    if isinstance(obj, list):
        return [to_json(item) for item in obj]
    if isinstance(obj, dict):
        return {str(key): to_json(value) for key, value in obj.items()}
    if isinstance(obj, Path):
        return str(obj)
    return obj


def _deck_block_to_content_blocks(block: DeckBlock) -> list[ContentBlock]:
    kind = block.kind.lower()
    out: list[ContentBlock] = []
    if block.text or block.bullets or kind == "text":
        out.append(ContentBlock(type="text", text=block.text, bullets=list(block.bullets)))
    if block.metrics or kind == "metric":
        metrics = [Metric(label=str(m.get("label") or m.get("title") or ""), value=str(m.get("value") or ""), note=str(m.get("note") or ""), status=str(m.get("status") or "neutral")) for m in block.metrics]
        if metrics:
            out.append(ContentBlock(type="metric", metrics=metrics))
    if block.cards or kind == "cards":
        cards = []
        for card in block.cards:
            metric = card.get("metric")
            cards.append(
                Card(
                    title=str(card.get("title") or ""),
                    bullets=[str(item) for item in card.get("bullets", [])],
                    icon=str(card.get("icon") or ""),
                    metric=Metric(**metric) if isinstance(metric, dict) else None,
                )
            )
        if cards:
            out.append(ContentBlock(type="cards", cards=cards))
    if block.chart:
        chart = block.chart
        out.append(ContentBlock(type="chart", chart=ChartSpec(chart_type=str(chart.get("type") or chart.get("chart_type") or "bar"), title=str(chart.get("title") or block.title), categories=[str(x) for x in chart.get("categories", [])], series=list(chart.get("series", [])))))
    if block.table:
        table = block.table
        out.append(ContentBlock(type="table", table=TableSpec(headers=[str(x) for x in table.get("headers", [])], rows=[[str(cell) for cell in row] for row in table.get("rows", [])], summary=table.get("summary"))))
    if block.image:
        image = block.image
        out.append(ContentBlock(type="image", image=ImageSpec(path=str(image.get("path") or ""), role=str(image.get("role") or "right"), caption=str(image.get("caption") or ""))))
    return out


def _content_block_to_deck_block(block: ContentBlock) -> DeckBlock:
    if block.type == "metric":
        return DeckBlock(kind="metric", metrics=[asdict(metric) for metric in block.metrics])
    if block.type == "cards":
        return DeckBlock(kind="cards", cards=[asdict(card) for card in block.cards])
    if block.type == "chart" and block.chart:
        return DeckBlock(kind="chart", title=block.chart.title, chart={"type": block.chart.chart_type, "title": block.chart.title, "categories": block.chart.categories, "series": block.chart.series})
    if block.type == "table" and block.table:
        return DeckBlock(kind="table", table=asdict(block.table))
    if block.type == "image" and block.image:
        return DeckBlock(kind="image", image=asdict(block.image))
    return DeckBlock(kind="text", text=block.text, bullets=list(block.bullets))


def _intent_from_visual(visual: str, index: int, total: int) -> SlideIntent:
    v = (visual or "").lower()
    if index == 0 or "hero" in v:
        return "cover"
    if index == total - 1 and "closing" in v:
        return "closing"
    if "kpi" in v or "metric" in v:
        return "metrics_dashboard"
    if "chart" in v:
        return "data_chart"
    if "table" in v:
        return "table_report"
    if "image" in v:
        return "architecture"
    if "timeline" in v:
        return "roadmap"
    if "process" in v or "phase" in v:
        return "process_flow"
    if "contrast" in v or "comparison" in v:
        return "comparison"
    if "cards" in v:
        return "key_points"
    return "key_points"


def _title_from_doc(doc: DocumentModel) -> str:
    return doc.slides[0].title if doc.slides else "Enterprise Report"

