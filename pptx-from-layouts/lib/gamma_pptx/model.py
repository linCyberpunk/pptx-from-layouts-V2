from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Literal


BlockType = Literal["text", "metric", "cards", "chart", "table", "image"]


@dataclass
class Metric:
    label: str
    value: str
    note: str = ""


@dataclass
class Card:
    title: str
    bullets: list[str] = field(default_factory=list)
    metric: Metric | None = None


@dataclass
class ChartSpec:
    chart_type: str
    title: str
    categories: list[str]
    series: list[dict[str, Any]]


@dataclass
class TableSpec:
    headers: list[str]
    rows: list[list[str]]
    summary: list[str] | None = None


@dataclass
class ImageSpec:
    path: str
    role: str = "right"
    caption: str = ""


@dataclass
class ContentBlock:
    type: BlockType
    text: str = ""
    bullets: list[str] = field(default_factory=list)
    metrics: list[Metric] = field(default_factory=list)
    cards: list[Card] = field(default_factory=list)
    chart: ChartSpec | None = None
    table: TableSpec | None = None
    image: ImageSpec | None = None


@dataclass
class SlideModel:
    title: str
    visual: str = "content"
    subtitle: str = ""
    blocks: list[ContentBlock] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)
    source_line: int = 0


@dataclass
class DocumentModel:
    title: str = ""
    slides: list[SlideModel] = field(default_factory=list)
    diagnostics: list[str] = field(default_factory=list)
    source_path: Path | None = None


@dataclass
class SlidePlan:
    slide: SlideModel
    layout_kind: str
    background_kind: str
    slots: dict[str, Any] = field(default_factory=dict)

