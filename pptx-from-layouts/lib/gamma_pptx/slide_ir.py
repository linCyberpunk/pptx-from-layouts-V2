from __future__ import annotations

import json
from dataclasses import asdict, dataclass, field, is_dataclass
from pathlib import Path
from typing import Any


@dataclass
class Rect:
    x: float
    y: float
    w: float
    h: float


@dataclass
class IRElement:
    id: str
    type: str
    slot: str | None = None
    rect: Rect | None = None
    text: str = ""
    data: dict[str, Any] = field(default_factory=dict)
    style: dict[str, Any] = field(default_factory=dict)


@dataclass
class IRSlide:
    slide_no: int
    title: str
    layout_id: str
    background_kind: str = "content"
    elements: list[IRElement] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)
    diagnostics: list[str] = field(default_factory=list)


@dataclass
class IRDeck:
    title: str
    slides: list[IRSlide] = field(default_factory=list)
    theme: dict[str, Any] = field(default_factory=dict)
    diagnostics: list[str] = field(default_factory=list)


def load_ir_deck(path: Path) -> IRDeck:
    return ir_deck_from_dict(json.loads(path.read_text(encoding="utf-8-sig")))


def save_ir_deck(ir: IRDeck, path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(to_json(ir), ensure_ascii=False, indent=2), encoding="utf-8")


def ir_deck_from_dict(data: dict[str, Any]) -> IRDeck:
    slides: list[IRSlide] = []
    for raw_slide in data.get("slides", []):
        elements = []
        for raw_element in raw_slide.get("elements", []):
            raw_rect = raw_element.get("rect")
            rect = Rect(**raw_rect) if isinstance(raw_rect, dict) else None
            element_data = {k: v for k, v in raw_element.items() if k != "rect"}
            elements.append(IRElement(rect=rect, **element_data))
        slide_data = {k: v for k, v in raw_slide.items() if k != "elements"}
        slides.append(IRSlide(elements=elements, **slide_data))
    return IRDeck(title=str(data.get("title", "")), slides=slides, theme=dict(data.get("theme", {})), diagnostics=list(data.get("diagnostics", [])))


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

