"""Controlled asset placement helpers.

Assets are optional supporting elements. They must fit in predefined slots and
may be skipped when a slot would collide with existing content.
"""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Iterable

from pptx.util import Inches


EMU_PER_INCH = 914400


@dataclass(frozen=True)
class Box:
    left: float
    top: float
    width: float
    height: float

    @property
    def right(self) -> float:
        return self.left + self.width

    @property
    def bottom(self) -> float:
        return self.top + self.height

    def inset(self, value: float) -> "Box":
        return Box(self.left + value, self.top + value, max(0, self.width - value * 2), max(0, self.height - value * 2))


def intersects(a: Box, b: Box, padding: float = 0.0) -> bool:
    return not (
        a.right + padding <= b.left or
        b.right + padding <= a.left or
        a.bottom + padding <= b.top or
        b.bottom + padding <= a.top
    )


def shape_box(shape) -> Box | None:
    try:
        return Box(
            shape.left / EMU_PER_INCH,
            shape.top / EMU_PER_INCH,
            shape.width / EMU_PER_INCH,
            shape.height / EMU_PER_INCH,
        )
    except Exception:
        return None


def text_boxes(slide) -> list[Box]:
    boxes: list[Box] = []
    for shape in slide.shapes:
        try:
            if getattr(shape, "has_text_frame", False) and shape.text.strip():
                box = shape_box(shape)
                if box:
                    boxes.append(box)
        except Exception:
            continue
    return boxes


def can_place(slot: Box, occupied: Iterable[Box], padding: float = 0.04) -> bool:
    return all(not intersects(slot, box, padding) for box in occupied)


def add_svg_asset(slide, asset_path: Path, slot: Box):
    """Add an asset if python-pptx supports the file type.

    Python-pptx support for SVG varies by environment. Callers should catch
    failures and fall back to native shapes.
    """
    return slide.shapes.add_picture(
        str(asset_path),
        Inches(slot.left),
        Inches(slot.top),
        width=Inches(slot.width),
        height=Inches(slot.height),
    )


def slot_inside_card(card_left: float, card_top: float, card_w: float, card_h: float,
                     role: str) -> Box:
    if role == "card.status_icon":
        return Box(card_left + card_w - 0.56, card_top + 0.23, 0.28, 0.28)
    if role == "card.header_icon":
        return Box(card_left + 0.22, card_top + 0.21, 0.34, 0.34)
    if role == "card.footer_motif":
        return Box(card_left + 0.50, card_top + card_h - 0.62, card_w - 1.00, 0.10)
    return Box(card_left + card_w - 0.50, card_top + 0.22, 0.28, 0.28)
