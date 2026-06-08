from __future__ import annotations

from dataclasses import dataclass, field

from .slide_ir import Rect


@dataclass
class TextFitResult:
    text: str
    font_size: float
    line_spacing: float
    truncated: bool = False
    warnings: list[str] = field(default_factory=list)


def fit_text(
    text: str,
    rect: Rect,
    *,
    preferred_size: float,
    min_size: float,
    max_chars: int | None = None,
    allow_truncate: bool = False,
) -> TextFitResult:
    """Estimate a safe font size without silently truncating business text."""

    text = str(text or "")
    capacity = _estimated_capacity(rect, preferred_size)
    target = min(capacity, max_chars) if max_chars else capacity
    font_size = preferred_size
    warnings: list[str] = []
    if len(text) > target:
        ratio = max(0.1, target / max(1, len(text)))
        font_size = max(min_size, preferred_size * (0.78 + 0.22 * ratio))
        warnings.append(f"text may overflow: {len(text)} chars for estimated capacity {target}")
    truncated = False
    if allow_truncate and max_chars and len(text) > max_chars:
        text = text[: max_chars - 1].rstrip() + "..."
        truncated = True
        warnings.append(f"text truncated to {max_chars} chars")
    return TextFitResult(text=text, font_size=round(font_size, 2), line_spacing=1.05 if font_size <= min_size + 0.2 else 1.15, truncated=truncated, warnings=warnings)


def _estimated_capacity(rect: Rect, font_size: float) -> int:
    chars_per_line = max(8, int(rect.w * 92 / max(font_size, 1)))
    lines = max(1, int(rect.h * 72 / (font_size * 1.25)))
    return chars_per_line * lines

