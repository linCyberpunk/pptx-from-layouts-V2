"""Variant overrides for P3 — switchable visual styles on the same outline.

A variant is a dict that gets deep-merged INTO `theme_params` after the
config-derived theme is computed. Three built-in variants:

- default: identity (no override) — keep the template's existing palette.
- minimal: white background, no overlays, thinner accents.
- bold:    high-saturation primary, thicker card borders, strong contrast.
"""

from __future__ import annotations

from typing import Any


VARIANTS: dict[str, dict[str, Any]] = {
    "default": {},
    "minimal": {
        "colors": {
            "primary": "1F2A44",
            "accent": "0E7AB3",
            "background_overlay": "FFFFFF",
            "footer_overlay": "FFFFFF",
            "title": "0B1F35",
            "body": "1F2A44",
            "muted": "6B7C92",
            "hero_body": "1F2A44",
            "panel_fill": "F4F6F9",
            "panel_line": "D5DEE9",
            "card_fill": "FFFFFF",
            "card_line": "C9D4E2",
            "chart_canvas": "FFFFFF",
            "chart_text": "0B1F35",
            "table_header": "1F2A44",
            "table_zebra": "F3F5F8",
            "table_body": "FFFFFF",
            "table_text": "0B1F35",
        },
        "background": {
            "overlay_transparency": 100,
            "footer_transparency": 100,
            "top_bar_height": 0,
            "footer_height": 0,
        },
        "panel": {
            "fill": "F4F6F9",
            "line": "D5DEE9",
            "content_transparency": 10,
        },
        "card": {
            "fill": "FFFFFF",
            "line": "D5DEE9",
            "transparency": 8,
        },
    },
    "bold": {
        "colors": {
            "primary": "1641B5",
            "accent": "FF6B1A",
            "background_overlay": "071839",
            "footer_overlay": "061633",
            "title": "FFFFFF",
            "body": "F0F4FF",
            "muted": "B8C7E5",
            "hero_body": "FFFFFF",
            "panel_fill": "0E2554",
            "panel_line": "FF6B1A",
            "card_fill": "112B5C",
            "card_line": "FF6B1A",
            "chart_canvas": "FFFFFF",
            "chart_text": "071839",
            "table_header": "1641B5",
            "table_zebra": "112B5C",
            "table_body": "0E2554",
            "table_text": "F0F4FF",
        },
        "panel": {
            "fill": "0E2554",
            "line": "FF6B1A",
            "content_transparency": 10,
        },
        "card": {
            "fill": "112B5C",
            "line": "FF6B1A",
            "transparency": 0,
        },
    },
}


def available() -> list[str]:
    return list(VARIANTS.keys())


def get(name: str | None) -> dict[str, Any]:
    if not name:
        return VARIANTS["default"]
    name = name.lower().strip()
    if name not in VARIANTS:
        raise KeyError(f"unknown variant '{name}'. Available: {', '.join(VARIANTS)}")
    return VARIANTS[name]
