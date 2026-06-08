from __future__ import annotations

from copy import deepcopy
from typing import Any


VARIANTS: dict[str, dict[str, Any]] = {
    "default": {},
    "minimal": {
        "mode": "light",
        "colors": {
            "background_overlay": "FFFFFF",
            "title": "0B1F35",
            "subtitle": "5B708B",
            "body": "0B1F35",
            "muted": "5B708B",
            "panel_fill": "FFFFFF",
            "panel_line": "D8E5F3",
            "card_fill": "FFFFFF",
            "card_line": "D8E5F3",
            "table_header": "1F2A44",
            "table_zebra": "F5F7FA",
        },
        "background": {
            "use_template_images": False,
            "overlay_transparency": 100,
            "hero_overlay_transparency": 100,
            "content_overlay_transparency": 100,
            "title_band_transparency": 100,
            "top_bar_height": 0,
        },
        "panel": {
            "fill": "FFFFFF",
            "line": "D8E5F3",
            "transparency": 0,
        },
        "card": {
            "fill": "FFFFFF",
            "line": "D8E5F3",
            "transparency": 0,
        },
    },
    "bold": {
        "colors": {
            "primary": "1641B5",
            "accent": "FF6B1A",
            "warning": "FF6B1A",
            "background_overlay": "061633",
            "title": "FFFFFF",
            "subtitle": "EAF1FF",
            "panel_fill": "F4F8FF",
            "panel_line": "FFB27D",
            "card_line": "FF6B1A",
        },
        "background": {
            "use_template_images": True,
            "overlay_transparency": 10,
            "hero_overlay_transparency": 10,
            "content_overlay_transparency": 18,
            "title_band_transparency": 12,
            "top_bar_height": 0.10,
        },
        "card": {
            "line": "FF6B1A",
        },
    },
}


def available() -> list[str]:
    return list(VARIANTS)


def get(name: str | None) -> dict[str, Any]:
    key = name or "default"
    if key not in VARIANTS:
        raise KeyError(f"unknown variant '{key}'. Available: {', '.join(VARIANTS)}")
    return deepcopy(VARIANTS[key])
