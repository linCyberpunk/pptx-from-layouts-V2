"""Automatic beautify fallback layout engine for Hermes pptx-from-layouts.

This module intentionally does not depend on template-specific placeholders.  It
keeps the selected PPTX template as the base presentation, then draws a clean
technology/business layout on top whenever a template does not provide rich
column/card/process layouts.
"""

from __future__ import annotations

import math
import os
import re
from pathlib import Path
from typing import Any

from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

try:
    from asset_registry import default_registry
    from asset_placement import Box, add_svg_asset, can_place, slot_inside_card, text_boxes
    _HAS_LOCAL_ASSETS = True
except Exception:
    default_registry = None
    Box = None
    add_svg_asset = None
    can_place = None
    slot_inside_card = None
    text_boxes = None
    _HAS_LOCAL_ASSETS = False

EMU_PER_INCH = 914400
SLIDE_W = 13.333
SLIDE_H = 7.5

DEFAULT_THEME = {
    "bg": "061A33",
    "bg_2": "0A2D57",
    "panel": "0E3C70",
    "panel_2": "0B2445",
    "primary": "00A7FF",
    "cyan": "2DE2FF",
    "accent": "43C7FF",
    "white": "FFFFFF",
    "muted": "B9D8F7",
    "dark_text": "0B1F35",
}

# Style parameters that drive the auto-beautify renderers. Override any subset
# in template config under `auto_beautify.style.{geometry,fonts,decorators}` to
# adapt to a different corporate visual identity without changing code.
STYLE_DEFAULTS = {
    "geometry": {
        "card_radius": 0.08,         # inches; corner radius for rounded cards
        "card_gap_x": 0.32,          # horizontal gap between adjacent cards
        "card_gap_y": 0.36,          # vertical gap between stacked cards
        "text_padding": 0.06,        # inner padding inside textboxes
        "header_bar_height": 0.08,   # top accent bar height
        "sidebar_width": 0.12,       # left-side colored strip width on cards
        "badge_size": 0.44,          # status/number badge diameter
        "line_width_pt": 1,          # default shape outline width (points)
    },
    "fonts": {
        "cover_title_size": 40,      # title font on cover slides
        "section_title_size": 32,    # section divider / hero title
        "card_title_size": 18,       # card heading
        "body_size": 14,             # generic body text
        "caption_size": 11,          # captions, meta, step labels
        "table_body_size": 11,       # table body cell text
    },
    "decorators": {
        "show_top_bar": True,        # top accent bar across slide
        "show_card_sidebar": True,   # left colored strip on each card
        "show_progress_bar": True,   # progress/indicator bars on metric cards
        "show_status_badge": True,   # numbered/status circles on cards
        "show_bottom_divider": True, # bottom divider line on content slides
    },
}

PLACEHOLDER_NOISE = (
    "点击输入", "添加标题", "包图网", "盗卖", "延时符", "click to add",
    "input title", "your text", "在此录入", "您的内容",
)


def _hex(value: str | None, fallback: str = "FFFFFF") -> RGBColor:
    value = (value or fallback).strip().lstrip("#")
    if len(value) != 6:
        value = fallback
    return RGBColor(int(value[0:2], 16), int(value[2:4], 16), int(value[4:6], 16))


def _theme(template_config: Any = None) -> dict[str, str]:
    theme = DEFAULT_THEME.copy()
    try:
        brand = getattr(template_config, "brand", None)
        if brand:
            theme["primary"] = getattr(brand, "primary_color", None) or theme["primary"]
            theme["accent"] = getattr(brand, "accent_color", None) or theme["accent"]
    except Exception:
        pass
    try:
        extra = getattr(template_config, "auto_beautify", None)
        if isinstance(extra, dict):
            theme.update({k: str(v).lstrip("#") for k, v in extra.get("theme", {}).items()})
    except Exception:
        pass
    return theme


def _font(template_config: Any = None, kind: str = "body") -> str:
    try:
        brand = getattr(template_config, "brand", None)
        if brand:
            return getattr(brand, "header_font" if kind == "header" else "body_font") or "Microsoft YaHei"
    except Exception:
        pass
    return "Microsoft YaHei"


def _style(template_config: Any = None) -> dict:
    """Return merged style dict (user-config overrides + STYLE_DEFAULTS).

    Reads from template_config.auto_beautify.style.{geometry,fonts,decorators}.
    Missing or partial overrides fall back to STYLE_DEFAULTS so renderers can
    always assume every key is present.
    """
    merged = {
        "geometry": dict(STYLE_DEFAULTS["geometry"]),
        "fonts": dict(STYLE_DEFAULTS["fonts"]),
        "decorators": dict(STYLE_DEFAULTS["decorators"]),
    }
    try:
        ab = getattr(template_config, "auto_beautify", None)
        if isinstance(ab, dict):
            user_style = ab.get("style") or {}
            for section in ("geometry", "fonts", "decorators"):
                user_section = user_style.get(section) or {}
                if isinstance(user_section, dict):
                    merged[section].update(user_section)
    except Exception:
        pass
    return merged


def _get_style(theme: dict) -> dict:
    """Pull the style sub-dict out of theme; fall back to defaults.

    Renderers receive `theme` but not template_config; this lets them read
    style without changing all their signatures.
    """
    style = theme.get("_style") if isinstance(theme, dict) else None
    if not style:
        return {
            "geometry": dict(STYLE_DEFAULTS["geometry"]),
            "fonts": dict(STYLE_DEFAULTS["fonts"]),
            "decorators": dict(STYLE_DEFAULTS["decorators"]),
        }
    return style


def _clean(text: Any) -> str:
    if text is None:
        return ""
    text = str(text)
    text = re.sub(r"\*\*([^*]+)\*\*", r"\1", text)
    text = re.sub(r"\*([^*]+)\*", r"\1", text)
    text = re.sub(r"\{/?(?:blue|italic|bold|red|green|signpost|question|caps|super|sub)[^}]*\}", "", text)
    text = re.sub(r"\[(?:Image|Background):[^\]]+\]", "", text, flags=re.I)
    return text.strip()


def _limit(text: Any, max_chars: int) -> str:
    text = _clean(text)
    if len(text) <= max_chars:
        return text
    return text[: max(0, max_chars - 1)].rstrip("，。；、,.; ") + "…"


def _text_len(text: str) -> int:
    # Chinese text is denser; count CJK chars as 1.2 so font scaling is stable.
    cjk = sum(1 for ch in text if "\u4e00" <= ch <= "\u9fff")
    return len(text) + int(cjk * 0.2)


def _fit_font(text: str, base: int, min_size: int, max_chars: int) -> int:
    n = max(_text_len(text), 1)
    if n <= max_chars:
        return base
    ratio = max_chars / n
    return max(min_size, int(base * max(0.58, min(1.0, ratio))))


def _shape(slide, shape_type, left, top, width, height, fill=None, line=None, radius=True):
    shp = slide.shapes.add_shape(shape_type, Inches(left), Inches(top), Inches(width), Inches(height))
    if fill:
        shp.fill.solid()
        shp.fill.fore_color.rgb = _hex(fill)
    else:
        shp.fill.background()
    if line:
        shp.line.color.rgb = _hex(line)
        shp.line.width = Pt(1)
    else:
        try:
            shp.line.fill.background()
        except Exception:
            pass
    return shp


def _set_cell_border(cell, color: str = "D5E3F3", width: str = "450"):
    """Apply subtle table grid lines so exported screenshots stay readable."""
    tc_pr = cell._tc.get_or_add_tcPr()
    for side in ("lnL", "lnR", "lnT", "lnB"):
        for old in list(tc_pr):
            if old.tag.endswith(side):
                tc_pr.remove(old)
        ln = OxmlElement(f"a:{side}")
        ln.set("w", width)
        solid = OxmlElement("a:solidFill")
        srgb = OxmlElement("a:srgbClr")
        srgb.set("val", color.strip("#"))
        solid.append(srgb)
        ln.append(solid)
        tc_pr.append(ln)


def _textbox(slide, text: str, left: float, top: float, width: float, height: float,
             font_size: int = 18, color: str = "FFFFFF", bold: bool = False,
             align=PP_ALIGN.LEFT, font_name: str = "Microsoft YaHei",
             valign=MSO_ANCHOR.TOP, max_chars: int | None = None):
    text = _clean(text)
    if max_chars:
        font_size = _fit_font(text, font_size, max(10, int(font_size * 0.58)), max_chars)
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Inches(0.06)
    tf.margin_right = Inches(0.06)
    tf.margin_top = Inches(0.03)
    tf.margin_bottom = Inches(0.03)
    tf.vertical_anchor = valign
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.name = font_name
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.color.rgb = _hex(color)
    return box


def _multi_text(slide, lines: list[str], left: float, top: float, width: float, height: float,
                font_size: int = 14, color: str = "D8ECFF", font_name: str = "Microsoft YaHei",
                bullet: bool = True, max_items: int = 5, fit_chars: int = 130,
                min_size: int = 10, space_after: int = 5):
    """Render readable multi-line text with conservative density.

    Earlier versions tried to keep many bullets in a small box, which made text
    visually cluster in one corner while the rest of the slide stayed empty.
    This renderer uses larger default spacing and relies on the splitter to
    create continuation pages rather than squeezing everything into one card.
    """
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Inches(0.05)
    tf.margin_right = Inches(0.05)
    tf.margin_top = Inches(0.04)
    tf.margin_bottom = Inches(0.04)
    shown = [_clean(x) for x in lines if _clean(x)][:max_items]
    if not shown:
        return box
    size = _fit_font("\n".join(shown), font_size, min_size, fit_chars)
    for i, item in enumerate(shown):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.space_after = Pt(space_after)
        run = p.add_run()
        run.text = ("• " if bullet else "") + item
        run.font.name = font_name
        run.font.size = Pt(size)
        run.font.color.rgb = _hex(color)
    return box


def _hide_layout_placeholders(slide):
    """Hide inherited placeholders/prompts; keep generated slide clean."""
    for shp in list(slide.shapes):
        try:
            if shp.is_placeholder:
                ph_type = str(shp.placeholder_format.type)
                if "SLIDE_NUMBER" in ph_type or "FOOTER" in ph_type or "DATE" in ph_type:
                    # These are usually empty, but moving them avoids duplicate footer noise.
                    pass
                if getattr(shp, "has_text_frame", False):
                    shp.text_frame.clear()
                shp.left = Inches(-20)
                shp.top = Inches(-20)
        except Exception:
            continue




def _set_hidden_template_title(slide, title: str, font_name: str):
    """Populate an off-slide TITLE placeholder for validators/navigation.

    The visible title is drawn by the fallback engine; this hidden placeholder
    prevents downstream PPT quality checks from treating custom-rendered slides
    as titleless.
    """
    title = _limit(title, 60)
    if not title:
        return
    for shp in list(slide.shapes):
        try:
            if not shp.is_placeholder or not getattr(shp, "has_text_frame", False):
                continue
            ph_type = str(shp.placeholder_format.type)
            if "TITLE" not in ph_type:
                continue
            tf = shp.text_frame
            tf.clear()
            p = tf.paragraphs[0]
            run = p.add_run()
            run.text = title
            run.font.name = font_name
            run.font.size = Pt(12)
            run.font.color.rgb = _hex("061A33")
            shp.left = Inches(-20)
            shp.top = Inches(-20)
            return
        except Exception:
            continue

def _auto_cfg(template_config: Any = None) -> dict:
    try:
        cfg = getattr(template_config, "auto_beautify", None)
        if isinstance(cfg, dict):
            return cfg
        if cfg is not None and hasattr(cfg, "model_dump"):
            return cfg.model_dump()
    except Exception:
        pass
    return {}


def _background_kind(slide_data: dict) -> str:
    ct = (slide_data.get("content_type") or "").lower()
    vt = (slide_data.get("visual_type") or "").lower()
    if ct == "title_slide":
        return "cover"
    if ct in {"closing", "thank_you"}:
        return "closing"
    if ct in {"section_divider", "quote"} or "hero-statement" in vt or "quote-hero" in vt:
        return "section"
    if ct in {"table", "comparison_tables", "table_with_image"} or "table" in vt:
        return "table"
    if ct == "timeline" or "timeline" in vt:
        return "timeline"
    if any(key in vt for key in ("kpi", "metric", "dashboard", "data-contrast")):
        return "cards"
    if "process-" in vt or ct in {"framework", "framework_2col", "framework_3col", "framework_4col", "framework_5col"}:
        return "process"
    if "cards-" in vt or "comparison-" in vt or ct == "framework_cards":
        return "cards"
    return "content"


def _resolve_bg_path(template_config: Any, kind: str) -> str | None:
    cfg = _auto_cfg(template_config)
    bg_map = cfg.get("background_images") or {}
    candidates = []
    if isinstance(bg_map, dict):
        candidates.extend([bg_map.get(kind), bg_map.get("default")])
    # Backgrounds may live under templates/, or under assets/<pack>/media/, or
    # anywhere relative to the skill root.  Search all reasonable roots so the
    # config can stay portable.
    roots: list[Path] = []
    try:
        env_root = os.environ.get("HERMES_SKILL_DIR")
        if env_root:
            env_path = Path(env_root)
            roots.extend([env_path, env_path / "templates"])
    except Exception:
        pass
    skill_root = Path(__file__).resolve().parents[1]
    roots.extend([skill_root, skill_root / "templates"])

    for c in candidates:
        if not c:
            continue
        c = os.path.expandvars(str(c))
        path = Path(c)
        if path.is_absolute() and path.exists():
            return str(path)
        for root in roots:
            candidate = root / path
            if candidate.exists():
                return str(candidate)
    return None


def _image_is_dark(path: str, threshold: int = 128) -> bool:
    """Sample the average luminance of a background image.

    Returns True when the image is dark enough that body text should switch to
    a light foreground colour.  Failures fall back to False so callers keep
    using the default light mode.
    """
    try:
        from PIL import Image  # local import: PIL is optional at module import time
        with Image.open(path) as im:
            small = im.convert("L").resize((32, 32))
            pixels = list(small.getdata())
            if not pixels:
                return False
            avg = sum(pixels) / len(pixels)
            return avg < threshold
    except Exception:
        return False


def _background(slide, theme: dict[str, str], slide_data: dict | None = None, template_config: Any = None):
    """Apply a configured background image when available.

    The deep/light mode for foreground text is decided by sampling the actual
    background image luminance, so light text never lands on a light
    background (or vice versa) just because the slide kind implied otherwise.
    If configured background assets are not present, this falls back to the
    deterministic vector background and forces dark mode for it.
    """
    kind = _background_kind(slide_data or {})
    bg_path = _resolve_bg_path(template_config, kind)
    if bg_path:
        theme["_mode"] = "dark" if _image_is_dark(bg_path) else "light"
        slide.shapes.add_picture(bg_path, Inches(0), Inches(0), width=Inches(SLIDE_W), height=Inches(SLIDE_H))
        return

    # Vector fallback if image assets are missing.
    theme["_mode"] = "dark"
    _shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, SLIDE_W, SLIDE_H, fill=theme["bg"])
    p1 = _shape(slide, MSO_SHAPE.PARALLELOGRAM, 9.6, -0.35, 4.4, 8.2, fill=theme["bg_2"], line=theme["bg_2"])
    p1.rotation = 0
    p2 = _shape(slide, MSO_SHAPE.PARALLELOGRAM, 10.95, 0.65, 1.8, 5.9, fill=theme["panel"], line=theme["panel"])
    p2.rotation = 0
    _shape(slide, MSO_SHAPE.RECTANGLE, 0.0, 0.0, SLIDE_W, 0.08, fill=theme["primary"], line=theme["primary"])
    _shape(slide, MSO_SHAPE.RECTANGLE, 0.72, 6.95, 2.4, 0.04, fill=theme["primary"], line=theme["primary"])
    for x, y, w in [(0.75, 0.65, 1.3), (10.8, 1.1, 1.5), (9.55, 6.45, 1.0)]:
        _shape(slide, MSO_SHAPE.RECTANGLE, x, y, w, 0.025, fill=theme["cyan"], line=theme["cyan"])
        _shape(slide, MSO_SHAPE.OVAL, x + w, y - 0.045, 0.11, 0.11, fill=theme["cyan"], line=theme["cyan"])


def _is_dark_mode(theme: dict[str, str]) -> bool:
    return str(theme.get("_mode", "light")).lower() == "dark"


def _section_label(slide, label: str, theme: dict[str, str], font_name: str):
    if label:
        color = theme["muted"] if _is_dark_mode(theme) else theme["primary"]
        _textbox(slide, _limit(label, 28), 0.75, 0.42, 3.8, 0.32, 10, color, False, font_name=font_name)


def _title_bar(slide, title: str, theme: dict[str, str], font_name: str, subtitle: str = ""):
    style = _get_style(theme)
    fonts = style["fonts"]
    deco = style["decorators"]
    title_color = theme["white"] if _is_dark_mode(theme) else theme.get("dark_text", "0B1F35")
    subtitle_color = theme["muted"] if _is_dark_mode(theme) else "365C7D"
    if not _is_dark_mode(theme):
        strip = _shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 0.58, 0.38, 8.65, 1.05, fill="FFFFFF", line=None)
        try:
            strip.fill.transparency = 12
        except Exception:
            pass
    title_size = max(16, fonts.get("section_title_size", 32) - 6)
    _textbox(slide, _limit(title, 42), 0.72, 0.58, 9.8, 0.72, title_size, title_color, True, font_name=font_name, max_chars=34)
    if deco.get("show_top_bar", True):
        _shape(slide, MSO_SHAPE.RECTANGLE, 0.75, 1.35, 1.18, 0.045, fill=theme["primary"], line=theme["primary"])
    if subtitle:
        _textbox(slide, _limit(subtitle, 72), 2.1, 1.44, 7.4, 0.35,
                 fonts.get("caption_size", 11), subtitle_color, False, font_name=font_name)


def _as_lines(value: Any) -> list[str]:
    if value is None:
        return []
    if isinstance(value, list):
        return [_clean(x).strip("-• ") for x in value if _clean(x)]
    text = _clean(value)
    return [x.strip("-• ") for x in text.splitlines() if x.strip()]


def _columns_from_slide(slide_data: dict) -> list[dict]:
    columns = slide_data.get("columns") or []
    if columns:
        result = []
        for i, c in enumerate(columns):
            result.append({
                "number": c.get("number") or i + 1,
                "header": c.get("header") or c.get("title") or c.get("name"),
                "body": _as_lines(c.get("body") or c.get("intro") or c.get("items")),
            })
        return result
    cards = slide_data.get("cards") or []
    if cards:
        result = []
        for i, c in enumerate(cards):
            result.append({
                "number": c.get("number") or i + 1,
                "header": c.get("title") or c.get("header"),
                "body": _as_lines(c.get("body") or c.get("intro") or c.get("items")),
            })
        return result
    body = (slide_data.get("content") or {}).get("body") or []
    if isinstance(body, str):
        body = [body]
    if body:
        # Preserve every body item.  Overflow is handled by content_splitter; no
        # silent slicing here.
        return [{"number": i + 1, "header": _clean(str(item)), "body": []} for i, item in enumerate(body)]
    return []


def _render_cover(slide, slide_data: dict, theme: dict[str, str], header_font: str, body_font: str):
    content = slide_data.get("content") or {}
    title = content.get("title") or slide_data.get("title") or "演示文稿"
    subtitle = content.get("subtitle") or ""
    metadata = content.get("metadata") or []
    style = _get_style(theme)
    fonts = style["fonts"]
    deco = style["decorators"]
    cover_size = fonts.get("cover_title_size", 40)
    _textbox(slide, _limit(title, 42), 0.95, 2.05, 8.9, 1.2, cover_size - 4, theme["white"], True, font_name=header_font, max_chars=26)
    if subtitle:
        _textbox(slide, _limit(subtitle, 68), 1.02, 3.28, 7.5, 0.48, 16, theme["muted"], False, font_name=body_font)
    if metadata:
        meta = "  ·  ".join(_limit(m, 24) for m in metadata[:3])
        _textbox(slide, meta, 1.02, 5.88, 8.4, 0.38, fonts.get("caption_size", 11), theme["muted"], False, font_name=body_font)
    if deco.get("show_top_bar", True):
        _shape(slide, MSO_SHAPE.RECTANGLE, 1.02, 3.95, 1.7, 0.06, fill=theme["primary"], line=theme["primary"])


def _render_hero(slide, slide_data: dict, theme: dict[str, str], header_font: str, body_font: str):
    content = slide_data.get("content") or {}
    title = content.get("title") or slide_data.get("title") or "核心观点"
    body = content.get("body") or []
    headline = content.get("headline") or slide_data.get("headline") or ""
    statement = headline or (body[0] if body else title)
    style = _get_style(theme)
    fonts = style["fonts"]
    deco = style["decorators"]
    _section_label(slide, title, theme, body_font)
    if deco.get("show_top_bar", True):
        _shape(slide, MSO_SHAPE.RECTANGLE, 1.0, 2.15, 1.35, 0.08, fill=theme["primary"], line=theme["primary"])
    _textbox(slide, _limit(statement, 86), 1.0, 2.42, 9.7, 1.65,
             fonts.get("section_title_size", 32), theme["white"], True, font_name=header_font, max_chars=42)
    if len(body) > 1:
        _multi_text(slide, body[1:4], 1.08, 4.45, 8.8, 1.15,
                    fonts.get("body_size", 14), theme["muted"], body_font, bullet=False, max_items=3)


def _surface_colors(theme: dict[str, str]) -> tuple[str, str, str, str]:
    """Return fill/line/title/body colors for content cards."""
    if _is_dark_mode(theme):
        return theme["panel_2"], theme["primary"], theme["white"], theme["muted"]
    return "FFFFFF", theme["primary"], theme.get("dark_text", "0B1F35"), "365C7D"


def _metric_ratio(value: Any) -> float | None:
    text = _clean(value)
    pct = re.search(r"([-+]?\d+(?:\.\d+)?)\s*%", text)
    if pct:
        return max(0.0, min(1.0, float(pct.group(1)) / 100.0))
    number = re.search(r"([-+]?\d+(?:\.\d+)?)", text)
    if not number:
        return None
    raw = float(number.group(1))
    if raw <= 1:
        return max(0.0, min(1.0, raw))
    # For non-percent operational values, use a bounded visual fill rather
    # than implying an exact target.
    return max(0.18, min(0.92, raw / 120.0))


def _progress_bar(slide, x: float, y: float, w: float, h: float, ratio: float | None,
                  theme: dict[str, str], bg: str = "E8F1FA"):
    ratio = 0.55 if ratio is None else max(0.04, min(1.0, ratio))
    _shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h, fill=bg, line=bg)
    _shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, max(0.06, w * ratio), h,
           fill=theme["primary"], line=theme["primary"])


def _status_chip(slide, text: str, x: float, y: float, w: float, theme: dict[str, str], font_name: str,
                 fill: str | None = None, text_color: str | None = None):
    fill = fill or ("EAF6FF" if not _is_dark_mode(theme) else theme["panel"])
    text_color = text_color or (theme["primary"] if not _is_dark_mode(theme) else theme["white"])
    _shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, 0.32, fill=fill, line=theme["primary"])
    box = slide.shapes.add_textbox(Inches(x + 0.04), Inches(y + 0.045), Inches(w - 0.08), Inches(0.20))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = False
    tf.margin_left = Inches(0)
    tf.margin_right = Inches(0)
    tf.margin_top = Inches(0)
    tf.margin_bottom = Inches(0)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    run = p.add_run()
    run.text = _clean(text)
    run.font.name = font_name
    run.font.size = Pt(10)
    run.font.bold = True
    run.font.color.rgb = _hex(text_color)


def _mini_trend(slide, x: float, y: float, w: float, h: float, index: int, theme: dict[str, str]):
    bars = 5
    gap = 0.045
    bar_w = (w - gap * (bars - 1)) / bars
    values = [0.42, 0.58, 0.50, 0.72, 0.84]
    shift = index % bars
    values = values[shift:] + values[:shift]
    for i, value in enumerate(values):
        bh = h * value
        color = theme["primary"] if i == bars - 1 else "B8DDF4"
        _shape(slide, MSO_SHAPE.RECTANGLE, x + i * (bar_w + gap), y + h - bh, bar_w, bh,
               fill=color, line=color)


def _try_asset(slide, name: str, slot, occupied=None, padding: float = 0.04) -> bool:
    if not _HAS_LOCAL_ASSETS:
        return False
    try:
        ref = default_registry().get(name)
        if not ref:
            return False
        if occupied is not None and not can_place(slot, occupied, padding):
            return False
        add_svg_asset(slide, ref.path, slot)
        return True
    except Exception:
        return False


def _is_comparison_visual(slide_data: dict) -> bool:
    vt = (slide_data.get("visual_type") or "").lower()
    ct = (slide_data.get("content_type") or "").lower()
    return "comparison-" in vt or ct == "comparison"


def _is_metric_cards_visual(slide_data: dict) -> bool:
    vt = (slide_data.get("visual_type") or "").lower()
    return "metric-card" in vt or "data-contrast" in vt


def _positions_for_rows(row_sizes: list[int], left: float, top: float, area_w: float, area_h: float,
                        gap_x: float = 0.30, gap_y: float = 0.34) -> list[tuple[float, float, float, float]]:
    """Create centered grid positions for uneven rows such as 3+2 cards.

    The row-by-row centering avoids the old 5-card layout where the second row
    occupied the left side and left a strange empty hole on the right.
    """
    rows = max(1, len(row_sizes))
    card_h = (area_h - gap_y * (rows - 1)) / rows
    positions: list[tuple[float, float, float, float]] = []
    for r, count in enumerate(row_sizes):
        count = max(1, count)
        card_w = (area_w - gap_x * (count - 1)) / count
        total_w = card_w * count + gap_x * (count - 1)
        x0 = left + (area_w - total_w) / 2
        y = top + r * (card_h + gap_y)
        for c in range(count):
            positions.append((x0 + c * (card_w + gap_x), y, card_w, card_h))
    return positions


def _card_row_sizes(n: int) -> list[int]:
    if n <= 1:
        return [1]
    if n == 2:
        return [2]
    if n == 3:
        return [3]
    if n == 4:
        return [2, 2]
    if n == 5:
        return [3, 2]
    return [3, 3]


def _content_row_sizes(n: int) -> list[int]:
    if n <= 1:
        return [1]
    if n == 2:
        return [1, 1]
    if n == 3:
        return [1, 2]
    return [2, 2]


def _card_layout(n: int) -> tuple[int, int]:
    if n <= 3:
        return 1, n
    return 2, math.ceil(n / 2)


def _render_cards(slide, slide_data: dict, theme: dict[str, str], header_font: str, body_font: str):
    content = slide_data.get("content") or {}
    title = content.get("title") or slide_data.get("title") or "关键模块"
    subtitle = content.get("headline") or slide_data.get("leading_text") or ""
    _title_bar(slide, title, theme, header_font, subtitle)
    columns = _columns_from_slide(slide_data)
    if not columns:
        columns = [{"number": 1, "header": "要点", "body": content.get("body", [])}]

    columns = columns[:6]
    style = _get_style(theme)
    geo, fonts, deco = style["geometry"], style["fonts"], style["decorators"]
    fill, line, title_color, body_color = _surface_colors(theme)
    positions = _positions_for_rows(
        _card_row_sizes(len(columns)),
        0.82, 1.86, 11.58, 4.86,
        geo["card_gap_x"], geo["card_gap_y"],
    )

    sidebar_w = geo["sidebar_width"]
    badge_size = geo["badge_size"]
    card_title_size = fonts["card_title_size"]
    body_size = fonts["body_size"]
    caption_size = fonts["caption_size"]

    for i, col in enumerate(columns):
        x, y, card_w, card_h = positions[i]
        card = _shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, card_w, card_h, fill=fill, line=line)
        try:
            card.fill.transparency = 2 if not _is_dark_mode(theme) else 0
        except Exception:
            pass
        if deco["show_card_sidebar"]:
            _shape(slide, MSO_SHAPE.RECTANGLE, x, y, sidebar_w, card_h, fill=theme["primary"], line=theme["primary"])
        if deco["show_status_badge"]:
            badge = str(col.get("number") or i + 1).zfill(2)
            _shape(slide, MSO_SHAPE.OVAL, x + 0.22, y + 0.20, badge_size, badge_size, fill=theme["primary"], line=theme["primary"])
            _textbox(slide, badge, x + 0.235, y + 0.285, badge_size - 0.03, 0.22, caption_size - 1,
                     theme["white"], True, PP_ALIGN.CENTER, body_font)
        title_x_offset = 0.78 if deco["show_status_badge"] else (sidebar_w + 0.18)
        _textbox(slide, _clean(col.get("header") or col.get("title") or ""), x + title_x_offset, y + 0.16,
                 card_w - title_x_offset - 0.20, 0.48,
                 max(14, card_title_size - 2) if card_w < 4.2 else card_title_size,
                 title_color, True, font_name=header_font, max_chars=18 if card_w < 4.2 else 26)
        if deco["show_bottom_divider"]:
            _shape(slide, MSO_SHAPE.RECTANGLE, x + 0.24, y + 0.78, min(1.15, card_w - 0.5), 0.035,
                   fill=theme["primary"], line=theme["primary"])
        body = col.get("body") or col.get("intro") or []
        if isinstance(body, str):
            body = [b.strip("-•") for b in body.splitlines() if b.strip()]
        max_items = 3 if card_h < 2.45 else 4
        _multi_text(slide, list(body), x + 0.30, y + 0.98, card_w - 0.58, card_h - 1.15,
                    max(10, body_size - 2) if card_w < 4.2 else max(11, body_size - 1),
                    body_color, body_font, True, max_items,
                    fit_chars=118 if card_w < 4.2 else 165, min_size=10, space_after=4)


def _render_comparison(slide, slide_data: dict, theme: dict[str, str], header_font: str, body_font: str):
    content = slide_data.get("content") or {}
    title = content.get("title") or slide_data.get("title") or "方案对比"
    subtitle = content.get("headline") or slide_data.get("leading_text") or ""
    _title_bar(slide, title, theme, header_font, subtitle)
    if _HAS_LOCAL_ASSETS:
        _try_asset(slide, "compare", Box(0.76, 0.72, 0.28, 0.28), occupied=None)
    columns = _columns_from_slide(slide_data)[:4]
    if not columns:
        columns = [{"number": 1, "header": "方案 A", "body": []}, {"number": 2, "header": "方案 B", "body": []}]

    fill, line, title_color, body_color = _surface_colors(theme)
    n = len(columns)
    left, top, width, height = 0.86, 1.88, 11.52, 4.78
    if n == 2:
        col_w = (width - 0.44) / 2
        positions = [(left, top, col_w, height), (left + col_w + 0.44, top, col_w, height)]
        _shape(slide, MSO_SHAPE.RECTANGLE, left + col_w + 0.20, top + 0.26, 0.04, height - 0.52,
               fill=theme["primary"], line=theme["primary"])
    else:
        positions = _positions_for_rows(_card_row_sizes(n), left, top, width, height, 0.30, 0.32)

    for i, col in enumerate(columns):
        x, y, card_w, card_h = positions[i]
        panel_fill = fill if i % 2 == 0 else ("F4F8FD" if not _is_dark_mode(theme) else theme["panel"])
        _shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, card_w, card_h, fill=panel_fill, line=line)
        _shape(slide, MSO_SHAPE.RECTANGLE, x, y, card_w, 0.16, fill=theme["primary"], line=theme["primary"])
        _textbox(slide, _clean(col.get("header") or f"对比项 {i + 1}"), x + 0.34, y + 0.34, card_w - 0.68, 0.52,
                 18 if card_w >= 4.6 else 15, title_color, True, PP_ALIGN.CENTER, header_font, max_chars=22)
        body = col.get("body") or []
        if isinstance(body, str):
            body = [b.strip("-•") for b in body.splitlines() if b.strip()]
        _multi_text(slide, list(body), x + 0.46, y + 1.05, card_w - 0.92, card_h - 1.25,
                    13 if card_w >= 4.6 else 11, body_color, body_font, True, 5,
                    fit_chars=180 if card_w >= 4.6 else 115, min_size=10, space_after=5)

    conclusion = _clean(content.get("conclusion") or content.get("summary") or "")
    if conclusion:
        _shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 1.20, 6.34, 10.90, 0.42,
               fill=theme["panel_2"] if _is_dark_mode(theme) else "EAF4FD", line=theme["primary"])
        _textbox(slide, "对比结论", 1.48, 6.405, 1.05, 0.16, 10, theme["primary"], True, font_name=header_font)
        _textbox(slide, conclusion, 2.42, 6.39, 8.90, 0.20,
                 10, body_color, False, font_name=body_font, max_chars=70)

def _metric_items_from_slide(slide_data: dict) -> tuple[list[dict], str]:
    content = slide_data.get("content") or {}
    metrics: list[dict] = []
    interpretation = ""

    data_contrast = slide_data.get("data_contrast") or content.get("data_contrast")
    if isinstance(data_contrast, dict):
        interpretation = _clean(data_contrast.get("interpretation") or data_contrast.get("question") or "")
        for item in data_contrast.get("metrics") or []:
            if isinstance(item, dict):
                metrics.append({
                    "label": _clean(item.get("label") or item.get("name") or "指标"),
                    "value": _clean(item.get("value") or ""),
                    "description": _clean(item.get("description") or item.get("desc") or ""),
                })

    if not metrics:
        for col in _columns_from_slide(slide_data):
            body = col.get("body") or col.get("intro") or []
            if isinstance(body, str):
                body = [b.strip("-•") for b in body.splitlines() if b.strip()]
            value = ""
            desc_parts = []
            for line in body:
                line = _clean(line)
                if not value and re.search(r"[-+]?\d", line):
                    value = line
                elif line:
                    desc_parts.append(line)
            metrics.append({
                "label": _clean(col.get("header") or col.get("title") or f"指标{len(metrics) + 1}"),
                "value": value,
                "description": "；".join(desc_parts[:2]),
            })

    if not metrics:
        for line in content.get("body") or []:
            line = _clean(line)
            m = re.match(r"^([^:：]{1,24})[:：]\s*(.+)$", line)
            if m and re.search(r"[-+]?\d", m.group(2)):
                metrics.append({"label": m.group(1), "value": m.group(2), "description": ""})
            elif line.startswith("结论") or line.startswith("总结"):
                interpretation = re.sub(r"^[^:：]+[:：]\s*", "", line)

    return [m for m in metrics if m.get("label") or m.get("value")][:6], interpretation


def _render_kpi_dashboard(slide, slide_data: dict, theme: dict[str, str], header_font: str, body_font: str):
    content = slide_data.get("content") or {}
    title = content.get("title") or slide_data.get("title") or "核心指标看板"
    subtitle = content.get("headline") or slide_data.get("headline") or "关键数据、趋势判断与行动关注点"
    _title_bar(slide, title, theme, header_font, subtitle)

    metrics, interpretation = _metric_items_from_slide(slide_data)
    if not metrics:
        metrics = [
            {"label": "指标一", "value": "待补充", "description": "请在大纲中使用“指标：数值”或 [Column] 结构。"},
            {"label": "指标二", "value": "待补充", "description": "查询结果可直接整理为指标卡片。"},
        ]

    fill, line, title_color, body_color = _surface_colors(theme)
    style = _get_style(theme)
    fonts = style["fonts"]
    deco = style["decorators"]
    positions = _positions_for_rows(_card_row_sizes(len(metrics)), 0.82, 1.76, 11.58, 4.45, 0.32, 0.34)
    for i, item in enumerate(metrics):
        x, y, card_w, card_h = positions[i]
        _shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, card_w, card_h, fill=fill, line=line)
        if deco.get("show_card_sidebar", True):
            _shape(slide, MSO_SHAPE.RECTANGLE, x + 0.24, y + 0.22, 0.08, card_h - 0.44, fill=theme["primary"], line=theme["primary"])
        _textbox(slide, item.get("label") or f"指标{i + 1}", x + 0.48, y + 0.25, card_w - 1.58, 0.35,
                 12 if card_w < 4.2 else 13, title_color, True, font_name=header_font, max_chars=18)
        is_ok = (_metric_ratio(item.get("value")) or 0) >= 0.85
        asset_name = "status-ok" if is_ok else "status-watch"
        status_slot = slot_inside_card(x, y, card_w, card_h, "card.status_icon") if _HAS_LOCAL_ASSETS else None
        placed_asset = bool(status_slot and _try_asset(slide, asset_name, status_slot, occupied=None))
        if not placed_asset and deco.get("show_status_badge", True):
            chip_text = "正常" if is_ok else "关注"
            _status_chip(slide, chip_text, x + card_w - 0.96, y + 0.22, 0.62, theme, body_font)
        _textbox(slide, item.get("value") or "-", x + 0.48, y + 0.78, card_w - 0.72, 0.82,
                 25 if card_w < 4.2 else 31, theme["primary"], True, font_name=header_font, max_chars=18)
        if deco.get("show_progress_bar", True):
            _progress_bar(slide, x + 0.50, y + card_h - 0.58, card_w - 1.00, 0.07, _metric_ratio(item.get("value")), theme)
        desc = item.get("description") or ""
        if desc:
            _textbox(slide, desc, x + 0.50, y + 1.72, card_w - 0.78, max(0.34, card_h - 2.04),
                     10 if card_w < 4.2 else fonts.get("caption_size", 11), body_color, False, font_name=body_font,
                     max_chars=58 if card_w < 4.2 else 86)

    insight = interpretation or content.get("conclusion") or content.get("summary") or ""
    if not insight:
        body = content.get("body") or []
        if isinstance(body, list):
            insight = next((_clean(x) for x in body if _clean(x) and not re.match(r"^([^:：]{1,24})[:：]\s*(.+)$", _clean(x))), "")
    if insight:
        _shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 0.92, 6.34, 11.42, 0.58, fill=theme["panel_2"], line=theme["primary"])
        _textbox(slide, "数据结论", 1.18, 6.48, 1.05, 0.18, 10, theme["primary"], True, font_name=header_font)
        _textbox(slide, insight, 2.20, 6.42, 9.95, 0.32, 12, theme["white"], False, font_name=body_font, max_chars=88)


def _render_metric_cards(slide, slide_data: dict, theme: dict[str, str], header_font: str, body_font: str):
    content = slide_data.get("content") or {}
    title = content.get("title") or slide_data.get("title") or "指标摘要"
    _title_bar(slide, title, theme, header_font, content.get("headline") or "")
    metrics, interpretation = _metric_items_from_slide(slide_data)
    metrics = metrics[:6]
    if not metrics:
        metrics = [{"label": "指标", "value": "待补充", "description": ""}]

    fill, line, title_color, body_color = _surface_colors(theme)
    style = _get_style(theme)
    deco = style["decorators"]
    top_metrics = metrics[:3]
    card_w = 3.55
    for i, item in enumerate(top_metrics):
        x = 0.92 + i * (card_w + 0.34)
        y = 1.88
        _shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, card_w, 1.36, fill=fill, line=line)
        if deco.get("show_top_bar", True):
            _shape(slide, MSO_SHAPE.RECTANGLE, x, y, card_w, 0.09, fill=theme["primary"], line=theme["primary"])
        _textbox(slide, item.get("label") or f"指标{i + 1}", x + 0.28, y + 0.18, card_w - 0.56, 0.28,
                 12, title_color, True, font_name=header_font, max_chars=18)
        _textbox(slide, item.get("value") or "-", x + 0.28, y + 0.52, card_w - 0.56, 0.54,
                 26, theme["primary"], True, font_name=header_font, max_chars=16)
        if deco.get("show_progress_bar", True):
            _progress_bar(slide, x + 0.30, y + 1.10, card_w - 0.60, 0.07, _metric_ratio(item.get("value")), theme)

    _shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 0.92, 3.58, 5.20, 2.80, fill=fill, line=line)
    _shape(slide, MSO_SHAPE.RECTANGLE, 1.18, 4.20, 0.06, 1.72, fill=theme["primary"], line=theme["primary"])
    _textbox(slide, "解读", 1.22, 3.86, 1.0, 0.30, 14, title_color, True, font_name=header_font)
    insight = interpretation or content.get("conclusion") or content.get("summary") or ""
    if not insight:
        insight = "建议结合趋势、异常原因和下一步动作补充管理层解读。"
    _textbox(slide, insight, 1.42, 4.30, 4.35, 1.54, 15, body_color, False, font_name=body_font,
             valign=MSO_ANCHOR.MIDDLE, max_chars=120)

    detail_items = metrics[3:] or metrics[:3]
    detail_fill = "F4F8FD" if not _is_dark_mode(theme) else theme["panel"]
    _shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 6.44, 3.58, 5.94, 2.80, fill=detail_fill, line=line)
    _textbox(slide, "补充指标", 6.76, 3.86, 1.6, 0.30, 14, title_color, True, font_name=header_font)
    for i, item in enumerate(detail_items[:3]):
        y = 4.30 + i * 0.58
        _shape(slide, MSO_SHAPE.OVAL, 6.80, y + 0.03, 0.20, 0.20, fill=theme["primary"], line=theme["primary"])
        line_text = f"{item.get('label') or '指标'}：{item.get('value') or '-'}"
        if item.get("description"):
            line_text += f"  {item['description']}"
        _textbox(slide, line_text, 7.12, y - 0.02, 4.78, 0.34, 11, body_color, False, font_name=body_font, max_chars=52)
        _progress_bar(slide, 7.12, y + 0.34, 4.64, 0.04, _metric_ratio(item.get("value")), theme, bg="DDEAF6")

def _render_process(slide, slide_data: dict, theme: dict[str, str], header_font: str, body_font: str):
    content = slide_data.get("content") or {}
    title = content.get("title") or slide_data.get("title") or "实施路径"
    _title_bar(slide, title, theme, header_font, content.get("headline") or "")
    columns = _columns_from_slide(slide_data)
    if not columns:
        columns = [{"number": i + 1, "header": f"阶段{i + 1}", "body": []} for i in range(4)]
    columns = columns[:6]
    n = len(columns)
    fill, line, title_color, body_color = _surface_colors(theme)

    if n <= 4:
        left, top, width = 0.92, 2.30, 11.42
        y_line = top + 0.72
        _shape(slide, MSO_SHAPE.RECTANGLE, left, y_line, width, 0.055, fill=theme["primary"], line=theme["primary"])
        step_w = width / max(1, n)
        for i, col in enumerate(columns):
            cx = left + step_w * i + step_w / 2
            _shape(slide, MSO_SHAPE.OVAL, cx - 0.27, y_line - 0.27, 0.54, 0.54, fill=theme["primary"], line=theme["primary"])
            _textbox(slide, str(col.get("number") or i + 1).zfill(2), cx - 0.17, y_line - 0.10, 0.34, 0.18,
                     10, theme["white"], True, PP_ALIGN.CENTER, body_font)
            card_y = y_line + 0.58
            _shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, cx - step_w / 2 + 0.12, card_y, step_w - 0.24, 1.92,
                   fill=fill, line=line)
            _textbox(slide, _clean(col.get("header") or ""), cx - step_w / 2 + 0.34, card_y + 0.22, step_w - 0.68, 0.38,
                     14 if step_w < 3.0 else 16, title_color, True, PP_ALIGN.CENTER, header_font, max_chars=14)
            body = col.get("body") or col.get("intro") or []
            if isinstance(body, str):
                body = [b.strip("-•") for b in body.splitlines() if b.strip()]
            _multi_text(slide, list(body), cx - step_w / 2 + 0.34, card_y + 0.78, step_w - 0.68, 0.90,
                        10 if step_w < 3.0 else 11, body_color, body_font, True, 3,
                        fit_chars=78 if step_w < 3.0 else 105, min_size=10, space_after=3)
            _progress_bar(slide, cx - step_w / 2 + 0.34, card_y + 1.58, step_w - 0.68, 0.05,
                          (i + 1) / max(1, n), theme)
        return

    row_sizes = [3, n - 3]
    positions = _positions_for_rows(row_sizes, 0.82, 1.90, 11.58, 4.82, 0.32, 0.34)
    for i, col in enumerate(columns):
        x, y, card_w, card_h = positions[i]
        _shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, card_w, card_h, fill=fill, line=line)
        num = str(col.get("number") or i + 1).zfill(2)
        _textbox(slide, num, x + 0.22, y + 0.18, 0.52, 0.30, 13, theme["primary"], True, font_name=header_font)
        _textbox(slide, _clean(col.get("header") or ""), x + 0.22, y + 0.55, card_w - 0.44, 0.44,
                 14 if card_w < 3.9 else 16, title_color, True, font_name=header_font, max_chars=15 if card_w < 3.9 else 22)
        _shape(slide, MSO_SHAPE.RECTANGLE, x + 0.22, y + 1.02, min(0.95, card_w - 0.44), 0.035, fill=theme["primary"], line=theme["primary"])
        body = col.get("body") or col.get("intro") or []
        if isinstance(body, str):
            body = [b.strip("-•") for b in body.splitlines() if b.strip()]
        max_items = 3 if card_h < 2.6 else 4
        _multi_text(slide, list(body), x + 0.24, y + 1.22, card_w - 0.48, card_h - 1.38,
                    10 if card_w < 3.9 else 12, body_color, body_font, True, max_items,
                    fit_chars=86 if card_w < 3.9 else 130, min_size=10, space_after=3)

def _render_content(slide, slide_data: dict, theme: dict[str, str], header_font: str, body_font: str):
    content = slide_data.get("content") or {}
    title = content.get("title") or slide_data.get("title") or "内容页"
    headline = content.get("headline") or slide_data.get("headline") or ""
    body = content.get("body") or []
    _title_bar(slide, title, theme, header_font, headline)
    if isinstance(body, str):
        body = [body]
    body = [_clean(x) for x in body if _clean(x)]
    fill, line, title_color, body_color = _surface_colors(theme)

    if not body:
        _shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 0.92, 2.05, 11.45, 4.50, fill=fill, line=line)
        _textbox(slide, "请补充正文内容", 1.18, 3.55, 10.9, 0.55, 18, body_color, False, PP_ALIGN.CENTER, body_font)
        return

    shown = body[:4]
    positions = _positions_for_rows(_content_row_sizes(len(shown)), 0.92, 1.92, 11.42, 4.82, 0.34, 0.34)
    for i, item in enumerate(shown):
        x, y, card_w, card_h = positions[i]
        _shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, card_w, card_h, fill=fill, line=line)
        _shape(slide, MSO_SHAPE.OVAL, x + 0.26, y + 0.26, 0.38, 0.38, fill=theme["primary"], line=theme["primary"])
        _textbox(slide, str(i + 1).zfill(2), x + 0.265, y + 0.315, 0.37, 0.20, 10, theme["white"], True, PP_ALIGN.CENTER, body_font)
        _textbox(slide, item, x + 0.82, y + 0.26, card_w - 1.10, card_h - 0.52,
                 13 if card_w < 6.0 else 15, body_color, False, font_name=body_font,
                 valign=MSO_ANCHOR.MIDDLE, max_chars=95 if card_w < 6.0 else 145)

def _table_from_slide(slide_data: dict) -> dict | None:
    content = slide_data.get("content") or {}
    extras = slide_data.get("extras") or {}
    candidates = []
    for key in ("tables", "table_blocks"):
        value = slide_data.get(key)
        if isinstance(value, list) and value:
            candidates.append(value[0])
        elif isinstance(value, dict):
            candidates.append(value)
    for container in (content, extras, slide_data):
        value = container.get("table") if isinstance(container, dict) else None
        if isinstance(value, dict):
            candidates.append(value)
        value = container.get("tables") if isinstance(container, dict) else None
        if isinstance(value, list) and value:
            candidates.append(value[0])
    for table in candidates:
        headers = table.get("headers") or table.get("columns") or []
        rows = table.get("rows") or []
        if headers and rows:
            return {"headers": [str(x) for x in headers], "rows": rows}
    return None


def _render_table(slide, slide_data: dict, theme: dict[str, str], header_font: str, body_font: str):
    content = slide_data.get("content") or {}
    _title_bar(slide, content.get("title") or slide_data.get("title") or "数据表", theme, header_font, content.get("headline") or "")
    table_data = _table_from_slide(slide_data)
    if not table_data:
        _render_table_notice(slide, slide_data, theme, header_font, body_font)
        return
    headers = table_data["headers"]
    rows = table_data["rows"]
    n_cols = max(1, len(headers))
    # Keep tables readable: 7 data rows per slide, repeated via splitter.
    # A dynamic height avoids the sparse, low-contrast table screenshots that
    # happen when three data rows are stretched across a full slide.
    n_rows = min(7, len(rows)) + 1
    left, top, width = 0.82, 1.82, 11.70
    header_h = 0.56
    body_h = 0.66 if n_cols <= 5 else 0.58
    height = min(4.80, max(2.15, header_h + body_h * max(1, n_rows - 1)))
    bg = _shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, left - 0.14, top - 0.14, width + 0.28, height + 0.30, fill="FFFFFF", line="BCD3EB")
    try:
        bg.fill.transparency = 0
        bg.line.width = Pt(1.15)
    except Exception:
        pass
    table_shape = slide.shapes.add_table(n_rows, n_cols, Inches(left), Inches(top), Inches(width), Inches(height)).table
    for c in range(n_cols):
        table_shape.columns[c].width = Inches(width / n_cols)
    body_h = (height - header_h) / max(1, n_rows - 1)
    for r in range(n_rows):
        table_shape.rows[r].height = Inches(header_h if r == 0 else body_h)
    header_fill = theme.get("panel_2") or theme.get("bg_2") or "163B63"
    grid_color = "D7E5F2"
    body_font_size = 10.5 if n_cols <= 5 else 9.5
    if n_cols >= 7:
        body_font_size = 8.5
    for c, h in enumerate(headers[:n_cols]):
        cell = table_shape.cell(0, c)
        cell.fill.solid(); cell.fill.fore_color.rgb = _hex(header_fill)
        _set_cell_border(cell, "FFFFFF", "500")
        tf = cell.text_frame; tf.clear(); tf.word_wrap = True; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = Inches(0.08); tf.margin_right = Inches(0.08); tf.margin_top = Inches(0.04); tf.margin_bottom = Inches(0.04)
        p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
        run = p.add_run(); run.text = _clean(h); run.font.name = header_font; run.font.size = Pt(12 if n_cols <= 5 else 10.5); run.font.bold = True; run.font.color.rgb = _hex(theme["white"])
    for r, row in enumerate(rows[: n_rows - 1], start=1):
        if not isinstance(row, (list, tuple)):
            row = [row]
        for c in range(n_cols):
            cell = table_shape.cell(r, c)
            cell.fill.solid(); cell.fill.fore_color.rgb = _hex("FFFFFF" if r % 2 else "F1F6FC")
            _set_cell_border(cell, grid_color, "430")
            tf = cell.text_frame; tf.clear(); tf.word_wrap = True; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf.margin_left = Inches(0.10); tf.margin_right = Inches(0.10); tf.margin_top = Inches(0.05); tf.margin_bottom = Inches(0.05)
            p = tf.paragraphs[0]
            if c >= 2 and re.search(r"^\s*[-+]?\d", _clean(row[c] if c < len(row) else "")):
                p.alignment = PP_ALIGN.CENTER
            run = p.add_run(); run.text = _clean(row[c] if c < len(row) else "")
            run.font.name = body_font; run.font.size = Pt(body_font_size); run.font.color.rgb = _hex(theme.get("dark_text", "0B1F35"))
    if len(rows) > n_rows - 1:
        _textbox(slide, f"续页包含剩余 {len(rows) - (n_rows - 1)} 行", 0.95, 6.86, 9.8, 0.24, 8, "365C7D", False, font_name=body_font)


def _normalize_timeline_items(slide_data: dict) -> list[dict[str, str]]:
    items = slide_data.get("timeline") or []
    normalized: list[dict[str, str]] = []
    pat = re.compile(r"Timeline\s*:\s*([^|\]]+)\|\s*([^|\]]+)\|\s*([^\]]+)", re.I)
    for item in items:
        if isinstance(item, dict):
            # Some parser paths pair adjacent [Timeline: ...] lines into one
            # dict.  Parse each value independently so milestones are not merged.
            found = []
            for value in item.values():
                for m in pat.finditer(str(value)):
                    found.append({"date": _clean(m.group(1)), "title": _clean(m.group(2)), "desc": _clean(m.group(3))})
            if found:
                normalized.extend(found)
                continue
            normalized.append({
                "date": _clean(item.get("date") or item.get("period") or ""),
                "title": _clean(item.get("title") or item.get("activity") or ""),
                "desc": _clean(item.get("description") or item.get("desc") or ""),
            })
        else:
            raw = str(item)
            for m in pat.finditer(raw):
                normalized.append({"date": _clean(m.group(1)), "title": _clean(m.group(2)), "desc": _clean(m.group(3))})
    return [x for x in normalized if x.get("date") or x.get("title") or x.get("desc")]


def _render_timeline(slide, slide_data: dict, theme: dict[str, str], header_font: str, body_font: str):
    content = slide_data.get("content") or {}
    _title_bar(slide, content.get("title") or slide_data.get("title") or "实施路线", theme, header_font, content.get("headline") or "")
    items = _normalize_timeline_items(slide_data)
    if not items:
        # fallback to process if timeline parser produced columns instead
        _render_process(slide, slide_data, theme, header_font, body_font)
        return
    items = items[:4]
    left, top, width = 1.00, 3.04, 11.25
    y_line = top + 0.42
    _shape(slide, MSO_SHAPE.RECTANGLE, left, y_line, width, 0.045, fill=theme["primary"], line=theme["primary"])
    step_w = width / max(1, len(items))
    for i, item in enumerate(items):
        cx = left + step_w * i + step_w / 2
        _shape(slide, MSO_SHAPE.OVAL, cx - 0.16, y_line - 0.16, 0.32, 0.32, fill=theme["primary"], line=theme["primary"])
        _shape(slide, MSO_SHAPE.RECTANGLE, cx - 0.012, y_line + 0.16, 0.024, 0.42, fill=theme["primary"], line=theme["primary"])
        _textbox(slide, item.get("date", ""), cx - step_w/2 + 0.08, top - 0.70, step_w - 0.16, 0.34,
                 12, theme.get("dark_text", "0B1F35"), True, PP_ALIGN.CENTER, body_font, max_chars=18)
        # Larger callouts with more whitespace; alternate vertical offset just a bit.
        card_y = y_line + 0.48 if i % 2 == 0 else y_line + 0.74
        _shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, cx - step_w/2 + 0.10, card_y, step_w - 0.20, 1.42, fill="FFFFFF", line=theme["primary"])
        _textbox(slide, item.get("title", ""), cx - step_w/2 + 0.24, card_y + 0.18, step_w - 0.48, 0.30,
                 13, theme.get("dark_text", "0B1F35"), True, PP_ALIGN.CENTER, header_font, max_chars=14)
        if item.get("desc"):
            _textbox(slide, item["desc"], cx - step_w/2 + 0.22, card_y + 0.62, step_w - 0.44, 0.54,
                     10, "365C7D", False, PP_ALIGN.CENTER, body_font, max_chars=40)


def _render_table_notice(slide, slide_data: dict, theme: dict[str, str], header_font: str, body_font: str):
    content = slide_data.get("content") or {}
    _title_bar(slide, content.get("title") or "数据表", theme, header_font)
    _shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 0.9, 2.0, 11.5, 4.6, fill=theme["panel_2"], line=theme["primary"])
    _textbox(slide, "表格内容已进入模板兜底页面，请使用 Markdown 表格或 comparison-tables 结构生成可编辑表格。", 1.25, 3.4, 10.6, 0.8, 18, theme["white"], True, PP_ALIGN.CENTER, body_font)

def should_auto_beautify(slide_data: dict, placeholders: list, template_config: Any = None) -> bool:
    """Return True when the auto-beautify fallback should render the slide."""
    try:
        ab = getattr(template_config, "auto_beautify", None)
        if isinstance(ab, dict) and not ab.get("enabled", False):
            return False
        if template_config is not None and ab is None:
            return False
    except Exception:
        return False

    ct = (slide_data.get("content_type") or "").lower()
    vt = (slide_data.get("visual_type") or "").lower()
    target_ct = {
        "title_slide", "section_divider", "closing", "quote", "thank_you",
        "content", "content_no_image", "deliverables", "story_card",
        "framework", "framework_2col", "framework_3col", "framework_4col", "framework_5col", "framework_cards",
        "comparison", "timeline", "table", "comparison_tables", "table_with_image",
    }
    if ct in target_ct:
        return True
    if any(key in vt for key in ("cards-", "process-", "comparison-", "hero-statement", "quote-hero", "bullets", "kpi", "metric", "dashboard", "data-contrast")):
        return True
    # If the selected template layout has only generic/no content placeholders, use fallback.
    body_like = [p for p in placeholders if p.get("type") in {"BODY", "OBJECT", "CONTENT"}]
    return len(body_like) == 0 and ct not in {"contact"}


def render_auto_beautify(slide, slide_data: dict, template_config: Any = None) -> bool:
    """Render a polished fallback layout. Returns True when it handled the slide."""
    theme = _theme(template_config)
    theme["_style"] = _style(template_config)
    header_font = _font(template_config, "header")
    body_font = _font(template_config, "body")
    _hide_layout_placeholders(slide)
    content = slide_data.get("content") or {}
    _set_hidden_template_title(slide, content.get("title") or slide_data.get("title") or "", header_font)
    _background(slide, theme, slide_data, template_config)

    ct = (slide_data.get("content_type") or "").lower()
    vt = (slide_data.get("visual_type") or "").lower()

    if ct == "title_slide":
        _render_cover(slide, slide_data, theme, header_font, body_font)
    elif "hero-statement" in vt or ct in {"closing", "quote", "section_divider", "thank_you"}:
        _render_hero(slide, slide_data, theme, header_font, body_font)
    elif _is_metric_cards_visual(slide_data):
        _render_metric_cards(slide, slide_data, theme, header_font, body_font)
    elif any(key in vt for key in ("kpi", "dashboard")):
        _render_kpi_dashboard(slide, slide_data, theme, header_font, body_font)
    elif "process-" in vt or ct == "framework":
        _render_process(slide, slide_data, theme, header_font, body_font)
    elif ct == "timeline" or "timeline" in vt:
        _render_timeline(slide, slide_data, theme, header_font, body_font)
    elif _is_comparison_visual(slide_data):
        _render_comparison(slide, slide_data, theme, header_font, body_font)
    elif "cards-" in vt or ct in {"framework_cards", "framework_2col", "framework_3col", "framework_4col", "framework_5col"}:
        _render_cards(slide, slide_data, theme, header_font, body_font)
    elif ct in {"table", "comparison_tables", "table_with_image"}:
        _render_table(slide, slide_data, theme, header_font, body_font)
    else:
        _render_content(slide, slide_data, theme, header_font, body_font)
    return True




