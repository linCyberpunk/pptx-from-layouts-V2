from __future__ import annotations

import json
import os
import re
from pathlib import Path
from typing import Iterable

from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

from . import variants as _variants
from .assets import AssetLibrary, AssetRef
from .model import Card, ChartSpec, ContentBlock, DocumentModel, ImageSpec, Metric, SlidePlan, TableSpec
from .slide_ir import IRDeck, IRElement, Rect


SLIDE_W = 13.333
SLIDE_H = 7.5
EMU_PER_INCH = 914400


DEFAULT_THEME_PARAMS = {
    "mode": "dark",
    "colors": {
        "primary": "4874CB",
        "accent": "30C0B4",
        "warning": "EE822F",
        "danger": "EF4444",
        "background_overlay": "071A2E",
        "footer_overlay": "071A2E",
        "title": "FFFFFF",
        "subtitle": "D8E6F7",
        "body": "0B1F35",
        "muted": "5B708B",
        "panel_fill": "F7FAFF",
        "panel_line": "8BB1EA",
        "card_fill": "FFFFFF",
        "card_line": "C8D9F0",
        "chart_canvas": "FFFFFF",
        "chart_text": "0B1F35",
        "chart_grid": "D8E5F3",
        "table_header": "254F8F",
        "table_zebra": "EEF4FB",
        "table_body": "FFFFFF",
        "table_text": "0B1F35",
        "progress_bg": "DCE8F6",
    },
    "background": {
        "use_template_images": True,
        "overlay_transparency": 92,
        "hero_overlay_transparency": 24,
        "content_overlay_transparency": 96,
        "top_bar_height": 0.08,
        "footer_height": 0.0,
        "title_band_transparency": 18,
        "title_band_fill": "FFFFFF",
        "title_text_color": "0B1F35",
    },
    "panel": {
        "fill": "F7FAFF",
        "line": "8BB1EA",
        "transparency": 3,
        "table_transparency": 0,
        "chart_transparency": 0,
        "image_transparency": 0,
    },
    "card": {
        "fill": "FFFFFF",
        "line": "C8D9F0",
        "transparency": 0,
    },
    "table": {
        "header_height": 0.36,
        "row_height": 0.34,
        "font_size": 8.2,
    },
    "assets": {
        "enabled": True,
        "title_icon_size": 0.36,
        "card_icon_size": 0.28,
    },
}


class PptxRenderer:
    def __init__(self, template_path: Path, config_path: Path | None = None, variant: str | None = None):
        self.template_path = Path(template_path)
        self.config_path = Path(config_path) if config_path else None
        self.variant_name = variant or "default"
        self.config = self._load_config(self.config_path)
        self.theme_params = self._load_theme_params()
        if self.variant_name != "default":
            self.theme_params = self._deep_merge(self.theme_params, _variants.get(self.variant_name))
        self.theme = self.theme_params.get("colors", {})
        brand = self.config.get("brand", {})
        self.header_font = brand.get("header_font", "Microsoft YaHei")
        self.body_font = brand.get("body_font", "Microsoft YaHei")
        self.assets = AssetLibrary.from_project(Path(__file__).resolve().parents[2])

    def render(self, doc: DocumentModel, plans: list[SlidePlan], output_path: Path) -> None:
        output_path = Path(output_path)
        output_path.parent.mkdir(parents=True, exist_ok=True)
        prs = Presentation(str(self.template_path))
        while len(prs.slides) > 0:
            self._delete_slide(prs, 0)
        self._clear_sections(prs)

        for plan in plans:
            layout_index = self._safe_layout_index(prs, self._layout_index(plan))
            slide = prs.slides.add_slide(prs.slide_layouts[layout_index])
            self._hide_placeholders(slide)
            self._render_background(slide, plan.background_kind)
            self._render_plan(slide, plan)
            self._strip_slide_effects(slide)

        self._clear_sections(prs)
        prs.save(str(output_path))

    def render_ir_deck(self, ir: IRDeck, output_path: Path) -> None:
        output_path = Path(output_path)
        output_path.parent.mkdir(parents=True, exist_ok=True)
        prs = Presentation(str(self.template_path))
        while len(prs.slides) > 0:
            self._delete_slide(prs, 0)
        self._clear_sections(prs)

        fallback_index = int(self.config.get("fallback_layout_index", 1))
        for ir_slide in ir.slides:
            slide = prs.slides.add_slide(prs.slide_layouts[self._safe_layout_index(prs, fallback_index)])
            self._hide_placeholders(slide)
            self._render_background(slide, ir_slide.background_kind)
            for element in ir_slide.elements:
                self._render_ir_element(slide, element)
            self._strip_slide_effects(slide)

        self._clear_sections(prs)
        prs.save(str(output_path))

    def regenerate_slides(
        self,
        doc: DocumentModel,
        plans: list[SlidePlan],
        existing_pptx: Path,
        output_path: Path,
        slide_indices: list[int],
    ) -> list[int]:
        """Safely rebuild the deck and report the requested slide indices.

        PPTX package relationships are fragile. Earlier zip-level partial
        replacement could leave stale media/chart relationships on untouched
        slides. This method keeps the public API but performs a full rebuild.
        The cache layer skips rendering entirely when there are no changes.
        """

        targets = sorted({i for i in slide_indices if 0 <= i < len(plans)})
        self.render(doc, plans, output_path)
        return targets or list(range(len(plans)))

    def _render_plan(self, slide, plan: SlidePlan) -> None:
        dispatch = {
            "hero": self._hero,
            "metrics": self._metrics,
            "cards": self._cards,
            "comparison": self._cards,
            "process": self._process,
            "timeline": self._timeline,
            "contrast": self._contrast,
            "chart": self._chart_slide,
            "image": self._image_slide,
            "table": self._table_slide,
            "content": self._content,
        }
        dispatch.get(plan.layout_kind, self._content)(slide, plan)

    def _render_ir_element(self, slide, element: IRElement) -> None:
        rect = element.rect or Rect(0.75, 1.55, 11.8, 5.2)
        x, y, w, h = rect.x, rect.y, rect.w, rect.h
        if element.type == "title":
            self._shape(
                slide,
                MSO_SHAPE.RECTANGLE,
                max(0.35, x - 0.20),
                max(0.12, y - 0.15),
                min(SLIDE_W - max(0.35, x - 0.20) - 0.35, w + 0.55),
                h + 0.22,
                fill=str(self._theme_value("background.title_band_fill", self._color("panel_fill"))),
                line=str(self._theme_value("background.title_band_line", self._color("panel_line"))),
                transparency=self._number("background.title_band_transparency", 8),
            )
            self._text(slide, element.text, x, y, w, h, float(element.style.get("font_size", 22)), color=str(self._theme_value("background.title_text_color", self._color("body"))), bold=True, max_chars=None)
            self._shape(slide, MSO_SHAPE.RECTANGLE, x + 0.02, y + h + 0.08, 1.18, 0.04, fill=self._color("accent"))
            return
        if element.type == "subtitle":
            self._text(slide, element.text, x, y, w, h, float(element.style.get("font_size", 12)), color=self._color("muted"), max_chars=None)
            return
        if element.type == "text":
            self._panel(slide, x, y, w, h)
            if element.text:
                self._text(slide, element.text, x + 0.28, y + 0.25, w - 0.56, min(0.85, h), float(element.style.get("font_size", 13)), color=self._color("body"), bold=True, max_chars=None)
            self._bullets(slide, element.data.get("bullets", []), x + 0.32, y + (1.10 if element.text else 0.32), w - 0.64, h - 0.52, font_size=float(element.style.get("font_size", 12)), color=self._color("body"))
            return
        if element.type == "card":
            self._render_ir_card(slide, element, x, y, w, h)
            return
        if element.type == "metric":
            self._render_ir_metric(slide, element, x, y, w, h)
            return
        if element.type == "chart":
            data = element.data
            self._panel(slide, x - 0.18, y - 0.20, w + 0.36, h + 0.40, transparency=self._number("panel.chart_transparency", 0))
            self._shape(slide, MSO_SHAPE.RECTANGLE, x, y, w, h, fill=self._color("chart_canvas"), line=self._color("card_line"))
            self._add_chart(slide, ChartSpec(chart_type=str(data.get("chart_type") or data.get("type") or "bar"), title=str(data.get("title") or ""), categories=list(data.get("categories", [])), series=list(data.get("series", []))), x + 0.12, y + 0.16, w - 0.24, h - 0.28)
            return
        if element.type == "table":
            data = element.data
            self._panel(slide, x - 0.18, y - 0.20, w + 0.36, h + 0.40, transparency=self._number("panel.table_transparency", 0))
            self._add_table(slide, TableSpec(headers=list(data.get("headers", [])), rows=list(data.get("rows", [])), summary=data.get("summary")), x, y, w, h)
            return
        if element.type == "image":
            data = element.data
            self._panel(slide, x - 0.18, y - 0.20, w + 0.36, h + 0.40, transparency=self._number("panel.image_transparency", 0))
            self._insert_image(slide, ImageSpec(path=str(data.get("path") or ""), role=str(data.get("role") or "right"), caption=str(data.get("caption") or "")), x, y, w, h)

    def _render_ir_card(self, slide, element: IRElement, x: float, y: float, w: float, h: float) -> None:
        data = element.data
        self._card_bg(slide, x, y, w, h)
        self._text(slide, str(data.get("title") or ""), x + 0.32, y + 0.25, w - 0.64, 0.42, 13.0, color=self._color("body"), bold=True, max_chars=None)
        self._bullets(slide, [str(item) for item in data.get("bullets", [])], x + 0.32, y + 0.86, w - 0.64, h - 1.05, font_size=9.7, color=self._color("body"))

    def _render_ir_metric(self, slide, element: IRElement, x: float, y: float, w: float, h: float) -> None:
        data = element.data
        self._card_bg(slide, x, y, w, h)
        label = str(data.get("label") or data.get("title") or "")
        value = str(data.get("value") or "")
        note = str(data.get("note") or "")
        self._text(slide, label, x + 0.28, y + 0.22, w - 0.56, 0.34, 11.5, color=self._color("muted"), bold=True, max_chars=None)
        self._text(slide, value, x + 0.28, y + 0.72, w - 0.56, 0.66, 25, color=self._color("primary"), bold=True, max_chars=None)
        if note:
            self._text(slide, note, x + 0.28, y + 1.42, w - 0.56, 0.35, 9.5, color=self._color("muted"), max_chars=None)
        self._progress(slide, x + 0.28, y + h - 0.35, w - 0.56, 0.075, self._metric_ratio(value))

    def _render_background(self, slide, kind: str) -> None:
        has_template_background = False
        if self._theme_value("background.use_template_images", True):
            bg = self.config.get("auto_beautify", {}).get("background_images", {})
            path = self._resolve_asset(bg.get(kind) or bg.get("default"))
            if path and path.exists():
                slide.shapes.add_picture(str(path), Inches(0), Inches(0), width=Inches(SLIDE_W), height=Inches(SLIDE_H))
                has_template_background = True
            else:
                self._shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, SLIDE_W, SLIDE_H, fill=self._color("background_overlay"))
        else:
            self._shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, SLIDE_W, SLIDE_H, fill=self._color("background_overlay"))

        overlay_alpha = self._background_overlay_transparency(kind) if has_template_background else 100
        if overlay_alpha < 99:
            self._shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, SLIDE_W, SLIDE_H, fill=self._color("background_overlay"), transparency=overlay_alpha)
        top_h = self._number("background.top_bar_height", 0.08)
        if top_h:
            self._shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, SLIDE_W, top_h, fill=self._color("primary"))

    def _hero(self, slide, plan: SlidePlan) -> None:
        s = plan.slide
        self._title_icon(slide, plan, 11.95, 0.52)
        self._shape(slide, MSO_SHAPE.RECTANGLE, 0.82, 1.22, 0.08, 2.85, fill=self._color("accent"))
        self._text(slide, s.title, 1.08, 1.18, 10.5, 0.95, 32, color=self._color("title"), bold=True, max_chars=36)
        statement = self._primary_text(s) or s.subtitle or "Executive update"
        self._text(slide, statement, 1.1, 2.52, 9.9, 1.3, 23, color=self._color("subtitle"), bold=True, max_chars=92)
        self._asset_strip(slide, plan, 1.1, 4.38)

    def _metrics(self, slide, plan: SlidePlan) -> None:
        s = plan.slide
        self._title(slide, plan)
        metrics = self._metrics_from_blocks(s.blocks) or [Metric("Metric", "0")]
        n = min(6, len(metrics))
        cols = 3 if n >= 3 else n
        rows = 2 if n > 3 else 1
        for idx, (metric, pos) in enumerate(zip(metrics[:n], self._grid(0.74, 1.58, 11.85, 4.92, cols, rows, 0.30, 0.32))):
            x, y, w, h = pos
            self._card_bg(slide, x, y, w, h)
            self._insert_asset(slide, self._asset_for_index(plan, idx), x + w - 0.54, y + 0.20, 0.30, 0.30)
            self._text(slide, metric.label, x + 0.28, y + 0.22, w - 0.92, 0.34, 11.5, color=self._color("muted"), bold=True, max_chars=22)
            self._text(slide, metric.value, x + 0.28, y + 0.72, w - 0.56, 0.66, 25, color=self._color("primary"), bold=True, max_chars=15)
            if metric.note:
                self._text(slide, metric.note, x + 0.28, y + 1.42, w - 0.56, 0.35, 9.5, color=self._color("muted"), max_chars=44)
            self._progress(slide, x + 0.28, y + h - 0.35, w - 0.56, 0.075, self._metric_ratio(metric.value))

    def _cards(self, slide, plan: SlidePlan) -> None:
        s = plan.slide
        self._title(slide, plan)
        cards = self._cards_from_blocks(s.blocks)
        if not cards:
            cards = [Card(title=item) for item in self._bullets_from_blocks(s.blocks)]
        if not cards:
            cards = [Card(title=self._primary_text(s) or "Key point")]
        n = min(6, len(cards))
        cols, rows = (2, 2) if n == 4 else (3 if n >= 3 else n, 2 if n > 3 else 1)
        for idx, (card, pos) in enumerate(zip(cards[:n], self._grid(0.74, 1.58, 11.85, 4.92, cols, rows, 0.30, 0.32))):
            x, y, w, h = pos
            self._card_bg(slide, x, y, w, h)
            self._insert_asset(slide, self.assets.get(card.icon) if card.icon else self._asset_for_index(plan, idx), x + 0.25, y + 0.20, 0.30, 0.30)
            self._text(slide, card.title, x + 0.66, y + 0.18, w - 0.90, 0.40, 13.2, color=self._color("body"), bold=True, max_chars=24)
            self._bullets(slide, card.bullets[:4], x + 0.32, y + 0.78, w - 0.64, h - 1.0, font_size=9.7, color=self._color("body"))

    def _process(self, slide, plan: SlidePlan) -> None:
        s = plan.slide
        self._title(slide, plan)
        cards = self._cards_from_blocks(s.blocks) or [Card(title=item) for item in self._bullets_from_blocks(s.blocks)]
        cards = cards[:5] or [Card("Step 1"), Card("Step 2"), Card("Step 3")]
        y = 2.05
        gap = 0.22
        w = (11.7 - gap * (len(cards) - 1)) / len(cards)
        for idx, card in enumerate(cards):
            x = 0.82 + idx * (w + gap)
            self._card_bg(slide, x, y, w, 3.65)
            if idx < len(cards) - 1:
                self._shape(slide, MSO_SHAPE.RECTANGLE, x + w - 0.03, y + 1.62, gap + 0.06, 0.05, fill=self._color("accent"))
            self._shape(slide, MSO_SHAPE.OVAL, x + 0.24, y + 0.30, 0.44, 0.44, fill=self._color("primary"))
            self._text(slide, str(idx + 1), x + 0.24, y + 0.36, 0.44, 0.28, 12, color="FFFFFF", bold=True, align=PP_ALIGN.CENTER)
            self._insert_asset(slide, self._asset_for_index(plan, idx), x + w - 0.52, y + 0.33, 0.28, 0.28)
            self._text(slide, card.title, x + 0.28, y + 0.95, w - 0.56, 0.48, 12.5, color=self._color("body"), bold=True, max_chars=18)
            self._bullets(slide, card.bullets[:3], x + 0.30, y + 1.58, w - 0.6, 1.6, font_size=8.8, color=self._color("body"))

    def _timeline(self, slide, plan: SlidePlan) -> None:
        s = plan.slide
        self._title(slide, plan)
        items = self._cards_from_blocks(s.blocks) or [Card(title=b) for b in self._bullets_from_blocks(s.blocks)]
        items = items[:6] or [Card("Milestone 1"), Card("Milestone 2"), Card("Milestone 3")]
        base_y = 3.78
        self._panel(slide, 0.78, 1.65, 11.75, 4.85)
        self._shape(slide, MSO_SHAPE.RECTANGLE, 1.25, base_y, 10.85, 0.055, fill=self._color("primary"))
        step = 10.25 / max(1, len(items) - 1)
        for idx, card in enumerate(items):
            x = 1.25 + idx * step
            self._shape(slide, MSO_SHAPE.OVAL, x - 0.18, base_y - 0.18, 0.36, 0.36, fill=self._color("accent" if idx % 2 else "primary"))
            label_y = 2.05 if idx % 2 == 0 else 4.25
            self._insert_asset(slide, self._asset_for_index(plan, idx), x - 0.15, label_y, 0.30, 0.30)
            self._text(slide, card.title, x - 0.85, label_y + 0.38, 1.7, 0.44, 10.5, color=self._color("body"), bold=True, align=PP_ALIGN.CENTER, max_chars=18)
            if card.bullets:
                self._text(slide, card.bullets[0], x - 0.95, label_y + 0.86, 1.9, 0.55, 8.2, color=self._color("muted"), align=PP_ALIGN.CENTER, max_chars=36)

    def _contrast(self, slide, plan: SlidePlan) -> None:
        s = plan.slide
        self._title(slide, plan)
        metrics = self._metrics_from_blocks(s.blocks)
        cards = self._cards_from_blocks(s.blocks)
        left = metrics[0] if metrics else Metric(cards[0].title if cards else "Current", "Now", cards[0].bullets[0] if cards and cards[0].bullets else "")
        right = metrics[1] if len(metrics) > 1 else Metric(cards[1].title if len(cards) > 1 else "Target", "Next", cards[1].bullets[0] if len(cards) > 1 and cards[1].bullets else "")
        for idx, (metric, x) in enumerate([(left, 0.82), (right, 7.03)]):
            self._card_bg(slide, x, 1.72, 5.45, 4.70)
            self._insert_asset(slide, self._asset_for_index(plan, idx), x + 4.82, 1.98, 0.32, 0.32)
            self._text(slide, metric.label, x + 0.35, 2.0, 4.5, 0.42, 14, color=self._color("muted"), bold=True)
            self._text(slide, metric.value, x + 0.35, 2.70, 4.8, 0.9, 34, color=self._color("primary"), bold=True, max_chars=16)
            self._text(slide, metric.note, x + 0.35, 4.05, 4.65, 1.1, 11, color=self._color("body"), max_chars=96)
        self._shape(slide, MSO_SHAPE.OVAL, 6.28, 3.47, 0.58, 0.58, fill=self._color("accent"))
        self._text(slide, "VS", 6.28, 3.55, 0.58, 0.30, 12, color="FFFFFF", bold=True, align=PP_ALIGN.CENTER)

    def _chart_slide(self, slide, plan: SlidePlan) -> None:
        s = plan.slide
        self._title(slide, plan)
        chart = self._first_chart(s.blocks)
        if not chart:
            self._empty_state(slide, "Chart data missing")
            return
        self._panel(slide, 0.70, 1.46, 11.95, 5.22, transparency=self._number("panel.chart_transparency", 0))
        self._insert_asset(slide, self._asset_for_index(plan, 0), 11.88, 1.70, 0.34, 0.34)
        self._shape(slide, MSO_SHAPE.RECTANGLE, 0.98, 1.78, 11.35, 4.58, fill=self._color("chart_canvas"), line=self._color("card_line"))
        self._add_chart(slide, chart, 1.12, 1.94, 11.05, 4.25)

    def _image_slide(self, slide, plan: SlidePlan) -> None:
        s = plan.slide
        self._title(slide, plan)
        image = self._first_image(s.blocks)
        bullets = self._bullets_from_blocks(s.blocks)
        text = self._primary_text(s)
        if image and image.role in {"full", "hero"}:
            self._panel(slide, 0.75, 1.42, 11.85, 5.30, transparency=self._number("panel.image_transparency", 0))
            self._insert_image(slide, image, 0.98, 1.68, 11.4, 4.72)
            return
        self._panel(slide, 0.76, 1.60, 5.45, 4.95)
        if text:
            self._text(slide, text, 1.02, 1.90, 4.92, 0.82, 14, color=self._color("body"), bold=True, max_chars=90)
        self._bullets(slide, bullets, 1.02, 2.85 if text else 1.92, 4.92, 3.25, font_size=11, color=self._color("body"))
        self._panel(slide, 6.46, 1.60, 6.10, 4.95, transparency=self._number("panel.image_transparency", 0))
        if image:
            self._insert_image(slide, image, 6.72, 1.86, 5.58, 4.10)

    def _table_slide(self, slide, plan: SlidePlan) -> None:
        s = plan.slide
        self._title(slide, plan)
        table = self._first_table(s.blocks)
        if not table:
            self._empty_state(slide, "Table data missing")
            return
        table_h = min(4.35, self._table_height(table))
        panel_h = table_h + 0.78
        panel_y = 1.56
        self._panel(slide, 0.70, panel_y, 11.95, panel_h, transparency=self._number("panel.table_transparency", 0))
        self._insert_asset(slide, self._asset_for_index(plan, 0), 11.88, panel_y + 0.17, 0.34, 0.34)
        self._add_table(slide, table, 0.98, panel_y + 0.48, 11.38, table_h)

    def _content(self, slide, plan: SlidePlan) -> None:
        s = plan.slide
        self._title(slide, plan)
        text = self._primary_text(s)
        bullets = self._bullets_from_blocks(s.blocks)
        self._panel(slide, 0.76, 1.62, 11.75, 4.86)
        if text:
            self._text(slide, text, 1.04, 1.92, 10.95, 0.88, 16, color=self._color("body"), bold=True, max_chars=120)
        self._bullets(slide, bullets, 1.05, 2.92 if text else 1.94, 10.8, 3.2, font_size=12.3, color=self._color("body"))
        self._asset_strip(slide, plan, 1.02, 5.88)

    def _title(self, slide, plan: SlidePlan) -> None:
        self._shape(
            slide,
            MSO_SHAPE.RECTANGLE,
            0.52,
            0.33,
            11.35,
            0.86,
            fill=str(self._theme_value("background.title_band_fill", self._color("panel_fill"))),
            line=str(self._theme_value("background.title_band_line", self._color("panel_line"))),
            transparency=self._number("background.title_band_transparency", 18),
        )
        self._text(
            slide,
            plan.slide.title,
            0.72,
            0.50,
            10.65,
            0.56,
            22,
            color=str(self._theme_value("background.title_text_color", self._color("body"))),
            bold=True,
            max_chars=36,
        )
        self._shape(slide, MSO_SHAPE.RECTANGLE, 0.74, 1.20, 1.22, 0.04, fill=self._color("accent"))
        self._title_icon(slide, plan, 11.78, 0.50)

    def _title_icon(self, slide, plan: SlidePlan, x: float, y: float) -> None:
        if not self._theme_value("assets.enabled", True):
            return
        asset = self._asset_for_index(plan, 0)
        self._insert_asset(slide, asset, x, y, self._number("assets.title_icon_size", 0.36), self._number("assets.title_icon_size", 0.36))

    def _asset_strip(self, slide, plan: SlidePlan, x: float, y: float) -> None:
        refs = self.assets.choose(plan.assets, visual=plan.visual, limit=4)
        for idx, ref in enumerate(refs):
            self._insert_asset(slide, ref, x + idx * 0.48, y, 0.34, 0.34)

    def _asset_for_index(self, plan: SlidePlan, index: int) -> AssetRef:
        refs = self.assets.choose(plan.assets, visual=plan.visual, limit=max(1, index + 1))
        if not refs:
            return self.assets.get("insight")
        return refs[index % len(refs)]

    def _insert_asset(self, slide, asset: AssetRef | None, x: float, y: float, w: float, h: float) -> None:
        if not asset or not asset.raster or not asset.raster.exists() or not self._theme_value("assets.enabled", True):
            return
        slide.shapes.add_picture(str(asset.raster), Inches(x), Inches(y), width=Inches(w), height=Inches(h))

    def _add_chart(self, slide, spec: ChartSpec, x: float, y: float, w: float, h: float) -> None:
        data = CategoryChartData()
        data.categories = spec.categories
        for series in spec.series:
            values = list(series.get("values", []))
            values = values[: len(spec.categories)] + [0] * max(0, len(spec.categories) - len(values))
            data.add_series(series.get("name", "Series"), values)
        chart_type = {
            "bar": XL_CHART_TYPE.COLUMN_CLUSTERED,
            "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
            "line": XL_CHART_TYPE.LINE_MARKERS,
            "pie": XL_CHART_TYPE.PIE,
            "doughnut": XL_CHART_TYPE.DOUGHNUT,
        }.get(spec.chart_type.lower(), XL_CHART_TYPE.COLUMN_CLUSTERED)
        frame = slide.shapes.add_chart(chart_type, Inches(x), Inches(y), Inches(w), Inches(h), data)
        chart = frame.chart
        chart.has_title = bool(spec.title)
        if spec.title:
            chart.chart_title.text_frame.text = spec.title
            self._style_text_frame(chart.chart_title.text_frame, self._color("chart_text"), 12, True)
        chart.has_legend = len(spec.series) > 1
        if chart.has_legend:
            chart.legend.position = XL_LEGEND_POSITION.BOTTOM
            chart.legend.include_in_layout = False
            chart.legend.font.color.rgb = self._rgb(self._color("chart_text"))
            chart.legend.font.size = Pt(8.5)
        if chart_type not in {XL_CHART_TYPE.PIE, XL_CHART_TYPE.DOUGHNUT}:
            self._style_chart_axes(chart)

    def _insert_image(self, slide, image: ImageSpec, x: float, y: float, w: float, h: float) -> None:
        path = self._resolve_user_path(image.path)
        if not path or not path.exists():
            self._text(slide, f"Image missing: {image.path}", x, y + h / 2 - 0.2, w, 0.4, 12, color=self._color("danger"), align=PP_ALIGN.CENTER)
            return
        px, py, pw, ph = self._fit_image(path, x, y, w, h - (0.32 if image.caption else 0))
        slide.shapes.add_picture(str(path), Inches(px), Inches(py), width=Inches(pw), height=Inches(ph))
        if image.caption:
            self._text(slide, image.caption, x + 0.10, y + h - 0.34, w - 0.20, 0.24, 8.8, color=self._color("muted"), align=PP_ALIGN.CENTER, max_chars=80)

    def _add_table(self, slide, spec: TableSpec, x: float, y: float, w: float, h: float) -> None:
        rows = spec.rows[:10]
        if spec.summary:
            rows.append(spec.summary)
        row_count = max(1, len(rows) + 1)
        col_count = max(1, len(spec.headers))
        header_h = self._number("table.header_height", 0.36)
        body_h = min(self._number("table.row_height", 0.34), max(0.25, (h - header_h) / max(1, row_count - 1)))
        table_h = header_h + body_h * max(1, row_count - 1)
        table = slide.shapes.add_table(row_count, col_count, Inches(x), Inches(y), Inches(w), Inches(table_h)).table
        table.rows[0].height = Inches(header_h)
        for c in range(col_count):
            table.columns[c].width = Inches(w / col_count)
            cell = table.cell(0, c)
            cell.fill.solid()
            cell.fill.fore_color.rgb = self._rgb(self._color("table_header"))
            self._cell_text(cell, spec.headers[c] if c < len(spec.headers) else "", 8.5, "FFFFFF", bold=True, align=PP_ALIGN.CENTER)
        for r, row in enumerate(rows, 1):
            table.rows[r].height = Inches(body_h)
            for c in range(col_count):
                cell = table.cell(r, c)
                cell.fill.solid()
                cell.fill.fore_color.rgb = self._rgb(self._color("table_zebra") if r % 2 == 0 else self._color("table_body"))
                value = row[c] if c < len(row) else ""
                align = PP_ALIGN.RIGHT if c > 0 and re.search(r"[-+]?\d", str(value)) else PP_ALIGN.LEFT
                self._cell_text(cell, str(value), self._number("table.font_size", 8.2), self._color("table_text"), align=align)

    def _table_height(self, spec: TableSpec) -> float:
        body_rows = min(10, len(spec.rows)) + (1 if spec.summary else 0)
        return self._number("table.header_height", 0.36) + self._number("table.row_height", 0.34) * max(1, body_rows)

    def _text(self, slide, text: str, x: float, y: float, w: float, h: float, font_size: float,
              color: str = "0B1F35", bold: bool = False, align=PP_ALIGN.LEFT, max_chars: int | None = None):
        text = self._limit(text, max_chars) if max_chars else str(text or "")
        box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = box.text_frame
        tf.clear()
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.TOP
        tf.margin_left = Inches(0.03)
        tf.margin_right = Inches(0.03)
        tf.margin_top = Inches(0.01)
        tf.margin_bottom = Inches(0.01)
        p = tf.paragraphs[0]
        p.alignment = align
        run = p.add_run()
        run.text = text
        run.font.name = self.header_font if bold else self.body_font
        run.font.size = Pt(font_size)
        run.font.bold = bold
        run.font.color.rgb = self._rgb(color)
        return box

    def _bullets(self, slide, bullets: Iterable[str], x: float, y: float, w: float, h: float,
                 font_size: float = 11, color: str = "0B1F35") -> None:
        items = [str(item).strip() for item in bullets if str(item).strip()]
        if not items:
            return
        box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = box.text_frame
        tf.clear()
        tf.word_wrap = True
        tf.margin_left = Inches(0.03)
        tf.margin_right = Inches(0.03)
        for idx, item in enumerate(items[:8]):
            p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
            p.level = 0
            p.space_after = Pt(3)
            run = p.add_run()
            run.text = f"- {self._limit(item, 58)}"
            run.font.name = self.body_font
            run.font.size = Pt(font_size)
            run.font.color.rgb = self._rgb(color)

    def _cell_text(self, cell, text: str, size: float, color: str, bold: bool = False, align=PP_ALIGN.LEFT) -> None:
        tf = cell.text_frame
        tf.clear()
        tf.word_wrap = True
        cell.margin_left = Inches(0.05)
        cell.margin_right = Inches(0.05)
        cell.margin_top = Inches(0.01)
        cell.margin_bottom = Inches(0.01)
        p = tf.paragraphs[0]
        p.alignment = align
        run = p.add_run()
        run.text = self._limit(text, 42)
        run.font.name = self.body_font
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.color.rgb = self._rgb(color)

    def _card_bg(self, slide, x: float, y: float, w: float, h: float) -> None:
        shp = self._shape(
            slide,
            MSO_SHAPE.RECTANGLE,
            x,
            y,
            w,
            h,
            fill=self._theme_value("card.fill", self._color("card_fill")),
            line=self._theme_value("card.line", self._color("card_line")),
            transparency=self._number("card.transparency", 0),
        )
        shp.line.width = Pt(0.75)

    def _panel(self, slide, x: float, y: float, w: float, h: float, transparency: float | None = None) -> None:
        self._shape(
            slide,
            MSO_SHAPE.RECTANGLE,
            x,
            y,
            w,
            h,
            fill=self._theme_value("panel.fill", self._color("panel_fill")),
            line=self._theme_value("panel.line", self._color("panel_line")),
            transparency=self._number("panel.transparency", 3) if transparency is None else transparency,
        )

    def _shape(self, slide, shape_type, x: float, y: float, w: float, h: float,
               fill: str, line: str | None = None, transparency: float = 0):
        shp = slide.shapes.add_shape(shape_type, Inches(x), Inches(y), Inches(w), Inches(h))
        shp.fill.solid()
        shp.fill.fore_color.rgb = self._rgb(fill)
        self._set_fill_transparency(shp, transparency)
        if line:
            shp.line.color.rgb = self._rgb(line)
            shp.line.width = Pt(0.7)
        else:
            shp.line.fill.background()
        self._strip_shape_effects(shp)
        return shp

    def _set_fill_transparency(self, shape, transparency: float) -> None:
        """Write DrawingML alpha because python-pptx has no public fill transparency API."""

        value = max(0.0, min(100.0, float(transparency or 0)))
        if value <= 0:
            return
        try:
            srgb = shape._element.spPr.find(qn("a:solidFill")).find(qn("a:srgbClr"))
        except AttributeError:
            return
        for child in list(srgb):
            if child.tag == qn("a:alpha"):
                srgb.remove(child)
        alpha = OxmlElement("a:alpha")
        alpha.set("val", str(int(round((100.0 - value) * 1000))))
        srgb.append(alpha)

    def _progress(self, slide, x: float, y: float, w: float, h: float, ratio: float) -> None:
        self._shape(slide, MSO_SHAPE.RECTANGLE, x, y, w, h, fill=self._color("progress_bg"))
        self._shape(slide, MSO_SHAPE.RECTANGLE, x, y, max(0.06, w * ratio), h, fill=self._color("accent"))

    def _empty_state(self, slide, text: str) -> None:
        self._panel(slide, 0.9, 2.25, 11.5, 2.3)
        self._text(slide, text, 1.2, 3.08, 10.9, 0.4, 16, color=self._color("muted"), align=PP_ALIGN.CENTER)

    def _style_text_frame(self, text_frame, color: str, size: float | None = None, bold: bool | None = None) -> None:
        for paragraph in text_frame.paragraphs:
            for run in paragraph.runs:
                run.font.color.rgb = self._rgb(color)
                if size is not None:
                    run.font.size = Pt(size)
                if bold is not None:
                    run.font.bold = bold

    def _style_chart_axes(self, chart) -> None:
        for axis_name in ("category_axis", "value_axis"):
            try:
                axis = getattr(chart, axis_name)
                axis.tick_labels.font.color.rgb = self._rgb(self._color("chart_text"))
                axis.tick_labels.font.size = Pt(8)
                if axis_name == "value_axis":
                    axis.has_major_gridlines = True
                    axis.major_gridlines.format.line.color.rgb = self._rgb(self._color("chart_grid"))
            except Exception:
                continue

    def _metrics_from_blocks(self, blocks: list[ContentBlock]) -> list[Metric]:
        out: list[Metric] = []
        for block in blocks:
            out.extend(block.metrics)
            for card in block.cards:
                if card.metric:
                    out.append(card.metric)
        return out

    def _cards_from_blocks(self, blocks: list[ContentBlock]) -> list[Card]:
        cards: list[Card] = []
        for block in blocks:
            cards.extend(block.cards)
        return cards

    def _bullets_from_blocks(self, blocks: list[ContentBlock]) -> list[str]:
        bullets: list[str] = []
        for block in blocks:
            bullets.extend(block.bullets)
            if block.text and "\n" not in block.text:
                bullets.append(block.text)
        return bullets

    def _primary_text(self, slide) -> str:
        for block in slide.blocks:
            if block.type == "text" and block.text:
                return block.text
        return ""

    def _first_chart(self, blocks: list[ContentBlock]) -> ChartSpec | None:
        return next((block.chart for block in blocks if block.chart), None)

    def _first_table(self, blocks: list[ContentBlock]) -> TableSpec | None:
        return next((block.table for block in blocks if block.table), None)

    def _first_image(self, blocks: list[ContentBlock]) -> ImageSpec | None:
        return next((block.image for block in blocks if block.image), None)

    def _grid(self, x: float, y: float, w: float, h: float, cols: int, rows: int, gap_x: float, gap_y: float):
        cols = max(1, cols)
        rows = max(1, rows)
        cell_w = (w - gap_x * (cols - 1)) / cols
        cell_h = (h - gap_y * (rows - 1)) / rows
        return [(x + c * (cell_w + gap_x), y + r * (cell_h + gap_y), cell_w, cell_h) for r in range(rows) for c in range(cols)]

    def _metric_ratio(self, value: str) -> float:
        match = re.search(r"([-+]?\d+(?:\.\d+)?)\s*%", str(value))
        if match:
            return max(0.04, min(1.0, float(match.group(1)) / 100.0))
        match = re.search(r"([-+]?\d+(?:\.\d+)?)", str(value))
        if not match:
            return 0.55
        return max(0.12, min(0.94, float(match.group(1)) / 120.0))

    def _fit_image(self, path: Path, x: float, y: float, w: float, h: float) -> tuple[float, float, float, float]:
        try:
            with Image.open(path) as im:
                iw, ih = im.size
            ratio = min(w / max(1, iw), h / max(1, ih))
            fit_w = iw * ratio
            fit_h = ih * ratio
            return x + (w - fit_w) / 2, y + (h - fit_h) / 2, fit_w, fit_h
        except Exception:
            return x, y, w, h

    def _load_config(self, config_path: Path | None) -> dict:
        if config_path and config_path.exists():
            return json.loads(config_path.read_text(encoding="utf-8-sig"))
        return {}

    def _load_theme_params(self) -> dict:
        params = self._deep_merge(DEFAULT_THEME_PARAMS, {})
        for candidate in self._theme_candidates():
            if candidate.exists():
                params = self._deep_merge(params, json.loads(candidate.read_text(encoding="utf-8-sig")))
                break
        return self._deep_merge(params, self._theme_from_config())

    def _theme_from_config(self) -> dict:
        auto = self.config.get("auto_beautify", {})
        theme = auto.get("theme", {})
        if not theme:
            return {"background": auto.get("background", {})} if isinstance(auto.get("background"), dict) else {}
        primary = theme.get("primary", "4874CB")
        accent = theme.get("accent") or theme.get("cyan") or "30C0B4"
        dark_text = theme.get("dark_text", "0B1F35")
        panel = theme.get("panel", "F7FAFF")
        out = {
            "colors": {
                "primary": primary,
                "accent": accent,
                "warning": theme.get("accent", "EE822F"),
                "background_overlay": theme.get("bg", "071A2E"),
                "footer_overlay": theme.get("bg_2", "071A2E"),
                "title": "FFFFFF",
                "subtitle": theme.get("muted", "D8E6F7"),
                "body": dark_text,
                "muted": "5B708B",
                "panel_fill": panel,
                "panel_line": primary,
                "card_fill": "FFFFFF",
                "card_line": "C8D9F0",
                "table_header": primary,
            },
            "panel": {"fill": panel, "line": primary},
            "card": {"line": "C8D9F0"},
        }
        if isinstance(auto.get("background"), dict):
            out["background"] = auto["background"]
        return out

    def _background_overlay_transparency(self, kind: str) -> float:
        base = self._number("background.overlay_transparency", 92)
        if kind in {"cover", "section", "closing"}:
            return self._number("background.hero_overlay_transparency", base)
        return self._number("background.content_overlay_transparency", base)

    def _theme_candidates(self) -> list[Path]:
        if not self.config_path:
            return []
        raw = self.config.get("style", {}).get("theme_path")
        if not raw:
            theme_candidate = self.config_path.with_suffix(".theme.json")
            return [theme_candidate]
        path = Path(os.path.expandvars(str(raw))).expanduser()
        return [path if path.is_absolute() else (self.config_path.parent / path).resolve()]

    def _layout_index(self, plan: SlidePlan) -> int:
        mappings = self.config.get("layout_mappings", {})
        candidates = {
            "hero": ["title_centered", "title_cover"],
            "cards": ["column_3", "column_2", "content_centered"],
            "comparison": ["column_2", "content_centered"],
            "process": ["content_centered", "column_3"],
            "timeline": ["content_centered"],
            "contrast": ["column_2", "content_centered"],
            "chart": ["content_centered", "content_with_image"],
            "image": ["content_with_image", "content_centered"],
            "table": ["content_centered"],
        }.get(plan.layout_kind, ["content_centered"])
        for key in candidates:
            if key in mappings:
                return int(mappings[key].get("layout_index", 1))
        return int(self.config.get("fallback_layout_index", 1))

    def _safe_layout_index(self, prs, index: int) -> int:
        count = len(prs.slide_layouts)
        if count <= 0:
            return 0
        if 0 <= index < count:
            return index
        fallback = int(self.config.get("fallback_layout_index", 0))
        return fallback if 0 <= fallback < count else min(1, count - 1)

    def _resolve_asset(self, raw: str | None) -> Path | None:
        if not raw:
            return None
        path = Path(os.path.expandvars(str(raw))).expanduser()
        if path.is_absolute():
            return path
        roots = [Path.cwd()]
        if self.config_path:
            roots.append(self.config_path.parent)
        roots.append(Path(__file__).resolve().parents[2])
        for root in roots:
            candidate = root / path
            if candidate.exists():
                return candidate
        return roots[-1] / path

    def _resolve_user_path(self, raw: str | None) -> Path | None:
        if not raw:
            return None
        path = Path(os.path.expandvars(str(raw))).expanduser()
        if path.is_absolute():
            return path
        roots = [Path.cwd()]
        if self.config_path:
            roots.append(self.config_path.parent)
        roots.append(Path(__file__).resolve().parents[2])
        for root in roots:
            candidate = root / path
            if candidate.exists():
                return candidate
        return roots[0] / path

    def _color(self, name: str, default: str = "000000") -> str:
        return str(self.theme.get(name) or default)

    def _number(self, path: str, default: float) -> float:
        value = self._theme_value(path, default)
        try:
            return float(value)
        except (TypeError, ValueError):
            return default

    def _theme_value(self, path: str, default=None):
        current = self.theme_params
        for part in path.split("."):
            if not isinstance(current, dict) or part not in current:
                return default
            current = current[part]
        return current

    def _rgb(self, value: str) -> RGBColor:
        value = str(value or "000000").strip().lstrip("#")
        if len(value) != 6:
            value = "000000"
        return RGBColor(int(value[0:2], 16), int(value[2:4], 16), int(value[4:6], 16))

    def _deep_merge(self, base: dict, override: dict) -> dict:
        merged = {}
        for key, value in base.items():
            merged[key] = self._deep_merge(value, {}) if isinstance(value, dict) else value
        for key, value in override.items():
            if isinstance(value, dict) and isinstance(merged.get(key), dict):
                merged[key] = self._deep_merge(merged[key], value)
            else:
                merged[key] = value
        return merged

    def _limit(self, text: str, max_chars: int | None) -> str:
        text = str(text or "").strip()
        if not max_chars or len(text) <= max_chars:
            return text
        return text[: max_chars - 1].rstrip("，。；、,. ;") + "…"

    def _strip_shape_effects(self, shape) -> None:
        try:
            sp_pr = shape._element.spPr
        except Exception:
            return
        for child in list(sp_pr):
            tag = str(child.tag)
            if tag.endswith("effectLst") or tag.endswith("effectDag"):
                sp_pr.remove(child)
        try:
            shape.shadow.inherit = False
        except Exception:
            pass

    def _strip_slide_effects(self, slide) -> None:
        for node in list(slide._element.iter()):
            tag = str(node.tag)
            if tag.endswith(("effectLst", "effectDag", "outerShdw", "reflection")):
                parent = node.getparent()
                if parent is not None:
                    parent.remove(node)

    def _delete_slide(self, prs, index: int) -> None:
        r_id = prs.slides._sldIdLst[index].rId
        prs.part.drop_rel(r_id)
        del prs.slides._sldIdLst[index]

    def _hide_placeholders(self, slide) -> None:
        for shape in list(slide.shapes):
            try:
                if shape.is_placeholder:
                    if getattr(shape, "has_text_frame", False):
                        shape.text_frame.clear()
                    shape.left = Inches(-20)
                    shape.top = Inches(-20)
            except Exception:
                continue

    def _clear_sections(self, prs) -> None:
        try:
            root = prs.part.presentation._element
        except Exception:
            return
        for node in list(root.iter()):
            if not str(node.tag).endswith("sectionLst"):
                continue
            ext = node.getparent()
            if ext is not None and str(ext.tag).endswith("ext"):
                parent = ext.getparent()
                if parent is not None:
                    parent.remove(ext)
                    continue
            parent = node.getparent()
            if parent is not None:
                parent.remove(node)
