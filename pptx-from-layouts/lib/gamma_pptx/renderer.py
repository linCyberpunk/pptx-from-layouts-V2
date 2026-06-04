from __future__ import annotations

import json
import os
import re
from pathlib import Path
from typing import Iterable

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from .model import Card, ChartSpec, ContentBlock, DocumentModel, ImageSpec, Metric, SlidePlan, TableSpec
from . import variants as _variants


SLIDE_W = 13.333
SLIDE_H = 7.5
EMU_PER_INCH = 914400


DEFAULT_THEME = {
    "primary": "4776D0",
    "accent": "28B8E8",
    "dark_text": "0B1F35",
    "muted": "5B708B",
    "surface": "FFFFFF",
    "panel": "F4F8FD",
    "line": "D5E3F3",
    "white": "FFFFFF",
}


DEFAULT_THEME_PARAMS = {
    "mode": "dark",
    "colors": {
        "primary": "4776D0",
        "accent": "28B8E8",
        "background_overlay": "071C33",
        "footer_overlay": "061A33",
        "title": "FFFFFF",
        "body": "DDEEFF",
        "muted": "BFD8F2",
        "hero_body": "EAF5FF",
        "panel_fill": "081E36",
        "panel_line": "335F89",
        "card_fill": "0B2746",
        "card_line": "4F8DFF",
        "chart_canvas": "FFFFFF",
        "chart_text": "0B1F35",
        "chart_grid": "D8E5F3",
        "progress_bg": "315574",
        "table_header": "315E9E",
        "table_zebra": "102E4D",
        "table_body": "0B2746",
        "table_text": "EAF5FF",
        "danger": "EF4444",
    },
    "background": {
        "overlay_transparency": 18,
        "footer_transparency": 18,
        "top_bar_height": 0.12,
        "footer_top": 6.86,
        "footer_height": 0.64,
    },
    "panel": {
        "fill": "081E36",
        "line": "335F89",
        "default_transparency": 12,
        "content_transparency": 16,
        "chart_transparency": 8,
        "table_transparency": 6,
        "image_transparency": 8,
    },
    "card": {
        "fill": "0B2746",
        "line": "4F8DFF",
        "transparency": 10,
        "top_bar_height": 0.07,
    },
    "chart": {
        "canvas_fill": "FFFFFF",
        "canvas_line": "A9C6E8",
        "canvas_transparency": 0,
    },
    "table": {
        "header_height": 0.46,
        "row_height": 0.44,
        "font_size": 8.8,
    },
}


class PptxRenderer:
    def __init__(self, template_path: Path, config_path: Path | None = None, variant: str | None = None):
        self.template_path = template_path
        self.config_path = config_path
        self.variant_name = variant or "default"
        self.config = self._load_config(config_path)
        self.theme_params = self._load_theme_params(config_path)
        if self.variant_name and self.variant_name != "default":
            override = _variants.get(self.variant_name)
            self.theme_params = self._deep_merge(self.theme_params, override)
        self.theme = {
            **DEFAULT_THEME,
            **self.theme_params.get("colors", {}),
            **self.config.get("auto_beautify", {}).get("theme", {}),
        }
        if self.variant_name and self.variant_name != "default":
            override_colors = _variants.get(self.variant_name).get("colors", {})
            self.theme.update(override_colors)
        brand = self.config.get("brand", {})
        self.header_font = brand.get("header_font", "Microsoft YaHei")
        self.body_font = brand.get("body_font", "Microsoft YaHei")

    def render(self, doc: DocumentModel, plans: list[SlidePlan], output_path: Path) -> None:
        prs = Presentation(str(self.template_path))
        while len(prs.slides) > 0:
            self._delete_slide(prs, 0)
        self._clear_sections(prs)
        for plan in plans:
            layout = prs.slide_layouts[self._layout_index(plan)]
            slide = prs.slides.add_slide(layout)
            self._hide_placeholders(slide)
            self._render_background(slide, plan.background_kind)
            self._render_plan(slide, plan)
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
        """Rebuild the output pptx, but only re-render the slides listed in slide_indices.

        For slides NOT in slide_indices: their XML, rels, and media references are
        copied verbatim from `existing_pptx` via zipfile-level operations so their
        visual content is preserved bit-for-bit (no re-render drift).

        For slides IN slide_indices: rendered fresh from the corresponding plan.

        If `existing_pptx` doesn't exist, falls back to full render.
        Returns the 0-based indices that were actually replaced.
        """
        import shutil
        import zipfile
        from tempfile import TemporaryDirectory

        if not existing_pptx.exists():
            self.render(doc, plans, output_path)
            return list(range(len(plans)))

        with TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            old_copy = tmp_dir / "old.pptx"
            new_full = tmp_dir / "new.pptx"
            shutil.copyfile(existing_pptx, old_copy)
            self.render(doc, plans, new_full)

            targets = sorted({i for i in slide_indices if 0 <= i < len(plans)})
            if not targets:
                shutil.copyfile(new_full, output_path)
                return []

            with zipfile.ZipFile(old_copy) as zold, zipfile.ZipFile(new_full) as znew:
                old_slides = sorted(n for n in zold.namelist() if _is_slide_xml(n))
                new_slides = sorted(n for n in znew.namelist() if _is_slide_xml(n))
                if len(old_slides) != len(plans) or len(new_slides) != len(plans):
                    shutil.copyfile(new_full, output_path)
                    return list(range(len(plans)))

                with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as zout:
                    written: set[str] = set()
                    for name in znew.namelist():
                        if name in written:
                            continue
                        if _is_slide_xml(name):
                            idx = _slide_xml_index(name) - 1
                            source = znew if idx in targets else zold
                            zout.writestr(name, source.read(name))
                        elif _is_slide_rels(name):
                            idx = _slide_xml_index(name) - 1
                            source = znew if idx in targets else zold
                            zout.writestr(name, source.read(name))
                        else:
                            zout.writestr(name, znew.read(name))
                        written.add(name)

            return targets

    def _load_config(self, config_path: Path | None) -> dict:
        if config_path and config_path.exists():
            return json.loads(config_path.read_text(encoding="utf-8-sig"))
        return {}

    def _load_theme_params(self, config_path: Path | None) -> dict:
        params = self._deep_merge(DEFAULT_THEME_PARAMS, {})
        for theme_path in self._theme_candidates(config_path):
            if theme_path.exists():
                params = self._deep_merge(params, json.loads(theme_path.read_text(encoding="utf-8-sig")))
                break
        return self._deep_merge(params, self._theme_params_from_config())

    def _theme_params_from_config(self) -> dict:
        theme = self.config.get("auto_beautify", {}).get("theme", {})
        if not theme:
            return {}
        bg = theme.get("bg", DEFAULT_THEME_PARAMS["colors"]["background_overlay"])
        bg_2 = theme.get("bg_2", bg)
        primary = theme.get("primary", DEFAULT_THEME_PARAMS["colors"]["primary"])
        accent = theme.get("accent") or theme.get("cyan") or DEFAULT_THEME_PARAMS["colors"]["accent"]
        white = theme.get("white", "FFFFFF")
        muted = theme.get("muted", DEFAULT_THEME_PARAMS["colors"]["muted"])
        dark_text = theme.get("dark_text", "0B1F35")
        panel = theme.get("panel") or "FFFFFF"
        light_panel = panel if not self._is_dark_hex(panel) else "FFFFFF"
        panel_text = dark_text if not self._is_dark_hex(panel) else white
        return {
            "colors": {
                "primary": primary,
                "accent": accent,
                "background_overlay": bg,
                "footer_overlay": bg_2,
                "title": dark_text if not self._is_dark_hex(panel) else white,
                "body": panel_text,
                "muted": muted,
                "hero_body": muted,
                "panel_fill": panel,
                "panel_line": primary,
                "card_fill": panel,
                "card_line": primary,
                "chart_canvas": light_panel,
                "chart_text": dark_text,
                "table_header": primary,
                "table_zebra": "EDF4FC" if not self._is_dark_hex(panel) else bg_2,
                "table_body": light_panel if not self._is_dark_hex(panel) else panel,
                "table_text": dark_text if not self._is_dark_hex(panel) else white,
            },
            "background": {
                "overlay_transparency": 100,
                "footer_transparency": 100,
                "top_bar_height": 0,
                "footer_height": 0,
            },
            "panel": {
                "fill": panel,
                "line": primary,
                "content_transparency": 6,
                "chart_transparency": 4,
                "table_transparency": 4,
                "image_transparency": 6,
            },
            "card": {
                "fill": panel,
                "line": primary,
                "transparency": 6,
            },
            "chart": {
                "canvas_fill": light_panel,
                "canvas_line": primary,
            },
        }

    def _theme_candidates(self, config_path: Path | None) -> list[Path]:
        if not config_path:
            return []
        candidates: list[Path] = []
        raw = self.config.get("style", {}).get("theme_path")
        if raw:
            path = Path(os.path.expandvars(str(raw))).expanduser()
            candidates.append(path if path.is_absolute() else (config_path.parent / path).resolve())
        return candidates

    def _layout_index(self, plan: SlidePlan) -> int:
        mappings = self.config.get("layout_mappings", {})
        candidates = {
            "hero": ["section", "title_centered", "title_cover"],
            "cards": ["two_column", "column_2", "content_centered", "title_content"],
            "comparison": ["comparison", "two_column", "column_2"],
            "process": ["two_column", "content_centered", "title_content"],
            "timeline": ["content_centered", "title_content"],
            "contrast": ["comparison", "two_column", "content_centered"],
            "chart": ["content_title", "content_with_image", "content_centered", "title_content"],
            "image": ["image_title", "content_with_image", "story_card"],
            "table": ["content_centered", "title_content"],
        }.get(plan.layout_kind, ["title_content", "content_centered"])
        for key in candidates:
            if key in mappings:
                return int(mappings[key].get("layout_index", 1))
        return int(self.config.get("fallback_layout_index", 1))

    def _render_plan(self, slide, plan: SlidePlan) -> None:
        kind = plan.layout_kind
        if kind == "hero":
            self._hero(slide, plan)
        elif kind == "metrics":
            self._metrics(slide, plan)
        elif kind in {"cards", "comparison"}:
            self._cards(slide, plan)
        elif kind == "process":
            self._process(slide, plan)
        elif kind == "timeline":
            self._timeline(slide, plan)
        elif kind == "contrast":
            self._contrast(slide, plan)
        elif kind == "chart":
            self._chart_slide(slide, plan)
        elif kind == "image":
            self._image_slide(slide, plan)
        elif kind == "table":
            self._table_slide(slide, plan)
        else:
            self._content(slide, plan)
        self._slide_number(slide)

    def _render_background(self, slide, kind: str) -> None:
        bg_map = self.config.get("auto_beautify", {}).get("background_images", {})
        raw = bg_map.get(kind) or bg_map.get("default")
        path = self._resolve_asset(raw)
        if path and path.exists():
            slide.shapes.add_picture(str(path), Inches(0), Inches(0), width=Inches(SLIDE_W), height=Inches(SLIDE_H))
            if self._number("background.overlay_transparency", 0) >= 99:
                return
            self._shape(
                slide,
                MSO_SHAPE.RECTANGLE,
                0,
                0,
                SLIDE_W,
                SLIDE_H,
                fill=self._color("background_overlay"),
                transparency=self._number("background.overlay_transparency", 18),
            )
            self._shape(
                slide,
                MSO_SHAPE.RECTANGLE,
                0,
                0,
                SLIDE_W,
                self._number("background.top_bar_height", 0.12),
                fill=self._color("primary"),
            )
            self._shape(
                slide,
                MSO_SHAPE.RECTANGLE,
                0,
                self._number("background.footer_top", 6.86),
                SLIDE_W,
                self._number("background.footer_height", 0.64),
                fill=self._color("footer_overlay"),
                transparency=self._number("background.footer_transparency", 18),
            )
            return
        self._shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, SLIDE_W, SLIDE_H, fill=self._color("background_overlay"))

    def _hero(self, slide, plan: SlidePlan) -> None:
        s = plan.slide
        self._shape(slide, MSO_SHAPE.RECTANGLE, 0.78, 1.15, 0.08, 2.8, fill=self._color("accent"))
        self._text(slide, s.title, 1.05, 1.18, 10.8, 0.85, 31, color=self._color("title"), bold=True)
        text = self._primary_text(s) or s.subtitle
        self._text(slide, text, 1.05, 2.48, 10.6, 1.35, 24, color=self._color("hero_body"), bold=True, max_chars=86)
        self._shape(slide, MSO_SHAPE.RECTANGLE, 1.05, 4.16, 2.15, 0.055, fill=self._color("accent"))

    def _metrics(self, slide, plan: SlidePlan) -> None:
        s = plan.slide
        self._title(slide, s.title)
        metrics = self._metrics_from_blocks(s.blocks)
        if not metrics:
            metrics = [Metric("指标", "待补充")]
        max_cards = min(6, len(metrics))
        cols = 3 if max_cards > 2 else max_cards
        rows = 2 if max_cards > 3 else 1
        positions = self._grid_positions(0.85, 1.75, 11.65, 4.9, cols, rows, 0.32, 0.34)
        for metric, pos in zip(metrics[:max_cards], positions):
            x, y, w, h = pos
            self._card_bg(slide, x, y, w, h)
            self._shape(slide, MSO_SHAPE.RECTANGLE, x, y, w, self._number("card.top_bar_height", 0.07), fill=self._color("accent"))
            self._text(slide, metric.label, x + 0.24, y + 0.24, w - 0.48, 0.32, 12, color=self._color("muted"), bold=True)
            self._text(slide, metric.value, x + 0.24, y + 0.66, w - 0.48, 0.58, 25, color=self._color("title"), bold=True)
            if metric.note:
                self._text(slide, metric.note, x + 0.24, y + 1.22, w - 0.48, 0.34, 10, color=self._color("muted"))
            self._progress(slide, x + 0.24, y + h - 0.35, w - 0.48, 0.08, self._metric_ratio(metric.value))

    def _cards(self, slide, plan: SlidePlan) -> None:
        s = plan.slide
        self._title(slide, s.title)
        cards = self._cards_from_blocks(s.blocks)
        if not cards:
            cards = [Card(title=b, bullets=[]) for b in self._bullets_from_blocks(s.blocks)] or [Card("请补充内容")]
        n = min(6, len(cards))
        if n == 4:
            cols, rows = 2, 2
        else:
            cols = 3 if n >= 3 else n
            rows = 2 if n > 3 else 1
        positions = self._grid_positions(0.85, 1.72, 11.65, 4.9, cols, rows, 0.32, 0.34)
        for idx, (card, pos) in enumerate(zip(cards[:n], positions), 1):
            x, y, w, h = pos
            self._card_bg(slide, x, y, w, h)
            self._text(slide, str(idx).zfill(2), x + 0.24, y + 0.18, 0.55, 0.32, 13, color=self._color("accent"), bold=True)
            self._text(slide, card.title, x + 0.82, y + 0.18, w - 1.02, 0.42, 14, color=self._color("title"), bold=True, max_chars=22)
            self._bullets(slide, card.bullets[:4], x + 0.28, y + 0.78, w - 0.56, h - 1.02, font_size=10.5, color=self._color("body"))

    def _chart_slide(self, slide, plan: SlidePlan) -> None:
        s = plan.slide
        self._title(slide, s.title)
        chart = self._first_chart(s.blocks)
        if not chart:
            self._text(slide, "图表数据缺失", 1.0, 3.2, 11.0, 0.5, 20, align=PP_ALIGN.CENTER)
            return
        self._panel(slide, 0.72, 1.48, 11.96, 5.28, transparency=self._number("panel.chart_transparency", 8))
        self._chart_canvas(slide, 0.95, 1.72, 11.5, 4.68)
        self._add_chart(slide, chart, 1.10, 1.88, 11.18, 4.28)

    def _image_slide(self, slide, plan: SlidePlan) -> None:
        s = plan.slide
        self._title(slide, s.title)
        image = self._first_image(s.blocks)
        bullets = self._bullets_from_blocks(s.blocks)
        if image and image.role in {"full", "hero"}:
            self._insert_image(slide, image, 0.85, 1.55, 11.7, 5.2)
            return
        self._panel(slide, 0.82, 1.62, 5.42, 4.92, transparency=self._number("panel.content_transparency", 16))
        self._bullets(slide, bullets, 1.02, 1.88, 5.0, 4.28, font_size=14, color=self._color("body"))
        if image:
            self._panel(slide, 6.54, 1.62, 5.92, 4.92, transparency=self._number("panel.image_transparency", 8))
            self._insert_image(slide, image, 6.78, 1.86, 5.44, 4.08)

    def _table_slide(self, slide, plan: SlidePlan) -> None:
        s = plan.slide
        self._title(slide, s.title)
        table = self._first_table(s.blocks)
        if not table:
            self._text(slide, "表格数据缺失", 1.0, 3.2, 11.0, 0.5, 20, align=PP_ALIGN.CENTER)
            return
        table_h = self._table_height(table)
        panel_h = min(5.05, max(2.60, table_h + 0.84))
        panel_y = 1.72
        self._panel(slide, 0.72, panel_y, 11.9, panel_h, transparency=self._number("panel.table_transparency", 6))
        self._add_table(slide, table, 0.95, panel_y + 0.42, 11.45, table_h)

    def _content(self, slide, plan: SlidePlan) -> None:
        s = plan.slide
        self._title(slide, s.title)
        text = self._primary_text(s)
        bullets = self._bullets_from_blocks(s.blocks)
        if text:
            self._panel(slide, 0.85, 1.72, 11.65, 4.85, transparency=self._number("panel.content_transparency", 16))
            self._text(slide, text, 1.05, 1.95, 10.9, 1.1, 18, color=self._color("title"), bold=True, max_chars=130)
        self._bullets(slide, bullets, 1.05, 3.15 if text else 1.9, 10.8, 3.4, font_size=15, color=self._color("body"))

    def _process(self, slide, plan: SlidePlan) -> None:
        """阶段流程渲染：横向排列的卡片 + 箭头连接器 + 阶段编号。"""
        s = plan.slide
        self._title(slide, s.title)
        cards = self._cards_from_blocks(s.blocks)
        if not cards:
            cards = [Card(title=b, bullets=[]) for b in self._bullets_from_blocks(s.blocks)] or [Card("请补充阶段内容")]
        n = min(5, len(cards))
        arrow_w = 0.32
        margin_x, margin_y = 0.85, 1.85
        total_w = 11.65
        card_h = 4.5
        gap_total = arrow_w * (n - 1)
        card_w = (total_w - gap_total) / n
        for idx in range(n):
            card = cards[idx]
            x = margin_x + idx * (card_w + arrow_w)
            y = margin_y
            self._card_bg(slide, x, y, card_w, card_h)
            # 顶部阶段编号条
            self._shape(slide, MSO_SHAPE.RECTANGLE, x, y, card_w, 0.5, fill=self._color("accent"))
            self._text(slide, f"阶段 {str(idx + 1).zfill(2)}", x + 0.1, y + 0.06, card_w - 0.2, 0.38, 13,
                       color=self._color("title"), bold=True, align=PP_ALIGN.CENTER)
            # 卡片标题
            self._text(slide, card.title, x + 0.18, y + 0.66, card_w - 0.36, 0.5, 14,
                       color=self._color("title"), bold=True, max_chars=24)
            # 要点
            self._bullets(slide, card.bullets[:4], x + 0.2, y + 1.25, card_w - 0.4, card_h - 1.45,
                          font_size=10.5, color=self._color("body"))
            # 箭头
            if idx < n - 1:
                ax = x + card_w
                ay = y + card_h / 2 - 0.18
                self._shape(slide, MSO_SHAPE.RIGHT_ARROW, ax, ay, arrow_w, 0.36, fill=self._color("primary"))

    def _timeline(self, slide, plan: SlidePlan) -> None:
        """时间线渲染：横轴 + 节点圆 + 节点标题/描述。"""
        s = plan.slide
        self._title(slide, s.title)
        cards = self._cards_from_blocks(s.blocks)
        if not cards:
            cards = [Card(title=b, bullets=[]) for b in self._bullets_from_blocks(s.blocks)] or [Card("请补充节点内容")]
        n = min(6, len(cards))
        margin_x = 0.95
        total_w = 11.45
        axis_y = 4.05
        # 横向时间轴
        self._shape(slide, MSO_SHAPE.RECTANGLE, margin_x, axis_y, total_w, 0.045, fill=self._color("primary"))
        step = total_w / max(1, n - 1) if n > 1 else 0
        node_d = 0.42
        for idx in range(n):
            cx = margin_x + (idx * step if n > 1 else total_w / 2) - node_d / 2
            cy = axis_y - node_d / 2 + 0.022
            # 节点圆
            self._shape(slide, MSO_SHAPE.OVAL, cx, cy, node_d, node_d, fill=self._color("accent"))
            self._text(slide, str(idx + 1), cx, cy + 0.04, node_d, node_d - 0.08, 12,
                       color=self._color("title"), bold=True, align=PP_ALIGN.CENTER)
            # 标题：奇数在上、偶数在下
            tx = margin_x + (idx * step if n > 1 else total_w / 2) - 1.1
            if idx % 2 == 0:
                ty = axis_y - 1.8
            else:
                ty = axis_y + 0.5
            card = cards[idx]
            self._text(slide, card.title, tx, ty, 2.2, 0.42, 13,
                       color=self._color("title"), bold=True, align=PP_ALIGN.CENTER, max_chars=18)
            if card.bullets:
                self._text(slide, "；".join(card.bullets[:2]), tx, ty + 0.5, 2.2, 1.1, 10,
                           color=self._color("body"), align=PP_ALIGN.CENTER, max_chars=44)

    def _contrast(self, slide, plan: SlidePlan) -> None:
        """数据对比渲染：左右两块大字号对比 + 中间分隔。"""
        s = plan.slide
        self._title(slide, s.title)
        metrics = self._metrics_from_blocks(s.blocks)
        cards = self._cards_from_blocks(s.blocks)
        # 若有两个 metric 优先用；否则用前两个 card
        if len(metrics) >= 2:
            left_label, left_value, left_note = metrics[0].label, metrics[0].value, metrics[0].note or ""
            right_label, right_value, right_note = metrics[1].label, metrics[1].value, metrics[1].note or ""
        elif len(cards) >= 2:
            left_label = cards[0].title
            left_value = cards[0].bullets[0] if cards[0].bullets else "—"
            left_note = "；".join(cards[0].bullets[1:3])
            right_label = cards[1].title
            right_value = cards[1].bullets[0] if cards[1].bullets else "—"
            right_note = "；".join(cards[1].bullets[1:3])
        else:
            left_label, left_value, left_note = "左侧", "—", ""
            right_label, right_value, right_note = "右侧", "—", ""
        # 左侧
        self._card_bg(slide, 0.85, 1.78, 5.5, 4.8)
        self._text(slide, left_label, 1.05, 2.05, 5.1, 0.4, 14, color=self._color("muted"), bold=True)
        self._text(slide, str(left_value), 1.05, 2.65, 5.1, 1.55, 54, color=self._color("accent"), bold=True)
        if left_note:
            self._text(slide, left_note, 1.05, 4.45, 5.1, 1.9, 12, color=self._color("body"), max_chars=110)
        # 中间分隔 VS
        self._shape(slide, MSO_SHAPE.OVAL, 6.45, 3.85, 0.6, 0.6, fill=self._color("primary"))
        self._text(slide, "VS", 6.45, 3.92, 0.6, 0.46, 16, color=self._color("title"), bold=True, align=PP_ALIGN.CENTER)
        # 右侧
        self._card_bg(slide, 7.15, 1.78, 5.5, 4.8)
        self._text(slide, right_label, 7.35, 2.05, 5.1, 0.4, 14, color=self._color("muted"), bold=True)
        self._text(slide, str(right_value), 7.35, 2.65, 5.1, 1.55, 54, color=self._color("accent"), bold=True)
        if right_note:
            self._text(slide, right_note, 7.35, 4.45, 5.1, 1.9, 12, color=self._color("body"), max_chars=110)

    def _add_chart(self, slide, spec: ChartSpec, x: float, y: float, w: float, h: float) -> None:
        data = CategoryChartData()
        data.categories = spec.categories
        for series in spec.series:
            values = series.get("values", [])
            if len(values) != len(spec.categories):
                values = list(values)[: len(spec.categories)] + [0] * max(0, len(spec.categories) - len(values))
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
            self._style_text_frame(chart.chart_title.text_frame, color=self._color("chart_text"), size=13, bold=True)
        chart.has_legend = len(spec.series) > 1
        if chart.has_legend:
            chart.legend.position = XL_LEGEND_POSITION.BOTTOM
            chart.legend.include_in_layout = False
            chart.legend.font.color.rgb = self._rgb(self._color("chart_text"))
            chart.legend.font.size = Pt(9)
        self._style_chart_axes(chart)

    def _insert_image(self, slide, image: ImageSpec, x: float, y: float, w: float, h: float) -> None:
        path = self._resolve_user_path(image.path)
        if not path or not path.exists():
            self._text(slide, f"图片缺失：{image.path}", x, y + h / 2 - 0.25, w, 0.5, 14, color=self._color("danger"), align=PP_ALIGN.CENTER)
            return
        slide.shapes.add_picture(str(path), Inches(x), Inches(y), width=Inches(w), height=Inches(h))
        if image.caption:
            self._text(slide, image.caption, x, y + h + 0.08, w, 0.28, 10, color=self._color("muted"), align=PP_ALIGN.CENTER)

    def _add_table(self, slide, spec: TableSpec, x: float, y: float, w: float, h: float) -> None:
        rows = spec.rows[:8]
        if spec.summary:
            rows.append(spec.summary)
        row_count = max(1, len(rows) + 1)
        col_count = max(1, len(spec.headers))
        header_h = self._number("table.header_height", 0.46)
        body_h = self._number("table.row_height", 0.44)
        table_h = min(h, header_h + body_h * max(1, row_count - 1))
        table = slide.shapes.add_table(row_count, col_count, Inches(x), Inches(y), Inches(w), Inches(table_h)).table
        table.rows[0].height = Inches(header_h)
        for c in range(col_count):
            table.columns[c].width = Inches(w / col_count)
            cell = table.cell(0, c)
            cell.fill.solid()
            cell.fill.fore_color.rgb = self._rgb(self._color("table_header"))
            self._cell_text(cell, spec.headers[c] if c < len(spec.headers) else "", 9.2, self._color("title"), bold=True, align=PP_ALIGN.CENTER)
        for r, row in enumerate(rows, 1):
            table.rows[r].height = Inches(body_h)
            for c in range(col_count):
                cell = table.cell(r, c)
                cell.fill.solid()
                cell.fill.fore_color.rgb = self._rgb(self._color("table_zebra") if r % 2 == 0 else self._color("table_body"))
                text = row[c] if c < len(row) else ""
                align = PP_ALIGN.RIGHT if c > 0 and re.search(r"[-+]?\d", str(text)) else PP_ALIGN.LEFT
                self._cell_text(cell, str(text), self._number("table.font_size", 8.8), self._color("table_text"), align=align)

    def _table_height(self, spec: TableSpec) -> float:
        body_rows = len(spec.rows[:8]) + (1 if spec.summary else 0)
        return self._number("table.header_height", 0.46) + self._number("table.row_height", 0.44) * max(1, body_rows)

    def _title(self, slide, title: str) -> None:
        self._text(slide, title, 0.72, 0.55, 10.8, 0.62, 24, color=self._color("title"), bold=True, max_chars=38)
        self._accent_line(slide, 0.75, 1.30, 1.25)

    def _text(self, slide, text: str, x: float, y: float, w: float, h: float, font_size: float,
              color: str = "0B1F35", bold: bool = False, align=PP_ALIGN.LEFT,
              max_chars: int | None = None):
        text = self._limit(text, max_chars) if max_chars else str(text or "")
        box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = box.text_frame
        tf.clear()
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.TOP
        tf.margin_left = Inches(0.05)
        tf.margin_right = Inches(0.05)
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
                 font_size: float = 13, color: str = "0B1F35") -> None:
        items = [str(b).strip() for b in bullets if str(b).strip()]
        if not items:
            return
        box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = box.text_frame
        tf.clear()
        tf.word_wrap = True
        for i, item in enumerate(items[:8]):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.level = 0
            p.space_after = Pt(5)
            run = p.add_run()
            run.text = f"- {self._limit(item, 56)}"
            run.font.name = self.body_font
            run.font.size = Pt(font_size)
            run.font.color.rgb = self._rgb(color)

    def _cell_text(self, cell, text: str, size: float, color: str, bold: bool = False, align=PP_ALIGN.LEFT) -> None:
        tf = cell.text_frame
        tf.clear()
        tf.word_wrap = True
        cell.margin_left = Inches(0.08)
        cell.margin_right = Inches(0.08)
        cell.margin_top = Inches(0.03)
        cell.margin_bottom = Inches(0.03)
        p = tf.paragraphs[0]
        p.alignment = align
        run = p.add_run()
        run.text = text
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
            transparency=self._number("card.transparency", 10),
        )
        shp.line.width = Pt(1)

    def _chart_canvas(self, slide, x: float, y: float, w: float, h: float) -> None:
        shp = self._shape(
            slide,
            MSO_SHAPE.RECTANGLE,
            x,
            y,
            w,
            h,
            fill=self._theme_value("chart.canvas_fill", self._color("chart_canvas")),
            line=self._theme_value("chart.canvas_line", self._color("line")),
            transparency=self._number("chart.canvas_transparency", 0),
        )
        shp.line.width = Pt(0.8)

    def _progress(self, slide, x: float, y: float, w: float, h: float, ratio: float) -> None:
        bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
        bg.fill.solid(); bg.fill.fore_color.rgb = self._rgb(self._color("progress_bg")); bg.line.fill.background()
        self._strip_shape_effects(bg)
        fg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(max(0.08, w * ratio)), Inches(h))
        fg.fill.solid(); fg.fill.fore_color.rgb = self._rgb(self._color("accent")); fg.line.fill.background()
        self._strip_shape_effects(fg)

    def _accent_line(self, slide, x: float, y: float, w: float) -> None:
        line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(0.045))
        line.fill.solid(); line.fill.fore_color.rgb = self._rgb(self._color("primary")); line.line.fill.background()

    def _panel(self, slide, x: float, y: float, w: float, h: float, transparency: int = 12) -> None:
        self._shape(
            slide,
            MSO_SHAPE.RECTANGLE,
            x,
            y,
            w,
            h,
            fill=self._theme_value("panel.fill", self._color("panel_fill")),
            line=self._theme_value("panel.line", self._color("panel_line")),
            transparency=transparency,
        )

    def _shape(self, slide, shape_type, x: float, y: float, w: float, h: float,
               fill: str, line: str | None = None, transparency: int = 0):
        shp = slide.shapes.add_shape(shape_type, Inches(x), Inches(y), Inches(w), Inches(h))
        shp.fill.solid()
        shp.fill.fore_color.rgb = self._rgb(fill)
        shp.fill.transparency = transparency
        if line:
            shp.line.color.rgb = self._rgb(line)
            shp.line.width = Pt(0.75)
        else:
            shp.line.fill.background()
        self._strip_shape_effects(shp)
        return shp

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
        root = slide._element
        for node in list(root.iter()):
            tag = str(node.tag)
            if not (
                tag.endswith("effectLst")
                or tag.endswith("effectDag")
                or tag.endswith("outerShdw")
                or tag.endswith("reflection")
            ):
                continue
            parent = node.getparent()
            if parent is not None:
                parent.remove(node)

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
                axis.tick_labels.font.size = Pt(8.5)
                if hasattr(axis, "format") and hasattr(axis.format, "line"):
                    axis.format.line.color.rgb = self._rgb(self._color("chart_grid"))
                if axis_name == "value_axis":
                    axis.has_major_gridlines = True
                    axis.major_gridlines.format.line.color.rgb = self._rgb(self._color("chart_grid"))
            except Exception:
                continue

    def _slide_number(self, slide) -> None:
        # Preserve editable decks without adding template section labels; page numbers are optional.
        return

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
        return next((b.chart for b in blocks if b.chart), None)

    def _first_table(self, blocks: list[ContentBlock]) -> TableSpec | None:
        return next((b.table for b in blocks if b.table), None)

    def _first_image(self, blocks: list[ContentBlock]) -> ImageSpec | None:
        return next((b.image for b in blocks if b.image), None)

    def _grid_positions(self, x: float, y: float, w: float, h: float, cols: int, rows: int, gap_x: float, gap_y: float):
        positions = []
        card_w = (w - gap_x * (cols - 1)) / cols
        card_h = (h - gap_y * (rows - 1)) / rows
        for r in range(rows):
            for c in range(cols):
                positions.append((x + c * (card_w + gap_x), y + r * (card_h + gap_y), card_w, card_h))
        return positions

    def _metric_ratio(self, value: str) -> float:
        m = re.search(r"([-+]?\d+(?:\.\d+)?)\s*%", str(value))
        if m:
            return max(0.03, min(1.0, float(m.group(1)) / 100.0))
        m = re.search(r"([-+]?\d+(?:\.\d+)?)", str(value))
        if not m:
            return 0.55
        return max(0.12, min(0.94, float(m.group(1)) / 120.0))

    def _resolve_asset(self, raw: str | None) -> Path | None:
        if not raw:
            return None
        path = Path(os.path.expandvars(raw))
        if path.is_absolute():
            return path
        roots = [Path.cwd(), Path(__file__).resolve().parents[2]]
        if self.config_path:
            roots.append(self.config_path.parent)
        for root in roots:
            candidate = root / path
            if candidate.exists():
                return candidate
        return roots[0] / path

    def _resolve_user_path(self, raw: str | None) -> Path | None:
        if not raw:
            return None
        path = Path(os.path.expandvars(raw))
        if path.is_absolute():
            return path
        roots = [Path.cwd()]
        if self.config_path:
            roots.append(self.config_path.parent)
        for root in roots:
            candidate = root / path
            if candidate.exists():
                return candidate
        return roots[0] / path

    def _rgb(self, value: str) -> RGBColor:
        value = str(value or "000000").strip().lstrip("#")
        if len(value) != 6:
            value = "000000"
        return RGBColor(int(value[0:2], 16), int(value[2:4], 16), int(value[4:6], 16))

    def _is_dark_hex(self, value: str) -> bool:
        value = str(value or "000000").strip().lstrip("#")
        if len(value) != 6:
            return True
        try:
            r, g, b = int(value[0:2], 16), int(value[2:4], 16), int(value[4:6], 16)
        except ValueError:
            return True
        return (0.299 * r + 0.587 * g + 0.114 * b) < 150

    def _color(self, name: str, default: str = "000000") -> str:
        return str(self.theme.get(name) or self.theme_params.get("colors", {}).get(name) or default)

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

    def _deep_merge(self, base: dict, override: dict) -> dict:
        merged = {}
        for key, value in base.items():
            if isinstance(value, dict):
                merged[key] = self._deep_merge(value, {})
            else:
                merged[key] = value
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
        return text[: max_chars - 1].rstrip("，。；、,.; ") + "…"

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


_SLIDE_XML_RE = re.compile(r"^ppt/slides/slide(\d+)\.xml$")
_SLIDE_RELS_RE = re.compile(r"^ppt/slides/_rels/slide(\d+)\.xml\.rels$")


def _is_slide_xml(name: str) -> bool:
    return bool(_SLIDE_XML_RE.match(name))


def _is_slide_rels(name: str) -> bool:
    return bool(_SLIDE_RELS_RE.match(name))


def _slide_xml_index(name: str) -> int:
    m = _SLIDE_XML_RE.match(name) or _SLIDE_RELS_RE.match(name)
    return int(m.group(1)) if m else 0
