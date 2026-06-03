"""Unit tests for auto_beautify renderers (lib/auto_beautify_layout.py)."""
from __future__ import annotations

import pytest


def test_style_defaults_loaded():
    from auto_beautify_layout import STYLE_DEFAULTS, _style

    style = _style(None)
    assert "geometry" in style
    assert "fonts" in style
    assert "decorators" in style
    assert style["geometry"]["card_radius"] == STYLE_DEFAULTS["geometry"]["card_radius"]
    assert style["decorators"]["show_top_bar"] is True


def test_style_merges_user_overrides():
    from auto_beautify_layout import _style

    class FakeConfig:
        auto_beautify = {
            "style": {
                "decorators": {"show_top_bar": False, "show_progress_bar": False},
                "fonts": {"body_size": 18},
            }
        }

    style = _style(FakeConfig())
    assert style["decorators"]["show_top_bar"] is False
    assert style["decorators"]["show_progress_bar"] is False
    assert style["decorators"]["show_card_sidebar"] is True
    assert style["fonts"]["body_size"] == 18
    assert style["fonts"]["caption_size"] == 11


def test_get_style_fallback_when_theme_missing_style():
    from auto_beautify_layout import _get_style

    style = _get_style({"primary": "FF0000"})
    assert "geometry" in style
    assert style["decorators"]["show_top_bar"] is True


def test_render_cards_produces_shapes(blank_slide, template_config):
    from auto_beautify_layout import render_auto_beautify

    slide_data = {
        "content_type": "framework_3col",
        "visual_type": "cards-3",
        "title": "测试卡片",
        "content": {"title": "测试卡片", "body": []},
        "columns": [
            {"number": 1, "header": "卡片 A", "body": ["内容 a1", "内容 a2"]},
            {"number": 2, "header": "卡片 B", "body": ["内容 b1"]},
            {"number": 3, "header": "卡片 C", "body": ["内容 c1"]},
        ],
    }
    initial_count = len(blank_slide.shapes)
    ok = render_auto_beautify(blank_slide, slide_data, template_config)
    assert ok
    assert len(blank_slide.shapes) > initial_count + 5


def test_render_hero_produces_shapes(blank_slide, template_config):
    from auto_beautify_layout import render_auto_beautify

    slide_data = {
        "content_type": "content",
        "visual_type": "hero-statement",
        "title": "核心观点",
        "content": {"title": "核心观点", "body": ["这是一句话核心信息"]},
    }
    initial_count = len(blank_slide.shapes)
    ok = render_auto_beautify(blank_slide, slide_data, template_config)
    assert ok
    assert len(blank_slide.shapes) > initial_count


def test_render_kpi_dashboard_produces_shapes(blank_slide, template_config):
    from auto_beautify_layout import render_auto_beautify

    slide_data = {
        "content_type": "content",
        "visual_type": "kpi-dashboard",
        "title": "指标看板",
        "content": {"title": "指标看板", "body": []},
        "columns": [
            {"number": 1, "header": "营收", "body": ["28%"]},
            {"number": 2, "header": "满意度", "body": ["92%"]},
            {"number": 3, "header": "份额", "body": ["18%"]},
        ],
    }
    initial_count = len(blank_slide.shapes)
    ok = render_auto_beautify(blank_slide, slide_data, template_config)
    assert ok
    assert len(blank_slide.shapes) > initial_count + 10


def test_decorators_disabled_produces_fewer_shapes(blank_pres, template_config):
    """Verify deco toggles actually skip shape creation."""
    from copy import deepcopy

    from auto_beautify_layout import render_auto_beautify

    slide_data = {
        "content_type": "framework_4col",
        "visual_type": "cards-4",
        "title": "测试",
        "content": {"title": "测试", "body": []},
        "columns": [
            {"number": i + 1, "header": f"卡片{i+1}", "body": [f"内容{i+1}"]}
            for i in range(4)
        ],
    }

    blank_layout = blank_pres.slide_layouts[6]
    slide_full = blank_pres.slides.add_slide(blank_layout)
    render_auto_beautify(slide_full, slide_data, template_config)
    full_count = len(slide_full.shapes)

    minimal_config = deepcopy(template_config)
    if not isinstance(minimal_config.auto_beautify, dict):
        minimal_config.auto_beautify = dict(minimal_config.auto_beautify or {})
    minimal_config.auto_beautify = {
        **(minimal_config.auto_beautify or {}),
        "style": {
            "decorators": {
                "show_top_bar": False,
                "show_card_sidebar": False,
                "show_progress_bar": False,
                "show_status_badge": False,
                "show_bottom_divider": False,
            }
        },
    }

    slide_minimal = blank_pres.slides.add_slide(blank_layout)
    render_auto_beautify(slide_minimal, slide_data, minimal_config)
    minimal_count = len(slide_minimal.shapes)

    assert minimal_count < full_count, (
        f"Expected minimal ({minimal_count}) < full ({full_count}) "
        "when decorators are turned off"
    )
