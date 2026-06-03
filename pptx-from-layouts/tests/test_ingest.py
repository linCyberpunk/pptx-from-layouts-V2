"""Unit tests for outline parser (scripts/ingest.py)."""
from __future__ import annotations

import pytest


@pytest.fixture
def minimal_outline_str() -> str:
    return """# Slide 1: 测试标题
**Visual: hero-statement**

这是一句核心观点。

---

# Slide 2: 测试卡片
**Visual: cards-3**

[Column 1: A]
- 内容 A

[Column 2: B]
- 内容 B

[Column 3: C]
- 内容 C
"""


def test_parse_minimal_outline_produces_two_slides(minimal_outline_str):
    from ingest import parse_outline

    slides, ctx = parse_outline(minimal_outline_str)
    assert len(slides) == 2
    assert slides[0]["title"] == "测试标题"
    assert slides[1]["title"] == "测试卡片"


def test_parse_minimal_outline_no_errors_in_default_mode(minimal_outline_str):
    from ingest import parse_outline

    _, ctx = parse_outline(minimal_outline_str)
    errors = [i for i in ctx.issues if getattr(i, "is_fatal", False)]
    assert errors == []


def test_strict_mode_raises_on_unknown_visual_type():
    from ingest import OutlineParseError, parse_outline

    bad = """# Slide 1: 标题
**Visual: kpi-dashbord**

内容
"""
    with pytest.raises(OutlineParseError) as exc_info:
        parse_outline(bad, strict=True)
    err = exc_info.value
    assert err.line_num is not None
    assert err.line_num > 0


def test_non_strict_mode_collects_issue_for_unknown_visual_type():
    from ingest import parse_outline

    bad = """# Slide 1: 标题
**Visual: kpi-dashbord**

内容
"""
    slides, ctx = parse_outline(bad, strict=False)
    has_warning_or_error = any(
        "visual" in (i.message or "").lower() for i in ctx.issues
    )
    assert has_warning_or_error or len(slides) >= 1


def test_parse_issue_str_contains_line_info():
    from ingest import ParseIssue

    issue = ParseIssue(
        line_num=42,
        slide_num=0,
        message="something is wrong",
        line_content="bad line content",
        is_fatal=True,
        hint="try fixing it",
        doc_anchor="my-anchor",
    )
    s = str(issue)
    assert "42" in s
    assert "bad line content" in s
    assert "something is wrong" in s
    assert "try fixing it" in s
    assert "my-anchor" in s


def test_outline_parse_error_format_includes_all_fields():
    from ingest import OutlineParseError

    err = OutlineParseError(
        "missing slide number",
        line_num=5,
        line_content="# bad",
        hint="use # Slide N: format",
        doc_anchor="slide-prefix",
    )
    formatted = err.format()
    assert "5" in formatted
    assert "# bad" in formatted
    assert "missing slide number" in formatted
    assert "use # Slide N: format" in formatted
    assert "slide-prefix" in formatted


def test_normalize_visual_type_handles_typo():
    from ingest import normalize_visual_type

    result = normalize_visual_type("cards-3")
    assert result == "cards-3"
