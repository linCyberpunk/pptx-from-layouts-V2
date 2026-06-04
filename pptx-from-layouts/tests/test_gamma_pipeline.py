from pathlib import Path
import zipfile
import re

from pptx import Presentation

from gamma_pptx.markdown import parse_markdown
from gamma_pptx.planner import plan_document
from gamma_pptx.quality import validate_content_model, validate_pptx
from gamma_pptx.renderer import PptxRenderer


def test_gamma_parser_extracts_chart_table_image():
    doc = parse_markdown(
        """# Slide 1: Demo
**Visual: chart-bar**

[Chart]
type: bar
categories: [A, B]
- Now: [1, 2]

[Image: templates/enterprise-blue-20260530-backgrounds/content.jpg]
role: right

| Name | Value |
| --- | --- |
| A | 1 |
"""
    )
    assert len(doc.slides) == 1
    assert {block.type for block in doc.slides[0].blocks} >= {"chart", "image", "table"}


def test_gamma_renderer_outputs_native_chart_and_clears_sections(tmp_path):
    root = Path(__file__).resolve().parents[1]
    doc = parse_markdown(
        """# Slide 1: Chart
**Visual: chart-bar**

[Chart]
type: bar
categories: [P1, P2]
- This Week: [0, 2]
"""
    )
    report = validate_content_model(doc, root, root)
    assert not report.errors
    plans = plan_document(doc)
    out = tmp_path / "chart.pptx"
    PptxRenderer(root / "templates" / "enterprise-blue-20260530.pptx", root / "templates" / "enterprise-blue-20260530-config.json").render(doc, plans, out)
    prs = Presentation(str(out))
    assert any(getattr(shape, "has_chart", False) for slide in prs.slides for shape in slide.shapes)
    with zipfile.ZipFile(out) as zf:
        xml = zf.read("ppt/presentation.xml").decode("utf-8", errors="replace")
    assert "sectionLst" not in xml
    assert not validate_pptx(out).errors


def test_gamma_renderer_loads_style_pack():
    root = Path(__file__).resolve().parents[1]
    renderer = PptxRenderer(root / "templates" / "enterprise-blue-20260530.pptx", root / "templates" / "enterprise-blue-20260530-config.json")
    assert renderer.config["template_name"] == "enterprise-blue-20260530"
    assert renderer._color("primary") == "4874CB"
    assert renderer._color("accent") == "EE822F"


def test_gamma_renderer_visual_bounds_for_chart_image_and_table(tmp_path):
    root = Path(__file__).resolve().parents[1]
    doc = parse_markdown(
        """# Slide 1: Trend
**Visual: chart-bar**

[Chart]
type: bar
title: Trend
categories: [A, B]
- This Week: [1, 2]

---

# Slide 2: Screenshot
**Visual: image-right**

- Keep text away from the media boundary.

[Image: templates/enterprise-blue-20260530-backgrounds/content.jpg]
role: right
caption: Safe caption

---

# Slide 3: Risk
**Visual: table**

| Risk | Level | Owner |
| --- | --- | --- |
| Capacity | High | Ops |
| Noise | Medium | Platform |
"""
    )
    plans = plan_document(doc)
    out = tmp_path / "visual_bounds.pptx"
    PptxRenderer(root / "templates" / "enterprise-blue-20260530.pptx", root / "templates" / "enterprise-blue-20260530-config.json").render(doc, plans, out)
    prs = Presentation(str(out))

    chart_slide = prs.slides[0]
    assert any(getattr(shape, "has_chart", False) for shape in chart_slide.shapes)
    assert any(
        0.9 <= shape.left / 914400 <= 1.0 and 1.7 <= shape.top / 914400 <= 1.8
        for shape in chart_slide.shapes
        if not getattr(shape, "has_chart", False)
    )

    image_slide = prs.slides[1]
    right_panel = next(
        shape
        for shape in image_slide.shapes
        if 6.4 < shape.left / 914400 < 6.7 and 1.5 < shape.top / 914400 < 1.8
    )
    right_panel_bottom = right_panel.top / 914400 + right_panel.height / 914400
    caption = next(shape for shape in image_slide.shapes if getattr(shape, "has_text_frame", False) and "Safe caption" in shape.text)
    assert caption.top / 914400 + caption.height / 914400 < right_panel_bottom - 0.10

    table_slide = prs.slides[2]
    table_shape = next(shape for shape in table_slide.shapes if getattr(shape, "has_table", False))
    table_panel = next(
        shape
        for shape in table_slide.shapes
        if 0.6 < shape.left / 914400 < 0.8 and 1.6 < shape.top / 914400 < 1.9
    )
    panel_bottom = table_panel.top / 914400 + table_panel.height / 914400
    assert table_shape.top / 914400 + table_shape.height / 914400 < panel_bottom - 0.25


def test_gamma_renderer_uses_distinct_template_backgrounds(tmp_path):
    root = Path(__file__).resolve().parents[1]
    doc = parse_markdown(
        """# Slide 1: Cover
**Visual: hero-statement**

Executive update.

---

# Slide 2: Cards
**Visual: cards-4**

[Column 1: A]
- A1

[Column 2: B]
- B1

---

# Slide 3: KPI
**Visual: kpi-dashboard**

Availability: 99.9%
Latency: 82ms

---

# Slide 4: Chart
**Visual: chart-bar**

[Chart]
type: bar
categories: [A, B]
- Now: [1, 2]

---

# Slide 5: Image
**Visual: image-right**

- Image panel

[Image: templates/enterprise-blue-20260530-backgrounds/content.jpg]
role: right

---

# Slide 6: Table
**Visual: table**

| A | B |
| --- | --- |
| One | Two |
"""
    )
    out = tmp_path / "backgrounds.pptx"
    plans = plan_document(doc)
    PptxRenderer(root / "templates" / "enterprise-blue-20260530.pptx", root / "templates" / "enterprise-blue-20260530-config.json").render(doc, plans, out)
    prs = Presentation(str(out))
    with zipfile.ZipFile(out) as zf:
        first_media = []
        for i in range(1, len(prs.slides) + 1):
            rel_xml = zf.read(f"ppt/slides/_rels/slide{i}.xml.rels").decode("utf-8", errors="replace")
            targets = re.findall(r'Target="\.\./media/([^"]+)"', rel_xml)
            assert targets
            first_media.append(targets[0])
    assert len(set(first_media)) >= 6
    for slide in prs.slides:
        full_slide_shapes = [
            shape for shape in slide.shapes
            if not hasattr(shape, "image")
            and abs(shape.left) <= 1000
            and abs(shape.top) <= 1000
            and shape.width / 914400 >= 13.2
            and shape.height / 914400 >= 7.4
        ]
        assert not full_slide_shapes
    with zipfile.ZipFile(out) as zf:
        effect_count = 0
        for name in zf.namelist():
            if name.startswith("ppt/slides/slide") and name.endswith(".xml"):
                xml = zf.read(name).decode("utf-8", errors="replace")
                effect_count += xml.count("effectLst")
                effect_count += xml.count("effectDag")
                effect_count += xml.count("outerShdw")
                effect_count += xml.count("reflection")
    assert effect_count == 0
