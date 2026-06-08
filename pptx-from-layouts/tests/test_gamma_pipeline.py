from pathlib import Path
import re
import zipfile

from pptx import Presentation

from gamma_pptx.assets import AssetLibrary
from gamma_pptx.markdown import parse_markdown
from gamma_pptx.planner import plan_document
from gamma_pptx.quality import validate_content_model, validate_pptx
from gamma_pptx.renderer import PptxRenderer


def test_parser_extracts_chart_table_image(skill_dir):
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
    assert not validate_content_model(doc, skill_dir, skill_dir).errors


def test_asset_library_resolves_generated_pngs(skill_dir):
    lib = AssetLibrary.from_project(skill_dir)
    refs = lib.choose(["kpi-dashboard", "risk-compliance"], limit=4)
    assert refs
    assert all(ref.raster and ref.raster.exists() for ref in refs)


def test_renderer_outputs_native_chart_assets_and_no_sections(tmp_path, skill_dir, template_path, template_config_path):
    doc = parse_markdown(
        """# Slide 1: 趋势分析
**Visual: chart-bar**

[Chart]
type: bar
categories: [P1, P2, P3]
- 本周: [2, 5, 8]
- 上周: [1, 3, 6]
"""
    )
    plans = plan_document(doc)
    out = tmp_path / "chart.pptx"
    PptxRenderer(template_path, template_config_path).render(doc, plans, out)
    prs = Presentation(str(out))
    assert any(getattr(shape, "has_chart", False) for slide in prs.slides for shape in slide.shapes)
    with zipfile.ZipFile(out) as zf:
        names = zf.namelist()
        assert "sectionLst" not in zf.read("ppt/presentation.xml").decode("utf-8", errors="replace")
        assert any(name.startswith("ppt/media/") and name.endswith(".png") for name in names)
    assert not validate_pptx(out).errors


def test_renderer_uses_distinct_template_backgrounds(tmp_path, template_path, template_config_path):
    doc = parse_markdown(
        """# Slide 1: 封面
**Visual: hero-statement**
经营复盘

---
# Slide 2: KPI
**Visual: kpi-dashboard**
可用性：99.9%
响应时长：82ms
闭环率：97%

---
# Slide 3: 图表
**Visual: chart-bar**
[Chart]
type: bar
categories: [A, B]
- Now: [1, 2]

---
# Slide 4: 图片
**Visual: image-right**
- 截图说明
[Image: templates/enterprise-blue-20260530-backgrounds/content.jpg]
role: right

---
# Slide 5: 表格
**Visual: table**
| 项目 | 状态 |
| --- | --- |
| A | 正常 |
"""
    )
    out = tmp_path / "backgrounds.pptx"
    PptxRenderer(template_path, template_config_path).render(doc, plan_document(doc), out)
    prs = Presentation(str(out))
    first_media = []
    with zipfile.ZipFile(out) as zf:
        for i in range(1, len(prs.slides) + 1):
            rel_xml = zf.read(f"ppt/slides/_rels/slide{i}.xml.rels").decode("utf-8", errors="replace")
            targets = re.findall(r'Target="\.\./media/([^"]+)"', rel_xml)
            assert targets
            first_media.append(targets[0])
    assert len(set(first_media)) >= 5
    assert not validate_pptx(out).errors


def test_renderer_writes_alpha_for_transparent_overlay(tmp_path, template_path, template_config_path):
    doc = parse_markdown(
        """# Slide 1: Overlay
**Visual: cards-2**

[Column 1: A]
- Alpha

[Column 2: B]
- Beta
"""
    )
    out = tmp_path / "alpha.pptx"
    PptxRenderer(template_path, template_config_path).render(doc, plan_document(doc), out)
    with zipfile.ZipFile(out) as zf:
        xml = zf.read("ppt/slides/slide1.xml").decode("utf-8", errors="replace")
    assert '<a:alpha val="3000"/>' in xml
    assert '<a:alpha val="92000"/>' in xml


def test_all_style_packs_render_smoke(tmp_path, skill_dir):
    doc = parse_markdown("# Slide 1: 模板烟测\n**Visual: hero-statement**\n企业汇报样例")
    plans = plan_document(doc)
    packs = [
        ("enterprise-blue-20260530", "enterprise-blue-20260530"),
        ("tech-blue-3042", "tech-blue-3042"),
        ("chuxin-zhiqixinpian-v1", "chuxin-zhiqixinpian-v1"),
    ]
    for template_name, config_name in packs:
        out = tmp_path / f"{template_name}.pptx"
        PptxRenderer(
            skill_dir / "templates" / f"{template_name}.pptx",
            skill_dir / "templates" / f"{config_name}-config.json",
        ).render(doc, plans, out)
        assert out.exists() and not validate_pptx(out).errors
