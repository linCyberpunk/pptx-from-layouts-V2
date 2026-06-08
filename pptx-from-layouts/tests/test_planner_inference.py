from gamma_pptx.markdown import parse_markdown
from gamma_pptx.model import Card, ChartSpec, ContentBlock, Metric, SlideModel, TableSpec
from gamma_pptx.planner import _infer_visual, plan_document, plan_slide


def test_markdown_splits_on_headings_without_hr():
    doc = parse_markdown(
        """# Slide 1: 封面
**Visual: hero-statement**
季度经营复盘
# Slide 2: 指标看板
**Visual: kpi-dashboard**
可用性：99.9%
响应时长：82ms
闭环率：97%
"""
    )
    assert len(doc.slides) == 2
    assert doc.slides[0].visual == "hero-statement"
    assert doc.slides[1].visual == "kpi-dashboard"


def test_infer_visuals_from_content():
    assert _infer_visual(SlideModel("首页", blocks=[ContentBlock(type="text", text="一句话观点")]), 0, 3) == "hero-statement"
    assert _infer_visual(SlideModel("KPI", blocks=[ContentBlock(type="metric", metrics=[
        Metric("可用性", "99.9%"), Metric("响应", "82ms"), Metric("闭环", "97%")
    ])]), 1, 3) == "kpi-dashboard"
    assert _infer_visual(SlideModel("卡片", blocks=[ContentBlock(type="cards", cards=[Card("A"), Card("B"), Card("C")])]), 1, 3) == "cards-3"
    assert _infer_visual(SlideModel("趋势", blocks=[ContentBlock(type="chart", chart=ChartSpec("bar", "趋势", ["A"], [{"name": "x", "values": [1]}]))]), 1, 3) == "chart-bar"
    assert _infer_visual(SlideModel("表格", blocks=[ContentBlock(type="table", table=TableSpec(["A"], [["1"]]))]), 1, 3) == "table"


def test_plan_routes_and_assets():
    doc = parse_markdown(
        """# Slide 1: 封面
业务增长与风险治理

# Slide 2: 风险指标
风险项：3
告警数：12
闭环率：91%
"""
    )
    plans = plan_document(doc)
    assert plans[0].layout_kind == "hero"
    assert plans[1].layout_kind == "metrics"
    assert plans[1].background_kind == "risk"
    assert "alert" in plans[1].assets


def test_explicit_visual_overrides_inference():
    slide = SlideModel("强制封面", visual="hero-statement", blocks=[ContentBlock(type="cards", cards=[Card("x")])])
    assert plan_slide(slide, index=1).layout_kind == "hero"
