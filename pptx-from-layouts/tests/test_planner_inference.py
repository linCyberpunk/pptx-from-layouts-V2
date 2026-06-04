from gamma_pptx.markdown import parse_markdown
from gamma_pptx.planner import plan_document, plan_slide, _infer_visual
from gamma_pptx.model import SlideModel, ContentBlock, Card, Metric, ChartSpec, TableSpec


def _slide(title="T", blocks=None, visual="auto"):
    return SlideModel(title=title, visual=visual, blocks=blocks or [])


def test_infer_first_slide_is_hero():
    s = _slide(blocks=[ContentBlock(type="text", text="一句话观点")])
    assert _infer_visual(s, 0) == "hero-statement"


def test_infer_three_metrics_to_kpi():
    s = _slide(blocks=[ContentBlock(type="metric", metrics=[
        Metric(label="可用性", value="99%"),
        Metric(label="时延", value="80ms"),
        Metric(label="闭环", value="92%"),
    ])])
    assert _infer_visual(s, 1) == "kpi-dashboard"


def test_infer_columns_to_cards_n():
    cards = [Card(title=f"C{i}", bullets=["a"]) for i in range(3)]
    s = _slide(blocks=[ContentBlock(type="cards", cards=cards)])
    assert _infer_visual(s, 1) == "cards-3"


def test_infer_chart_block_to_chart_bar():
    s = _slide(blocks=[ContentBlock(type="chart", chart=ChartSpec(
        chart_type="bar", title="t", categories=["A"], series=[{"name": "s", "values": [1]}]
    ))])
    assert _infer_visual(s, 2) == "chart-bar"


def test_infer_table_block_to_table():
    s = _slide(blocks=[ContentBlock(type="table", table=TableSpec(headers=["a"], rows=[["1"]]))])
    assert _infer_visual(s, 2) == "table"


def test_infer_bullets_fallback():
    s = _slide(blocks=[ContentBlock(type="text", bullets=["a", "b", "c", "d"])])
    assert _infer_visual(s, 3) == "bullets"


def test_explicit_visual_overrides_inference():
    s = _slide(visual="hero-statement", blocks=[ContentBlock(type="cards", cards=[Card(title="x")])])
    plan = plan_slide(s, index=1)
    assert plan.layout_kind == "hero"


def test_plan_document_routes_no_visual_outline():
    text = """# Slide 1: 季度复盘

本季度业绩超预期 18%。

---

# Slide 2: KPI

可用性：99.97%
时延：84ms
闭环：92%

---

# Slide 3: 并列模块

[Column 1: A]
- a1

[Column 2: B]
- b1
"""
    doc = parse_markdown(text)
    plans = plan_document(doc)
    assert plans[0].layout_kind == "hero"
    assert plans[1].layout_kind == "metrics"
    assert plans[2].layout_kind == "cards"
