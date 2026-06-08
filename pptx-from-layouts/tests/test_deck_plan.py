from gamma_pptx.deck_plan import DeckBlock, DeckPlan, DeckSlide, deck_plan_from_dict, deck_plan_to_document, document_to_deck_plan, to_json
from gamma_pptx.llm_planner import HeuristicPlanner
from gamma_pptx.markdown import parse_markdown


def test_deck_plan_to_document_maps_core_intents():
    plan = DeckPlan(
        title="Demo",
        audience="executive",
        slides=[
            DeckSlide(intent="cover", title="封面", key_message="一句话结论"),
            DeckSlide(intent="metrics_dashboard", title="指标", blocks=[DeckBlock(kind="metric", metrics=[{"label": "可用性", "value": "99.9%"}])]),
            DeckSlide(intent="table_report", title="明细", blocks=[DeckBlock(kind="table", table={"headers": ["A"], "rows": [["1"]]})]),
        ],
    )
    doc = deck_plan_to_document(plan)
    assert doc.slides[0].visual == "hero-statement"
    assert doc.slides[1].visual == "kpi-dashboard"
    assert doc.slides[1].blocks[0].metrics[0].value == "99.9%"
    assert doc.slides[2].visual == "table"


def test_deck_plan_json_roundtrip():
    raw = {
        "title": "Demo",
        "audience": "general",
        "slides": [{"intent": "executive_summary", "title": "摘要", "blocks": [{"kind": "cards", "cards": [{"title": "A", "bullets": ["B"]}]}]}],
    }
    plan = deck_plan_from_dict(raw)
    assert to_json(plan)["slides"][0]["blocks"][0]["cards"][0]["title"] == "A"


def test_heuristic_planner_no_network_from_markdown():
    doc = parse_markdown("# Slide 1: 首页\n一句话\n\n---\n# Slide 2: 指标\n可用性: 99.9%")
    plan = document_to_deck_plan(doc, audience="executive")
    assert plan.audience == "executive"
    assert len(plan.slides) == 2
    heuristic = HeuristicPlanner().plan("# Slide 1: 首页\n一句话", audience="executive")
    assert heuristic.slides[0].intent == "cover"

