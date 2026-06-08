from gamma_pptx.ir_builder import build_ir_deck
from gamma_pptx.layout_registry import default_layout_registry
from gamma_pptx.markdown import parse_markdown
from gamma_pptx.planner import plan_document
from gamma_pptx.slide_ir import IRDeck, IRElement, IRSlide, Rect, ir_deck_from_dict, to_json


def test_ir_roundtrip_dataclasses():
    ir = IRDeck(title="Demo", slides=[IRSlide(slide_no=1, title="A", layout_id="content_basic", elements=[IRElement(id="e1", type="text", rect=Rect(1, 2, 3, 4), text="hello")])])
    restored = ir_deck_from_dict(to_json(ir))
    assert restored.slides[0].elements[0].rect.w == 3


def test_layout_registry_loads_default_layouts(skill_dir):
    registry = default_layout_registry(skill_dir)
    assert registry.get("cards_4").slots["card_1"].w > 1
    chosen = registry.choose(intent="metrics_dashboard", content_stats={"metrics": 6})
    assert chosen.layout_id == "metrics_6"


def test_ir_builder_maps_cards_to_slots(skill_dir):
    doc = parse_markdown(
        """# Slide 1: 摘要
**Visual: cards-4**

[Column 1: A]
- a
[Column 2: B]
- b
"""
    )
    plans = plan_document(doc)
    ir = build_ir_deck(doc, plans, default_layout_registry(skill_dir))
    assert ir.slides[0].layout_id in {"cover_hero", "cards_4"}
    assert any(element.type in {"card", "title", "text"} for element in ir.slides[0].elements)

