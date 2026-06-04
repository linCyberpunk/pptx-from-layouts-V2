from pathlib import Path

from gamma_pptx import variants
from gamma_pptx.renderer import PptxRenderer
from gamma_pptx.markdown import parse_markdown
from gamma_pptx.planner import plan_document


SAMPLE = """# Slide 1: 演示
**Visual: hero-statement**

Hello World.

---

# Slide 2: 指标
**Visual: kpi-dashboard**

A: 1
B: 2
C: 3

---

# Slide 3: 卡片
**Visual: cards-3**

[Column 1: A]
- a

[Column 2: B]
- b

[Column 3: C]
- c
"""


def _root() -> Path:
    return Path(__file__).resolve().parents[1]


def test_variant_list_contains_three():
    assert "default" in variants.available()
    assert "minimal" in variants.available()
    assert "bold" in variants.available()


def test_variant_default_is_empty():
    assert variants.get("default") == {}


def test_variant_minimal_has_white_background():
    cfg = variants.get("minimal")
    colors = cfg.get("colors", {})
    assert colors.get("background_overlay") == "FFFFFF"
    assert colors.get("footer_overlay") == "FFFFFF"


def test_variant_bold_highlight():
    cfg = variants.get("bold")
    colors = cfg.get("colors", {})
    assert colors.get("accent") == "FF6B1A"
    assert colors.get("card_line") == "FF6B1A"


def test_each_variant_produces_valid_pptx(tmp_path):
    root = _root()
    template = root / "templates" / "enterprise-blue-20260530.pptx"
    config = root / "templates" / "enterprise-blue-20260530-config.json"
    doc = parse_markdown(SAMPLE)
    plans = plan_document(doc)

    for v_name in variants.available():
        out = tmp_path / f"{v_name}.pptx"
        renderer = PptxRenderer(template_path=template, config_path=config, variant=v_name)
        renderer.render(doc, plans, out)
        assert out.exists()
        assert out.stat().st_size > 5000

    # Renderer without variant defaults to "default"
    renderer_default = PptxRenderer(template_path=template, config_path=config)
    out2 = tmp_path / "implicit_default.pptx"
    renderer_default.render(doc, plans, out2)
    assert out2.exists()


def test_variants_have_different_color_configs():
    d = variants.get("minimal")
    b = variants.get("bold")
    d_colors = d.get("colors", {})
    b_colors = b.get("colors", {})
    assert d_colors["primary"] != b_colors["primary"]