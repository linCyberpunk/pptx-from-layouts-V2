import zipfile

from gamma_pptx import variants
from gamma_pptx.markdown import parse_markdown
from gamma_pptx.planner import plan_document
from gamma_pptx.renderer import PptxRenderer


SAMPLE = """# Slide 1: 视觉测试
**Visual: hero-statement**
企业汇报风格测试
"""


def test_variant_list():
    assert variants.available() == ["default", "minimal", "bold"]


def test_minimal_disables_template_backgrounds():
    cfg = variants.get("minimal")
    assert cfg["background"]["use_template_images"] is False
    assert cfg["colors"]["background_overlay"] == "FFFFFF"


def test_variants_render_valid_pptx(tmp_path, template_path, template_config_path):
    doc = parse_markdown(SAMPLE)
    plans = plan_document(doc)
    for name in variants.available():
        out = tmp_path / f"{name}.pptx"
        PptxRenderer(template_path, template_config_path, variant=name).render(doc, plans, out)
        assert out.exists() and out.stat().st_size > 5000


def test_minimal_has_no_template_background_picture(tmp_path, template_path, template_config_path):
    doc = parse_markdown(SAMPLE)
    out = tmp_path / "minimal.pptx"
    PptxRenderer(template_path, template_config_path, variant="minimal").render(doc, plan_document(doc), out)
    with zipfile.ZipFile(out) as zf:
        rel_xml = zf.read("ppt/slides/_rels/slide1.xml.rels").decode("utf-8", errors="replace")
    assert "cover" not in rel_xml.lower()
