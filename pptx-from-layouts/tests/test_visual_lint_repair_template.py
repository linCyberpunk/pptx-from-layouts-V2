from pathlib import Path

from PIL import Image

from gamma_pptx.repair import RepairEngine
from gamma_pptx.slide_ir import IRDeck, IRElement, IRSlide, Rect
from gamma_pptx.template_analyzer import analyze_template
from gamma_pptx.visual_lint import analyze_pngs
from gamma_pptx.visual_lint.export import export_pptx_to_pngs


def test_visual_lint_analyzes_png(tmp_path):
    img = tmp_path / "slide.png"
    Image.new("RGB", (400, 225), "white").save(img)
    report = analyze_pngs([img])
    assert report.slides[0].slide_no == 1
    assert report.score <= 100


def test_visual_export_missing_pptx_degrades(tmp_path):
    images, error = export_pptx_to_pngs(tmp_path / "missing.pptx", tmp_path / "render")
    assert images == []
    assert error


def test_repair_engine_marks_ir_actions():
    ir = IRDeck(title="Demo", slides=[IRSlide(slide_no=1, title="A", layout_id="content_basic", elements=[IRElement(id="e1", type="text", rect=Rect(1, 1, 2, 2), text="x")])])
    report = {"slides": [{"slide_no": 1, "issues": [{"code": "high_visual_density"}]}]}
    engine = RepairEngine()
    repaired = engine.repair_ir(ir, report)
    assert repaired.slides[0].elements[0].style["font_scale"] == 0.92
    assert engine.report.actions


def test_analyze_template_outputs_profile(tmp_path, template_path):
    outputs = analyze_template(template_path, tmp_path / "profile")
    assert outputs["template_profile"].exists()
    assert outputs["digest"].exists()

