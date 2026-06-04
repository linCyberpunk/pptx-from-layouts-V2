from pathlib import Path

from pptx import Presentation

from gamma_pptx.cache import SlideCache, slide_signature, global_signature
from gamma_pptx.markdown import parse_markdown
from gamma_pptx.planner import plan_document
from gamma_pptx.renderer import PptxRenderer


SAMPLE_OUTLINE = """# Slide 1: 季度复盘
**Visual: hero-statement**

业绩超预期 18%。

---

# Slide 2: KPI
**Visual: kpi-dashboard**

可用性：99.97%
时延：84ms
闭环：92%

---

# Slide 3: 并行能力
**Visual: cards-3**

[Column 1: 稳定]
- a

[Column 2: 效率]
- b

[Column 3: 质量]
- c
"""

MODIFIED_OUTLINE = SAMPLE_OUTLINE.replace("业绩超预期 18%。", "业绩超预期 25%。")


def _root() -> Path:
    return Path(__file__).resolve().parents[1]


def test_slide_signature_changes_with_content():
    doc1 = parse_markdown(SAMPLE_OUTLINE)
    doc2 = parse_markdown(MODIFIED_OUTLINE)
    sig1 = slide_signature(doc1.slides[0])
    sig2 = slide_signature(doc2.slides[0])
    assert sig1 != sig2
    # untouched slides keep same signature
    assert slide_signature(doc1.slides[1]) == slide_signature(doc2.slides[1])
    assert slide_signature(doc1.slides[2]) == slide_signature(doc2.slides[2])


def test_global_signature_changes_with_template(tmp_path):
    t1 = tmp_path / "t1.pptx"
    t1.write_bytes(b"a" * 100)
    t2 = tmp_path / "t2.pptx"
    t2.write_bytes(b"a" * 200)
    assert global_signature(t1, None) != global_signature(t2, None)


def test_cache_detects_changed_slides(tmp_path):
    cache = SlideCache(root=tmp_path / "cache", template_path=None, config_path=None)
    doc1 = parse_markdown(SAMPLE_OUTLINE)
    for i, s in enumerate(doc1.slides):
        cache.write_meta(i, s)
    doc2 = parse_markdown(MODIFIED_OUTLINE)
    changed = cache.changed_slides(doc2.slides)
    assert changed == [0]


def test_regenerate_slides_replaces_only_target(tmp_path):
    root = _root()
    template = root / "templates" / "enterprise-blue-20260530.pptx"
    config = root / "templates" / "enterprise-blue-20260530-config.json"
    out = tmp_path / "deck.pptx"

    doc1 = parse_markdown(SAMPLE_OUTLINE)
    plans1 = plan_document(doc1)
    renderer = PptxRenderer(template_path=template, config_path=config)
    renderer.render(doc1, plans1, out)
    prs_before = Presentation(str(out))
    title_before = prs_before.slides[0].shapes.title.text if prs_before.slides[0].shapes.title else ""
    n_slides_before = len(prs_before.slides)
    assert n_slides_before == 3

    doc2 = parse_markdown(MODIFIED_OUTLINE.replace("Slide 1: 季度复盘", "Slide 1: 季度复盘 V2"))
    plans2 = plan_document(doc2)
    replaced = renderer.regenerate_slides(doc2, plans2, out, out, [0])
    assert replaced == [0]

    prs_after = Presentation(str(out))
    assert len(prs_after.slides) == n_slides_before
    title_after = prs_after.slides[0].shapes.title.text if prs_after.slides[0].shapes.title else ""
    if title_before:
        assert title_after != title_before or "V2" in _all_text(prs_after.slides[0])

    # slide 2 & 3 should keep visible text intact
    for idx in (1, 2):
        text = _all_text(prs_after.slides[idx])
        assert ("KPI" in text or "可用性" in text) if idx == 1 else ("稳定" in text or "效率" in text or "质量" in text)


def _all_text(slide) -> str:
    out: list[str] = []
    for shape in slide.shapes:
        if shape.has_text_frame:
            for para in shape.text_frame.paragraphs:
                for run in para.runs:
                    out.append(run.text)
    return " ".join(out)
