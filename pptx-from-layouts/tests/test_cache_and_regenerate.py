import json
import subprocess
import sys

from gamma_pptx.cache import SlideCache, global_signature, slide_signature
from gamma_pptx.markdown import parse_markdown


SAMPLE = """# Slide 1: 经营复盘
业绩超预期 18%

---
# Slide 2: KPI
可用性：99.9%
响应时长：82ms
闭环率：97%
"""


def test_slide_signature_changes_with_content():
    doc1 = parse_markdown(SAMPLE)
    doc2 = parse_markdown(SAMPLE.replace("18%", "25%"))
    assert slide_signature(doc1.slides[0]) != slide_signature(doc2.slides[0])
    assert slide_signature(doc1.slides[1]) == slide_signature(doc2.slides[1])


def test_global_signature_changes_with_template(tmp_path):
    a = tmp_path / "a.pptx"
    b = tmp_path / "b.pptx"
    a.write_bytes(b"a")
    b.write_bytes(b"aa")
    assert global_signature(a, None) != global_signature(b, None)


def test_cache_detects_changed_slides(tmp_path):
    cache = SlideCache(tmp_path / "cache", None, None)
    doc1 = parse_markdown(SAMPLE)
    for idx, slide in enumerate(doc1.slides):
        cache.write_meta(idx, slide)
    doc2 = parse_markdown(SAMPLE.replace("18%", "25%"))
    assert cache.changed_slides(doc2.slides) == [0]


def test_auto_cache_skips_unchanged_render(tmp_path, skill_dir):
    outline = tmp_path / "outline.md"
    out = tmp_path / "deck.pptx"
    cache_dir = tmp_path / "cache"
    outline.write_text(SAMPLE, encoding="utf-8")
    cmd = [
        sys.executable,
        str(skill_dir / "scripts" / "generate.py"),
        str(outline),
        "-o",
        str(out),
        "--auto-cache",
        "--cache-dir",
        str(cache_dir),
        "--json",
    ]
    first = subprocess.run(cmd, cwd=skill_dir, capture_output=True, text=True, encoding="utf-8")
    assert first.returncode == 0, first.stderr
    second = subprocess.run(cmd, cwd=skill_dir, capture_output=True, text=True, encoding="utf-8")
    assert second.returncode == 0, second.stderr
    result = json.loads(second.stdout)
    assert "render=skipped_by_cache" in result["info"]


def test_cli_writes_content_model_and_layout_plan(tmp_path, skill_dir):
    outline = tmp_path / "outline.md"
    out = tmp_path / "deck.pptx"
    model = tmp_path / "model.json"
    plan = tmp_path / "plan.json"
    outline.write_text(SAMPLE, encoding="utf-8")
    cmd = [
        sys.executable,
        str(skill_dir / "scripts" / "generate.py"),
        str(outline),
        "-o",
        str(out),
        "--content-model",
        str(model),
        "--layout-plan",
        str(plan),
        "--json",
    ]
    result = subprocess.run(cmd, cwd=skill_dir, capture_output=True, text=True, encoding="utf-8")
    assert result.returncode == 0, result.stderr
    assert model.exists() and plan.exists()
    assert json.loads(model.read_text(encoding="utf-8"))["source_path"] == str(outline)
    assert json.loads(plan.read_text(encoding="utf-8"))[1]["layout_kind"] == "metrics"
