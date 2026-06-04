from pathlib import Path

from gamma_pptx.html_export import export_html
from gamma_pptx.markdown import parse_markdown


SAMPLE = """# Slide 1: 标题页
**Visual: hero-statement**

核心观点。

---

# Slide 2: 数据
**Visual: kpi-dashboard**

A：1
B：2
C：3

---

# Slide 3: 结尾
**Visual: bullets**

- one
- two
"""


def test_export_html_without_thumbnails(tmp_path):
    doc = parse_markdown(SAMPLE)
    out = tmp_path / "viewer.html"
    export_html(doc, [], out)
    body = out.read_text(encoding="utf-8")
    assert "<title>标题页</title>" in body or "标题页" in body
    assert "数据" in body
    assert "结尾" in body
    assert "无缩略图" in body  # placeholder shown
    # JSON for navigation must include 3 entries
    assert body.count('"title"') >= 3


def test_export_html_with_thumbnails(tmp_path):
    doc = parse_markdown(SAMPLE)
    fake_png = tmp_path / "fake.png"
    # 1x1 transparent PNG bytes
    fake_png.write_bytes(bytes.fromhex(
        "89504e470d0a1a0a0000000d4948445200000001000000010806000000"
        "1f15c4890000000d49444154789c63000100000005000100"
        "0d0a2db40000000049454e44ae426082"
    ))
    out = tmp_path / "viewer.html"
    export_html(doc, [fake_png, fake_png, fake_png], out)
    body = out.read_text(encoding="utf-8")
    assert "data:image/png;base64," in body
    assert body.count("data:image/png;base64,") >= 3
    assert "无缩略图" not in body or body.count("data:image/png;base64,") >= 3


def test_export_html_empty_deck(tmp_path):
    from gamma_pptx.model import DocumentModel
    out = tmp_path / "empty.html"
    export_html(DocumentModel(), [], out)
    body = out.read_text(encoding="utf-8")
    assert "empty" in body.lower()
