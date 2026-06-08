from pathlib import Path

from PIL import Image

from gamma_pptx.html_export import export_html
from gamma_pptx.markdown import parse_markdown


def test_export_html_without_thumbnails(tmp_path):
    doc = parse_markdown("# Slide 1: A\nhello")
    out = tmp_path / "deck.html"
    export_html(doc, [], out)
    html = out.read_text(encoding="utf-8")
    assert "No slide thumbnail" in html
    assert "Slide 1" in html


def test_export_html_escapes_script_breakout(tmp_path):
    doc = parse_markdown("# Slide 1: </script><script>alert(1)</script>\nhello")
    out = tmp_path / "deck.html"
    export_html(doc, [], out)
    html = out.read_text(encoding="utf-8")
    assert "</script><script>alert" not in html
    assert "\\u003C/script" in html


def test_export_html_with_thumbnail(tmp_path):
    doc = parse_markdown("# Slide 1: A\nhello")
    png = tmp_path / "slide.png"
    Image.new("RGB", (200, 120), "white").save(png)
    out = tmp_path / "deck.html"
    export_html(doc, [png], out)
    assert "data:image/png;base64" in out.read_text(encoding="utf-8")
