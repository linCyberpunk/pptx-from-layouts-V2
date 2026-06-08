from __future__ import annotations

import base64
import html
import json
from pathlib import Path

from .model import DocumentModel


TEMPLATE = """<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{title}</title>
<style>
body{{margin:0;font-family:Segoe UI,Arial,sans-serif;background:#0b1424;color:#eaf1ff}}
.app{{display:grid;grid-template-columns:220px 1fr;min-height:100vh}}
.rail{{background:#07101f;border-right:1px solid #1d3352;padding:14px;overflow:auto}}
.thumb{{border:1px solid #284365;border-radius:8px;margin-bottom:12px;padding:8px;background:#101d31;cursor:pointer}}
.thumb img{{width:100%;display:block;border-radius:4px}}
.thumb-empty{{height:86px;display:flex;align-items:center;justify-content:center;background:#17253a;border-radius:4px;color:#8fa9cf}}
.thumb-label{{font-size:12px;line-height:1.35;margin-top:6px;color:#c7d8f2}}
.main{{padding:20px 28px}}
.top{{display:flex;align-items:center;justify-content:space-between;margin-bottom:16px}}
.stage{{background:#07101f;border:1px solid #29466e;border-radius:10px;min-height:72vh;display:flex;align-items:center;justify-content:center;padding:18px}}
.stage img{{max-width:100%;max-height:78vh;border-radius:6px;box-shadow:0 16px 40px rgba(0,0,0,.32)}}
.placeholder{{text-align:center;color:#a9bedc;font-size:18px;line-height:1.6}}
button{{background:#1f5fbf;color:white;border:0;border-radius:6px;padding:8px 12px;cursor:pointer}}
@media(max-width:760px){{.app{{grid-template-columns:1fr}}.rail{{display:flex;gap:10px;overflow-x:auto}}.thumb{{min-width:160px}}}}
</style>
</head>
<body>
<div class="app">
<aside class="rail">{rail_items}</aside>
<main class="main">
<div class="top"><h1 id="slideTitle">{first_title}</h1><span id="count">1 / {total}</span></div>
<div class="stage" id="stage">{initial_image}</div>
</main>
</div>
<script>
const slides = {slides_json};
document.querySelectorAll('.thumb').forEach((el, i) => {{
  el.addEventListener('click', () => {{
    const s = slides[i];
    document.getElementById('slideTitle').textContent = s.title;
    document.getElementById('count').textContent = `${{i + 1}} / ${{slides.length}}`;
    document.getElementById('stage').innerHTML = s.image
      ? `<img src="${{s.image}}" alt="slide ${{i + 1}}">`
      : '<div class="placeholder">No slide thumbnail<br><span style="font-size:12px">Install LibreOffice to export PNG previews.</span></div>';
  }});
}});
</script>
</body>
</html>
"""


def export_html(doc: DocumentModel, thumbnails: list[Path], output_path: Path, title: str | None = None) -> Path:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    deck_title = title or doc.title or (doc.slides[0].title if doc.slides else "Deck")
    if not doc.slides:
        output_path.write_text("<html><body>(empty deck)</body></html>", encoding="utf-8")
        return output_path

    rail: list[str] = []
    slides_json: list[dict[str, str]] = []
    padded = list(thumbnails) + [None] * (len(doc.slides) - len(thumbnails))
    for idx, (slide, thumb) in enumerate(zip(doc.slides, padded), 1):
        uri = _img_data_uri(thumb)
        if uri:
            rail.append(f'<div class="thumb"><img src="{uri}" alt="slide {idx}"><div class="thumb-label">{idx}. {html.escape(slide.title)}</div></div>')
        else:
            rail.append(f'<div class="thumb"><div class="thumb-empty">Slide {idx}</div><div class="thumb-label">{html.escape(slide.title)}</div></div>')
        slides_json.append({"title": slide.title, "image": uri})

    first = slides_json[0]
    initial = (
        f'<img src="{first["image"]}" alt="slide 1">'
        if first["image"]
        else '<div class="placeholder">No slide thumbnail<br><span style="font-size:12px">Install LibreOffice to export PNG previews.</span></div>'
    )
    output_path.write_text(
        TEMPLATE.format(
            title=html.escape(deck_title),
            rail_items="\n".join(rail),
            first_title=html.escape(doc.slides[0].title),
            total=len(doc.slides),
            initial_image=initial,
            slides_json=_safe_script_json(slides_json),
        ),
        encoding="utf-8",
    )
    return output_path


def _img_data_uri(path: Path | None) -> str:
    if not path or not path.exists():
        return ""
    return "data:image/png;base64," + base64.b64encode(path.read_bytes()).decode("ascii")


def _safe_script_json(value) -> str:
    return (
        json.dumps(value, ensure_ascii=False)
        .replace("<", "\\u003C")
        .replace(">", "\\u003E")
        .replace("&", "\\u0026")
    )
