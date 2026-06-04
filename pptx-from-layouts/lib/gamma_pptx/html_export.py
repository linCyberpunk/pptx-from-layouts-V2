"""Self-contained HTML viewer export for P2 share link.

Generates a single .html file with per-slide PNG thumbnails embedded as
base64 data URIs. Layout:
- left rail: vertical thumbnail list (clickable)
- right pane: large current slide image + title + prev/next nav
- no external resources, no JavaScript dependencies (vanilla JS)

If thumbnails are missing or empty, emits a placeholder HTML that lists
slide titles only.
"""

from __future__ import annotations

import base64
import html
from pathlib import Path

from .model import DocumentModel


_TEMPLATE = """<!doctype html>
<html lang="zh">
<head>
<meta charset="utf-8">
<title>{title}</title>
<style>
* {{ box-sizing: border-box; margin: 0; padding: 0; }}
body {{ font-family: "Microsoft YaHei", "PingFang SC", sans-serif; background: #0f1822; color: #eaf0f7; }}
.app {{ display: grid; grid-template-columns: 240px 1fr; height: 100vh; }}
.rail {{ background: #11202f; border-right: 1px solid #1e3247; overflow-y: auto; padding: 12px 8px; }}
.rail h1 {{ font-size: 14px; color: #8aa6c4; padding: 8px 6px 14px; font-weight: 600; }}
.thumb {{ display: block; width: 100%; margin-bottom: 8px; cursor: pointer; border: 2px solid transparent; border-radius: 4px; overflow: hidden; background: #1a2c40; }}
.thumb.active {{ border-color: #4e8ad1; }}
.thumb img {{ display: block; width: 100%; height: auto; }}
.thumb-empty {{ padding: 18px 10px; font-size: 12px; color: #6a8aab; text-align: center; }}
.thumb-label {{ padding: 6px 8px; font-size: 11px; color: #a4bdd6; line-height: 1.35; }}
.main {{ display: flex; flex-direction: column; align-items: center; justify-content: center; padding: 24px; }}
.stage {{ max-width: 1180px; width: 100%; background: #060e16; border-radius: 8px; padding: 16px; box-shadow: 0 8px 32px rgba(0,0,0,.45); }}
.stage img {{ display: block; width: 100%; height: auto; border-radius: 4px; }}
.stage .placeholder {{ padding: 80px 24px; text-align: center; color: #98b3cf; }}
.title {{ font-size: 18px; margin-top: 16px; color: #ffffff; }}
.subtitle {{ font-size: 13px; margin-top: 4px; color: #88a5c2; }}
.nav {{ margin-top: 16px; display: flex; gap: 12px; align-items: center; justify-content: center; font-size: 13px; color: #c2d4e8; }}
.nav button {{ background: #1e3a5a; color: #eaf0f7; border: 1px solid #2c557d; padding: 8px 18px; border-radius: 4px; cursor: pointer; font-size: 13px; }}
.nav button:hover {{ background: #2c557d; }}
.nav button:disabled {{ opacity: 0.35; cursor: not-allowed; }}
</style>
</head>
<body>
<div class="app">
  <aside class="rail">
    <h1>{title}</h1>
    {rail_items}
  </aside>
  <main class="main">
    <div class="stage" id="stage">
      <div id="image-wrap">{initial_image}</div>
      <div class="title" id="title">{first_title}</div>
      <div class="subtitle" id="subtitle">第 1 / {total} 页</div>
      <div class="nav">
        <button id="prev">上一页</button>
        <span id="counter">1 / {total}</span>
        <button id="next">下一页</button>
      </div>
    </div>
  </main>
</div>
<script>
const slides = {slides_json};
let current = 0;
const stageImg = document.getElementById("image-wrap");
const title = document.getElementById("title");
const subtitle = document.getElementById("subtitle");
const counter = document.getElementById("counter");
const prev = document.getElementById("prev");
const next = document.getElementById("next");
const thumbs = document.querySelectorAll(".thumb");

function show(i) {{
  if (i < 0 || i >= slides.length) return;
  current = i;
  const slide = slides[i];
  if (slide.image) {{
    stageImg.innerHTML = '<img src="' + slide.image + '" alt="slide ' + (i+1) + '">';
  }} else {{
    stageImg.innerHTML = '<div class="placeholder">无缩略图<br><span style="font-size:12px">运行时未生成 PNG（缺少 LibreOffice）</span></div>';
  }}
  title.textContent = slide.title;
  subtitle.textContent = '第 ' + (i+1) + ' / ' + slides.length + ' 页';
  counter.textContent = (i+1) + ' / ' + slides.length;
  prev.disabled = i === 0;
  next.disabled = i === slides.length - 1;
  thumbs.forEach((t, idx) => t.classList.toggle("active", idx === i));
}}

prev.addEventListener("click", () => show(current - 1));
next.addEventListener("click", () => show(current + 1));
thumbs.forEach((t, idx) => t.addEventListener("click", () => show(idx)));
document.addEventListener("keydown", (e) => {{
  if (e.key === "ArrowLeft") show(current - 1);
  if (e.key === "ArrowRight" || e.key === " ") show(current + 1);
}});
show(0);
</script>
</body>
</html>
"""


def _img_data_uri(path: Path | None) -> str:
    if not path or not path.exists():
        return ""
    data = path.read_bytes()
    b64 = base64.b64encode(data).decode("ascii")
    return f"data:image/png;base64,{b64}"


def export_html(doc: DocumentModel, thumbnails: list[Path], output_path: Path, title: str | None = None) -> Path:
    deck_title = title or doc.title or (doc.slides[0].title if doc.slides else "Deck")
    n = len(doc.slides)
    if n == 0:
        output_path.write_text("<html><body>(empty deck)</body></html>", encoding="utf-8")
        return output_path

    thumb_pad = list(thumbnails) + [None] * (n - len(thumbnails))
    rail_html: list[str] = []
    slides_json: list[dict] = []
    for i, (slide, thumb) in enumerate(zip(doc.slides, thumb_pad)):
        uri = _img_data_uri(thumb)
        if uri:
            rail_html.append(
                f'<div class="thumb"><img src="{uri}" alt="slide {i+1}">'
                f'<div class="thumb-label">{i+1}. {html.escape(slide.title)}</div></div>'
            )
        else:
            rail_html.append(
                f'<div class="thumb"><div class="thumb-empty">第 {i+1} 页</div>'
                f'<div class="thumb-label">{html.escape(slide.title)}</div></div>'
            )
        slides_json.append({"title": slide.title, "image": uri})

    import json
    initial_img = (
        f'<img src="{slides_json[0]["image"]}" alt="slide 1">'
        if slides_json[0]["image"]
        else '<div class="placeholder">无缩略图<br><span style="font-size:12px">运行时未生成 PNG（缺少 LibreOffice）</span></div>'
    )

    body = _TEMPLATE.format(
        title=html.escape(deck_title),
        rail_items="\n    ".join(rail_html),
        initial_image=initial_img,
        first_title=html.escape(doc.slides[0].title),
        total=n,
        slides_json=json.dumps(slides_json, ensure_ascii=False),
    )
    output_path.write_text(body, encoding="utf-8")
    return output_path
