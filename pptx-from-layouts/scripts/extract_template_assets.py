#!/usr/bin/env python3
"""Extract reusable local assets from the active PowerPoint template.

The skill treats ``templates/template1.pptx`` as the source of truth.  This
script unpacks embedded media, profiles example slides, creates lightweight SVG
motifs from non-text vector shapes, and writes a template-specific config that
the generation pipeline can use by default.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import shutil
import zipfile
from datetime import datetime, timezone
from pathlib import Path
from xml.sax.saxutils import escape

from pptx import Presentation

try:
    from PIL import Image
except Exception:  # pragma: no cover - Pillow is optional at import time
    Image = None


EMU_PER_INCH = 914400


def emu_to_inches(value) -> float:
    return round(float(value or 0) / EMU_PER_INCH, 4)


def norm_hex(value: str | None, fallback: str = "4776D0") -> str:
    value = (value or fallback).strip().lstrip("#")
    if len(value) != 6:
        return fallback
    try:
        int(value, 16)
    except ValueError:
        return fallback
    return value.upper()


def shape_color(shape, attr: str) -> str | None:
    try:
        fill = getattr(shape, attr)
        color = fill.fore_color
        if color.type is None:
            return None
        rgb = color.rgb
        return str(rgb) if rgb else None
    except Exception:
        return None


def fill_color(shape) -> str | None:
    try:
        if not shape.fill or shape.fill.type is None:
            return None
    except Exception:
        return None
    return shape_color(shape, "fill")


def line_color(shape) -> str | None:
    try:
        if not shape.line or shape.line.fill.type is None:
            return None
    except Exception:
        return None
    return shape_color(shape.line, "fill")


def shape_record(shape, slide_index: int, shape_index: int) -> dict:
    text = ""
    if getattr(shape, "has_text_frame", False):
        try:
            text = shape.text.strip()
        except Exception:
            text = ""
    image_sha1 = None
    if hasattr(shape, "image"):
        try:
            image_sha1 = hashlib.sha1(shape.image.blob).hexdigest()
        except Exception:
            image_sha1 = None
    return {
        "slide": slide_index,
        "shape": shape_index,
        "name": getattr(shape, "name", ""),
        "shape_type": str(getattr(shape, "shape_type", "")),
        "is_placeholder": bool(getattr(shape, "is_placeholder", False)),
        "has_text": bool(text),
        "image_sha1": image_sha1,
        "position": {
            "left": emu_to_inches(shape.left),
            "top": emu_to_inches(shape.top),
            "width": emu_to_inches(shape.width),
            "height": emu_to_inches(shape.height),
        },
        "fill": fill_color(shape),
        "line": line_color(shape),
    }


def media_category(width: int | None, height: int | None, suffix: str) -> str:
    if not width or not height:
        return "binary"
    area = width * height
    ratio = width / max(height, 1)
    if 1.55 <= ratio <= 1.9 and area >= 1_200_000:
        return "background"
    if 0.7 <= ratio <= 1.35 and area >= 800_000:
        return "photo_square"
    if area <= 320_000 or suffix.lower() in {".svg", ".emf", ".wmf"}:
        return "icon_or_mark"
    return "content_image"


def copy_media(template: Path, output: Path) -> tuple[list[dict], dict[str, str]]:
    media_dir = output / "media"
    media_dir.mkdir(parents=True, exist_ok=True)
    records: list[dict] = []
    sha_to_rel: dict[str, str] = {}
    with zipfile.ZipFile(template) as zf:
        for name in zf.namelist():
            if not name.startswith("ppt/media/") or name.endswith("/"):
                continue
            blob = zf.read(name)
            sha1 = hashlib.sha1(blob).hexdigest()
            src = Path(name)
            suffix = src.suffix.lower() or ".bin"
            out_name = f"{src.stem}-{sha1[:10]}{suffix}"
            out_path = media_dir / out_name
            out_path.write_bytes(blob)
            width = height = None
            mode = None
            if Image is not None:
                try:
                    with Image.open(out_path) as im:
                        width, height = im.size
                        mode = im.mode
                except Exception:
                    pass
            rel = out_path.relative_to(output).as_posix()
            sha_to_rel[sha1] = rel
            records.append({
                "name": out_name,
                "source": name,
                "path": rel,
                "sha1": sha1,
                "bytes": len(blob),
                "width": width,
                "height": height,
                "mode": mode,
                "category": media_category(width, height, suffix),
            })
    return records, sha_to_rel


def svg_for_slide(slide_record: dict, slide_w: float, slide_h: float) -> str:
    parts = [
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {slide_w:.4f} {slide_h:.4f}">',
        '<rect x="0" y="0" width="100%" height="100%" fill="none"/>',
    ]
    for shape in slide_record["shapes"]:
        if shape["is_placeholder"] or shape["has_text"] or shape.get("image_sha1"):
            continue
        pos = shape["position"]
        w = pos["width"]
        h = pos["height"]
        if w <= 0.02 or h <= 0.02:
            continue
        fill = norm_hex(shape.get("fill"), "4776D0")
        line = norm_hex(shape.get("line"), fill)
        opacity = "0.85" if shape.get("fill") else "0"
        stroke_opacity = "0.75" if shape.get("line") else "0"
        name = escape(shape.get("name") or "")
        if "OVAL" in shape.get("shape_type", "").upper():
            parts.append(
                f'<ellipse data-name="{name}" cx="{pos["left"] + w / 2:.4f}" cy="{pos["top"] + h / 2:.4f}" '
                f'rx="{w / 2:.4f}" ry="{h / 2:.4f}" fill="#{fill}" fill-opacity="{opacity}" '
                f'stroke="#{line}" stroke-opacity="{stroke_opacity}" stroke-width="0.015"/>'
            )
        else:
            radius = min(0.12, w / 8, h / 8)
            parts.append(
                f'<rect data-name="{name}" x="{pos["left"]:.4f}" y="{pos["top"]:.4f}" '
                f'width="{w:.4f}" height="{h:.4f}" rx="{radius:.4f}" fill="#{fill}" '
                f'fill-opacity="{opacity}" stroke="#{line}" stroke-opacity="{stroke_opacity}" '
                f'stroke-width="0.015"/>'
            )
    parts.append("</svg>")
    return "\n".join(parts)


def extract_slide_records(prs: Presentation, output: Path, sha_to_rel: dict[str, str]) -> list[dict]:
    motifs_dir = output / "motifs"
    motifs_dir.mkdir(parents=True, exist_ok=True)
    slide_w = emu_to_inches(prs.slide_width)
    slide_h = emu_to_inches(prs.slide_height)
    slides: list[dict] = []
    for si, slide in enumerate(prs.slides, start=1):
        shapes = [shape_record(shape, si, idx) for idx, shape in enumerate(slide.shapes, start=1)]
        for shape in shapes:
            if shape.get("image_sha1") and shape["image_sha1"] in sha_to_rel:
                shape["media_path"] = sha_to_rel[shape["image_sha1"]]
        vector_count = sum(
            1 for s in shapes
            if not s["is_placeholder"] and not s["has_text"] and not s.get("image_sha1")
        )
        picture_count = sum(1 for s in shapes if s.get("image_sha1"))
        text_count = sum(1 for s in shapes if s["has_text"])
        record = {
            "slide": si,
            "layout": slide.slide_layout.name if slide.slide_layout else "",
            "shape_count": len(shapes),
            "vector_count": vector_count,
            "picture_count": picture_count,
            "text_count": text_count,
            "shapes": shapes,
        }
        if vector_count >= 5:
            motif_name = f"sample-slide-{si:03d}.svg"
            (motifs_dir / motif_name).write_text(svg_for_slide(record, slide_w, slide_h), encoding="utf-8")
            record["motif_path"] = f"motifs/{motif_name}"
        slides.append(record)
    return slides


def choose_backgrounds(media: list[dict], output: Path) -> dict[str, str]:
    backgrounds = [
        m for m in media
        if m.get("category") == "background" and m.get("width") and m.get("height")
    ]
    backgrounds.sort(key=lambda m: ((m["width"] or 0) * (m["height"] or 0), m["bytes"]), reverse=True)
    keys = ["cover", "section", "content", "cards", "process", "timeline", "table", "default"]
    result = {}
    for i, key in enumerate(keys):
        if not backgrounds:
            break
        item = backgrounds[i % len(backgrounds)]
        result[key] = f"assets/template1/{item['path']}"
    return result


def rel_from_config(path: Path, config_dir: Path) -> str:
    return Path(os.path.relpath(path.resolve(), config_dir.resolve())).as_posix()


def write_config(template: Path, output: Path, media: list[dict]) -> dict:
    backgrounds = choose_backgrounds(media, output)
    config_dir = output.resolve()
    config = {
        "template_name": "template1-extracted",
        "template_path": rel_from_config(template, config_dir),
        "brand": {
            "primary_color": "4776D0",
            "secondary_color": "0B1F35",
            "accent_color": "5B708B",
            "header_font": "Microsoft YaHei",
            "body_font": "Microsoft YaHei",
        },
        "layout_mappings": {
            "title_cover": {"layout_index": 0, "layout_name": "title-cover"},
            "title_content": {"layout_index": 1, "layout_name": "title-content"},
            "section": {"layout_index": 2, "layout_name": "section"},
            "two_column": {"layout_index": 3, "layout_name": "two-column"},
            "comparison": {"layout_index": 4, "layout_name": "comparison"},
            "content_title": {"layout_index": 7, "layout_name": "content-title"},
            "image_title": {"layout_index": 8, "layout_name": "image-title"},
        },
        "content_type_routing": {
            "title_slide": "title_cover",
            "closing": "section",
            "section_divider": "section",
            "quote": "section",
            "content": "title_content",
            "content_no_image": "title_content",
            "framework": "two_column",
            "framework_2col": "two_column",
            "framework_3col": "title_content",
            "framework_4col": "title_content",
            "framework_5col": "title_content",
            "framework_cards": "title_content",
            "comparison": "comparison",
            "timeline": "title_content",
            "table": "title_content",
            "comparison_tables": "title_content",
            "deliverables": "title_content",
            "story_card": "content_title",
            "table_with_image": "image_title",
        },
        "requires_branding_slide": False,
        "fallback_layout_index": 1,
        "fallback_layout_name": "title-content",
        "auto_beautify": {
            "enabled": True,
            "source": "assets/template1",
            "background_mode": "template_image",
            "background_images": backgrounds,
            "theme": {
                "primary": "4776D0",
                "accent": "28B8E8",
                "dark_text": "0B1F35",
                "muted": "5B708B",
                "panel": "17456F",
                "panel_2": "0E2F52",
                "bg": "071C33",
                "bg_2": "123F72",
            },
        },
    }
    path = output / "template1.config.json"
    path.write_text(json.dumps(config, ensure_ascii=False, indent=2), encoding="utf-8")
    return config


def write_contact_sheet(media: list[dict], output: Path) -> None:
    if Image is None:
        return
    candidates = [m for m in media if m.get("category") in {"background", "content_image", "photo_square"}][:36]
    if not candidates:
        return
    thumb_w, thumb_h = 240, 135
    cols = 6
    rows = (len(candidates) + cols - 1) // cols
    sheet = Image.new("RGB", (cols * thumb_w, rows * (thumb_h + 28)), "white")
    from PIL import ImageDraw
    draw = ImageDraw.Draw(sheet)
    for i, item in enumerate(candidates):
        path = output / item["path"]
        try:
            with Image.open(path) as im:
                im.thumbnail((thumb_w, thumb_h))
                x = (i % cols) * thumb_w + (thumb_w - im.width) // 2
                y = (i // cols) * (thumb_h + 28)
                sheet.paste(im.convert("RGB"), (x, y))
                draw.text(((i % cols) * thumb_w + 4, y + thumb_h + 4), item["name"][:28], fill=(40, 40, 40))
        except Exception:
            continue
    sheet.save(output / "media_contact_sheet.jpg", quality=88)


def main() -> None:
    parser = argparse.ArgumentParser(description="Extract reusable assets from template1.pptx")
    parser.add_argument("--template", default="templates/template1.pptx")
    parser.add_argument("--output", default="assets/template1")
    parser.add_argument("--force", action="store_true", help="Replace the existing output directory")
    args = parser.parse_args()

    template = Path(args.template).resolve()
    output = Path(args.output).resolve()
    if not template.exists():
        raise SystemExit(f"Template not found: {template}")
    if output.exists() and args.force:
        shutil.rmtree(output)
    output.mkdir(parents=True, exist_ok=True)

    media, sha_to_rel = copy_media(template, output)
    prs = Presentation(str(template))
    slides = extract_slide_records(prs, output, sha_to_rel)
    config = write_config(template, output, media)
    write_contact_sheet(media, output)
    template_sha1 = hashlib.sha1(template.read_bytes()).hexdigest()

    manifest = {
        "name": "template1-extracted-assets",
        "source_template": str(template),
        "source_template_sha1": template_sha1,
        "extracted_at": datetime.now(timezone.utc).isoformat(),
        "slide_count": len(prs.slides),
        "layout_count": len(prs.slide_layouts),
        "media_count": len(media),
        "motif_count": sum(1 for s in slides if s.get("motif_path")),
        "background_images": config["auto_beautify"]["background_images"],
        "media": media,
        "slides": slides,
    }
    (output / "manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({
        "output": str(output),
        "media_count": len(media),
        "motif_count": manifest["motif_count"],
        "config": str(output / "template1.config.json"),
        "backgrounds": len(config["auto_beautify"]["background_images"]),
    }, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
