from __future__ import annotations

import hashlib
import json
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from pptx import Presentation


EMU_PER_INCH = 914400


def analyze_template(template: Path, out_dir: Path) -> dict[str, Path]:
    template = Path(template).resolve()
    out_dir = Path(out_dir).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    (out_dir / "preview").mkdir(exist_ok=True)
    (out_dir / "backgrounds").mkdir(exist_ok=True)
    (out_dir / "motifs").mkdir(exist_ok=True)

    prs = Presentation(str(template))
    profile = _build_profile(prs, template)
    digest = {
        "template_id": profile["template_id"],
        "source_pptx": str(template),
        "sha1": hashlib.sha1(template.read_bytes()).hexdigest(),
        "slides": len(prs.slides),
        "layouts": len(prs.slide_layouts),
        "analyzed_at": datetime.now(timezone.utc).isoformat(),
    }
    asset_manifest = {"template_id": profile["template_id"], "backgrounds": profile.get("backgrounds", {}), "decorations": profile.get("decorations", [])}

    profile_path = out_dir / "template_profile.json"
    digest_path = out_dir / "digest.json"
    manifest_path = out_dir / "asset_manifest.json"
    profile_path.write_text(json.dumps(profile, ensure_ascii=False, indent=2), encoding="utf-8")
    digest_path.write_text(json.dumps(digest, ensure_ascii=False, indent=2), encoding="utf-8")
    manifest_path.write_text(json.dumps(asset_manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    return {"template_profile": profile_path, "digest": digest_path, "asset_manifest": manifest_path}


def _build_profile(prs: Presentation, template: Path) -> dict[str, Any]:
    slide_w = _emu_to_inches(prs.slide_width)
    slide_h = _emu_to_inches(prs.slide_height)
    layouts = []
    for idx, layout in enumerate(prs.slide_layouts):
        placeholders = {}
        for shape in layout.shapes:
            if not getattr(shape, "is_placeholder", False):
                continue
            name = _placeholder_name(shape)
            placeholders[name] = [_emu_to_inches(shape.left), _emu_to_inches(shape.top), _emu_to_inches(shape.width), _emu_to_inches(shape.height)]
        layouts.append({"layout_id": f"template_layout_{idx:02d}", "name": layout.name, "category": _layout_category(layout.name, placeholders), "placeholders": placeholders})

    return {
        "template_id": template.stem,
        "source_pptx": template.name,
        "page_size": {"w": slide_w, "h": slide_h},
        "theme": {
            "fonts": {"latin": "Aptos", "east_asian": "Microsoft YaHei"},
            "colors": {"primary": "#4874CB", "accent": "#30C0B4", "background": "#071A2E", "title": "#FFFFFF", "body": "#0B1F35"},
        },
        "safe_area": {"x": 0.65, "y": 0.45, "w": max(0, slide_w - 1.30), "h": max(0, slide_h - 0.90)},
        "logo": None,
        "backgrounds": {},
        "decorations": [],
        "layouts": layouts,
    }


def _placeholder_name(shape) -> str:
    raw = str(getattr(shape, "name", "") or "").lower()
    if "title" in raw or "标题" in raw:
        return "title"
    if "subtitle" in raw or "副标题" in raw:
        return "subtitle"
    if "footer" in raw or "页脚" in raw:
        return "footer"
    if "date" in raw or "日期" in raw:
        return "date"
    return raw.replace(" ", "_") or "placeholder"


def _layout_category(name: str, placeholders: dict[str, Any]) -> str:
    lowered = (name or "").lower()
    if "cover" in lowered or "title" in lowered or "标题" in lowered:
        return "cover"
    if "section" in lowered or "节" in lowered:
        return "section"
    if "two" in lowered or "两" in lowered:
        return "comparison"
    if "image" in lowered or "picture" in lowered or "图片" in lowered:
        return "image"
    if "title" in placeholders and len(placeholders) <= 2:
        return "section"
    return "content"


def _emu_to_inches(value) -> float:
    return round(float(value or 0) / EMU_PER_INCH, 4)

