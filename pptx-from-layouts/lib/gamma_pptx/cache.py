"""Slide-level content hashing & thumbnail cache for P1b regeneration.

Cache key strategy:
- For each SlideModel, compute SHA256 over (title, visual, blocks JSON).
- Combine with template_path mtime+size and config_path mtime+size as global signature.
- Per-slide cache directory: <skill_root>/.cache/gamma/{global_sig}/{slide_index}_{slide_hash}/

What we cache:
- thumbnail.png (rendered via soffice if available; optional)
- meta.json (slide signature, render timestamp)

The cache does NOT store rendered slide XML — full pptx regeneration is still
required when any slide changes. The cache exists to (a) detect which slides
actually need re-rendering, and (b) speed up thumbnail generation for HTML
export (P2).
"""

from __future__ import annotations

import hashlib
import json
import os
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from .model import ContentBlock, SlideModel


def _block_signature(block: ContentBlock) -> dict[str, Any]:
    sig: dict[str, Any] = {"type": block.type}
    if block.text:
        sig["text"] = block.text
    if block.bullets:
        sig["bullets"] = list(block.bullets)
    if block.metrics:
        sig["metrics"] = [{"label": m.label, "value": m.value, "note": m.note} for m in block.metrics]
    if block.cards:
        sig["cards"] = [{"title": c.title, "bullets": list(c.bullets)} for c in block.cards]
    if block.chart:
        sig["chart"] = {
            "chart_type": block.chart.chart_type,
            "title": block.chart.title,
            "categories": list(block.chart.categories),
            "series": list(block.chart.series),
        }
    if block.table:
        sig["table"] = {"headers": list(block.table.headers), "rows": [list(r) for r in block.table.rows]}
    if block.image:
        sig["image"] = {"path": block.image.path, "role": block.image.role, "caption": block.image.caption}
    return sig


def slide_signature(slide: SlideModel) -> str:
    payload = {
        "title": slide.title,
        "visual": slide.visual,
        "subtitle": slide.subtitle,
        "blocks": [_block_signature(b) for b in slide.blocks],
    }
    blob = json.dumps(payload, ensure_ascii=False, sort_keys=True)
    return hashlib.sha256(blob.encode("utf-8")).hexdigest()[:16]


def _path_signature(path: Path | None) -> str:
    if not path or not path.exists():
        return "none"
    stat = path.stat()
    return f"{int(stat.st_mtime)}-{stat.st_size}"


def global_signature(template_path: Path | None, config_path: Path | None) -> str:
    blob = f"{_path_signature(template_path)}|{_path_signature(config_path)}"
    return hashlib.sha256(blob.encode("utf-8")).hexdigest()[:12]


@dataclass
class SlideCache:
    root: Path
    template_path: Path | None
    config_path: Path | None
    _global_sig: str = field(init=False)

    def __post_init__(self) -> None:
        self._global_sig = global_signature(self.template_path, self.config_path)
        self.root.mkdir(parents=True, exist_ok=True)

    @property
    def base_dir(self) -> Path:
        d = self.root / self._global_sig
        d.mkdir(parents=True, exist_ok=True)
        return d

    def slide_dir(self, index: int, sig: str) -> Path:
        d = self.base_dir / f"{index:03d}_{sig}"
        d.mkdir(parents=True, exist_ok=True)
        return d

    def is_fresh(self, index: int, slide: SlideModel) -> bool:
        sig = slide_signature(slide)
        meta = self.slide_dir(index, sig) / "meta.json"
        return meta.exists()

    def write_meta(self, index: int, slide: SlideModel, extra: dict[str, Any] | None = None) -> None:
        sig = slide_signature(slide)
        meta_path = self.slide_dir(index, sig) / "meta.json"
        meta_path.write_text(
            json.dumps({"title": slide.title, "visual": slide.visual, "sig": sig, **(extra or {})}, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )

    def thumbnail_path(self, index: int, slide: SlideModel) -> Path:
        sig = slide_signature(slide)
        return self.slide_dir(index, sig) / "thumbnail.png"

    def changed_slides(self, slides: list[SlideModel]) -> list[int]:
        """Return 0-based indices of slides whose signature is NOT in cache."""
        return [i for i, s in enumerate(slides) if not self.is_fresh(i, s)]


def default_cache_root(skill_dir: Path) -> Path:
    env = os.environ.get("GAMMA_CACHE_DIR")
    if env:
        return Path(env).expanduser().resolve()
    return skill_dir / ".cache" / "gamma"
