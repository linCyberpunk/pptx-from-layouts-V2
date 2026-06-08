from __future__ import annotations

import hashlib
import json
import os
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from .model import ContentBlock, SlideModel


def slide_signature(slide: SlideModel) -> str:
    payload = {
        "title": slide.title,
        "visual": slide.visual,
        "subtitle": slide.subtitle,
        "notes": list(slide.notes),
        "blocks": [_block_signature(block) for block in slide.blocks],
    }
    blob = json.dumps(payload, ensure_ascii=False, sort_keys=True)
    return hashlib.sha256(blob.encode("utf-8")).hexdigest()[:16]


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
        path = self.root / self._global_sig
        path.mkdir(parents=True, exist_ok=True)
        return path

    def slide_dir(self, index: int, sig: str) -> Path:
        path = self.base_dir / f"{index:03d}_{sig}"
        path.mkdir(parents=True, exist_ok=True)
        return path

    def is_fresh(self, index: int, slide: SlideModel) -> bool:
        sig = slide_signature(slide)
        return (self.slide_dir(index, sig) / "meta.json").exists()

    def changed_slides(self, slides: list[SlideModel]) -> list[int]:
        return [idx for idx, slide in enumerate(slides) if not self.is_fresh(idx, slide)]

    def write_meta(self, index: int, slide: SlideModel, extra: dict[str, Any] | None = None) -> None:
        sig = slide_signature(slide)
        meta = {"title": slide.title, "visual": slide.visual, "sig": sig}
        if extra:
            meta.update(extra)
        (self.slide_dir(index, sig) / "meta.json").write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")


def default_cache_root(skill_dir: Path) -> Path:
    env = os.environ.get("GAMMA_CACHE_DIR")
    if env:
        return Path(env).expanduser().resolve()
    return skill_dir / ".cache" / "gamma"


def _block_signature(block: ContentBlock) -> dict[str, Any]:
    sig: dict[str, Any] = {"type": block.type}
    if block.text:
        sig["text"] = block.text
    if block.bullets:
        sig["bullets"] = list(block.bullets)
    if block.metrics:
        sig["metrics"] = [{"label": m.label, "value": m.value, "note": m.note, "status": m.status} for m in block.metrics]
    if block.cards:
        sig["cards"] = [{"title": c.title, "bullets": list(c.bullets), "icon": c.icon} for c in block.cards]
    if block.chart:
        sig["chart"] = {
            "chart_type": block.chart.chart_type,
            "title": block.chart.title,
            "categories": list(block.chart.categories),
            "series": list(block.chart.series),
        }
    if block.table:
        sig["table"] = {
            "headers": list(block.table.headers),
            "rows": [list(row) for row in block.table.rows],
            "summary": list(block.table.summary) if block.table.summary else None,
        }
    if block.image:
        sig["image"] = {"path": block.image.path, "role": block.image.role, "caption": block.image.caption}
    return sig


def _path_signature(path: Path | None) -> str:
    if not path or not path.exists():
        return "none"
    stat = path.stat()
    return f"{int(stat.st_mtime)}-{stat.st_size}"
