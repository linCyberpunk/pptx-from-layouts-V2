from __future__ import annotations

import json
import os
import re
from dataclasses import dataclass
from pathlib import Path


@dataclass(frozen=True)
class AssetRef:
    key: str
    kind: str
    source: Path | None
    raster: Path | None


class AssetLibrary:
    """Resolve local enterprise assets without depending on external icon services."""

    def __init__(self, root: Path):
        self.root = root
        self.manifest_path = root / "manifest.json"
        self.manifest = self._load_manifest()

    @classmethod
    def from_project(cls, project_root: Path | None = None) -> "AssetLibrary":
        root = project_root or Path(__file__).resolve().parents[2]
        return cls(root / "assets")

    def choose(self, requested: list[str], visual: str = "", limit: int = 4) -> list[AssetRef]:
        keys: list[str] = []
        mapping = self.manifest.get("recommended_mapping", {})
        for key in requested:
            keys.append(key)
            keys.extend(mapping.get(key, []))
        keys.extend(mapping.get(visual, []))
        return [self.get(key) for key in self._unique(keys) if self.get(key).raster][:limit]

    def get(self, key: str) -> AssetRef:
        normalized = self._normalize(key)
        icons = self.manifest.get("icons", {})
        motifs = self.manifest.get("motifs", {})
        if normalized in icons:
            source = self.root / icons[normalized]
            raster = self.root / "raster" / "icons" / f"{normalized}.png"
            return AssetRef(normalized, "icon", source if source.exists() else None, raster if raster.exists() else None)
        if normalized in motifs:
            source = self.root / motifs[normalized]
            raster = self.root / "raster" / "motifs" / f"{normalized}.png"
            return AssetRef(normalized, "motif", source if source.exists() else None, raster if raster.exists() else None)
        return AssetRef(normalized, "unknown", None, None)

    def _load_manifest(self) -> dict:
        if self.manifest_path.exists():
            return json.loads(self.manifest_path.read_text(encoding="utf-8-sig"))
        return {"icons": {}, "motifs": {}, "recommended_mapping": {}}

    def _normalize(self, value: str) -> str:
        value = os.path.basename(str(value or "")).lower().replace(".svg", "").replace(".png", "")
        return re.sub(r"[^a-z0-9-]+", "-", value).strip("-")

    def _unique(self, items: list[str]) -> list[str]:
        seen: set[str] = set()
        out: list[str] = []
        for item in items:
            key = self._normalize(item)
            if key and key not in seen:
                seen.add(key)
                out.append(key)
        return out
