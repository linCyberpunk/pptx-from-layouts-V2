"""Local asset registry for pptx-from-layouts.

The registry only resolves asset metadata and paths. Rendering and placement
rules live in ``asset_placement`` so visual layout remains controlled.
"""

from __future__ import annotations

import json
from dataclasses import dataclass
from pathlib import Path
from typing import Any


@dataclass(frozen=True)
class AssetRef:
    name: str
    kind: str
    path: Path


class AssetRegistry:
    def __init__(self, root: Path | None = None):
        self.root = root or Path(__file__).resolve().parents[1] / "assets"
        self.manifest_path = self.root / "manifest.json"
        self._manifest: dict[str, Any] | None = None

    @property
    def manifest(self) -> dict[str, Any]:
        if self._manifest is None:
            if not self.manifest_path.exists():
                self._manifest = {"icons": {}, "motifs": {}, "recommended_mapping": {}}
            else:
                self._manifest = json.loads(self.manifest_path.read_text(encoding="utf-8-sig"))
        return self._manifest

    def get(self, name: str) -> AssetRef | None:
        for kind in ("icons", "motifs"):
            rel = self.manifest.get(kind, {}).get(name)
            if rel:
                path = self.root / rel
                if path.exists():
                    return AssetRef(name=name, kind=kind[:-1], path=path)
        return None

    def candidates(self, visual_type: str, content_type: str = "", keywords: list[str] | None = None) -> list[AssetRef]:
        mapping = self.manifest.get("recommended_mapping", {})
        keys = []
        vt = (visual_type or "").lower()
        ct = (content_type or "").lower()
        if vt:
            keys.append(vt)
            if "comparison-" in vt:
                keys.append("comparison-2")
            if "process-" in vt:
                keys.append("process-4-phase")
        if ct:
            keys.append(ct)
        for kw in keywords or []:
            keys.append(str(kw).lower())

        seen: set[str] = set()
        result: list[AssetRef] = []
        for key in keys:
            for name in mapping.get(key, []):
                if name in seen:
                    continue
                ref = self.get(name)
                if ref:
                    result.append(ref)
                    seen.add(name)
        return result


_DEFAULT_REGISTRY: AssetRegistry | None = None


def default_registry() -> AssetRegistry:
    global _DEFAULT_REGISTRY
    if _DEFAULT_REGISTRY is None:
        _DEFAULT_REGISTRY = AssetRegistry()
    return _DEFAULT_REGISTRY
