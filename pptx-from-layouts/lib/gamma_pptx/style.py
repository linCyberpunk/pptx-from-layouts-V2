from __future__ import annotations

from pptx.dml.color import RGBColor


class ThemeStyle:
    def __init__(self, params: dict, brand: dict | None = None):
        self.params = params or {}
        self.brand = brand or {}

    def color(self, key: str, default: str = "000000") -> RGBColor:
        value = str(self._get(f"colors.{key}", default)).strip().lstrip("#")
        if len(value) != 6:
            value = default
        return RGBColor(int(value[0:2], 16), int(value[2:4], 16), int(value[4:6], 16))

    def color_hex(self, key: str, default: str = "000000") -> str:
        return str(self._get(f"colors.{key}", default)).strip().lstrip("#")

    def font(self, role: str = "body") -> str:
        if role == "title":
            return self.brand.get("header_font", "Microsoft YaHei")
        return self.brand.get("body_font", "Microsoft YaHei")

    def number(self, key: str, default: float) -> float:
        try:
            return float(self._get(key, default))
        except (TypeError, ValueError):
            return default

    def _get(self, path: str, default=None):
        current = self.params
        for part in path.split("."):
            if not isinstance(current, dict) or part not in current:
                return default
            current = current[part]
        return current

