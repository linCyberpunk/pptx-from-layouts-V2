from __future__ import annotations

import json
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Literal


Severity = Literal["info", "warning", "error"]


@dataclass
class VisualIssue:
    code: str
    severity: Severity
    message: str
    suggestion: str = ""


@dataclass
class VisualSlideReport:
    slide_no: int
    score: float = 100.0
    issues: list[VisualIssue] = field(default_factory=list)
    image: str = ""


@dataclass
class VisualLintReport:
    score: float = 100.0
    ok: bool = True
    slides: list[VisualSlideReport] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)

    def to_json(self) -> dict:
        data = asdict(self)
        data["ok"] = self.ok
        return data

    def write(self, path: Path) -> None:
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(json.dumps(self.to_json(), ensure_ascii=False, indent=2), encoding="utf-8")

