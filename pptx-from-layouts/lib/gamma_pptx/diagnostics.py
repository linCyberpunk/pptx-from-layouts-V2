from __future__ import annotations

from dataclasses import asdict, dataclass, field
from typing import Literal


Severity = Literal["info", "warning", "error"]


@dataclass
class Diagnostic:
    severity: Severity
    code: str
    message: str
    slide_index: int | None = None
    element_id: str | None = None
    suggestion: str | None = None


@dataclass
class Diagnostics:
    items: list[Diagnostic] = field(default_factory=list)

    def info(self, code: str, message: str, **kwargs) -> Diagnostic:
        return self.add("info", code, message, **kwargs)

    def warn(self, code: str, message: str, **kwargs) -> Diagnostic:
        return self.add("warning", code, message, **kwargs)

    def error(self, code: str, message: str, **kwargs) -> Diagnostic:
        return self.add("error", code, message, **kwargs)

    def add(self, severity: Severity, code: str, message: str, **kwargs) -> Diagnostic:
        item = Diagnostic(severity=severity, code=code, message=message, **kwargs)
        self.items.append(item)
        return item

    def extend(self, other: "Diagnostics") -> None:
        self.items.extend(other.items)

    def has_errors(self) -> bool:
        return any(item.severity == "error" for item in self.items)

    def warnings(self) -> list[Diagnostic]:
        return [item for item in self.items if item.severity == "warning"]

    def errors(self) -> list[Diagnostic]:
        return [item for item in self.items if item.severity == "error"]

    def to_json(self) -> dict:
        return {"items": [asdict(item) for item in self.items], "has_errors": self.has_errors()}

