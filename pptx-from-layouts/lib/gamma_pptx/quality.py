from __future__ import annotations

from dataclasses import dataclass, field
from itertools import combinations
from pathlib import Path
import posixpath
import zipfile

from pptx import Presentation

from .model import DocumentModel


EMU_PER_INCH = 914400
SLIDE_W = 13.333
SLIDE_H = 7.5


@dataclass
class QualityReport:
    errors: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    info: list[str] = field(default_factory=list)
    score: float = 100.0

    @property
    def ok(self) -> bool:
        return not self.errors


def validate_content_model(doc: DocumentModel, base_dir: Path, project_root: Path | None = None) -> QualityReport:
    report = QualityReport()
    report.warnings.extend(doc.diagnostics)
    if not doc.slides:
        report.errors.append("Content model has no slides.")
    for slide in doc.slides:
        for block in slide.blocks:
            if block.type == "chart" and block.chart:
                chart = block.chart
                if not chart.categories:
                    report.errors.append(f"Slide '{slide.title}': chart has no categories.")
                if not chart.series:
                    report.errors.append(f"Slide '{slide.title}': chart has no series.")
                for series in chart.series:
                    values = series.get("values", [])
                    if len(values) != len(chart.categories):
                        report.errors.append(
                            f"Slide '{slide.title}': chart series '{series.get('name', 'Series')}' "
                            f"has {len(values)} values but {len(chart.categories)} categories."
                        )
            if block.type == "image" and block.image:
                path = Path(block.image.path)
                candidates = [path] if path.is_absolute() else [base_dir / path]
                if project_root is not None and not path.is_absolute():
                    candidates.append(project_root / path)
                if not any(candidate.exists() for candidate in candidates):
                    report.errors.append(f"Slide '{slide.title}': image not found: {block.image.path}")
            if block.type == "table" and block.table:
                if not block.table.headers or not block.table.rows:
                    report.warnings.append(f"Slide '{slide.title}': table is empty or header-only.")
    _score(report)
    return report


def validate_pptx(output: Path) -> QualityReport:
    report = QualityReport()
    if not output.exists():
        report.errors.append(f"PPTX not found: {output}")
        _score(report)
        return report

    prs = Presentation(str(output))
    if not prs.slides:
        report.errors.append("Generated PPTX has no slides.")

    for idx, slide in enumerate(prs.slides, 1):
        boxes = []
        for shape in slide.shapes:
            if _is_background_picture(shape):
                continue
            x, y, w, h = _box(shape)
            if x < -0.05 or y < -0.05 or x + w > SLIDE_W + 0.05 or y + h > SLIDE_H + 0.05:
                if getattr(shape, "has_text_frame", False) and shape.text.strip():
                    report.errors.append(f"Slide {idx}: text shape out of slide bounds: '{shape.text.strip()[:36]}'.")
            if getattr(shape, "has_text_frame", False) and shape.text.strip() and x >= 0 and y >= 0:
                boxes.append((shape.text.strip()[:40], x, y, w, h))
        for a, b in combinations(boxes, 2):
            overlap = _intersection_area(a[1:], b[1:])
            min_area = min(a[3] * a[4], b[3] * b[4])
            if min_area > 0 and overlap / min_area > 0.18 and overlap > 0.035:
                report.errors.append(f"Slide {idx}: text overlap between '{a[0]}' and '{b[0]}'.")

    with zipfile.ZipFile(output) as zf:
        names = set(zf.namelist())
        presentation_xml = zf.read("ppt/presentation.xml").decode("utf-8", errors="replace")
        if "sectionLst" in presentation_xml:
            report.errors.append("Generated PPTX still contains inherited template sections.")
        _validate_relationship_targets(zf, names, report)

    _score(report)
    return report


def _validate_relationship_targets(zf: zipfile.ZipFile, names: set[str], report: QualityReport) -> None:
    for rel_name in [name for name in names if name.endswith(".rels") and name.startswith("ppt/slides/_rels/")]:
        rel_xml = zf.read(rel_name).decode("utf-8", errors="replace")
        base = posixpath.dirname(posixpath.dirname(rel_name))
        for target in _targets(rel_xml):
            if target.startswith(("http://", "https://", "mailto:")):
                continue
            normalized = posixpath.normpath(posixpath.join(base, target))
            if normalized not in names:
                report.errors.append(f"{rel_name}: missing relationship target {target}.")


def _targets(rel_xml: str) -> list[str]:
    import re

    return re.findall(r'Target="([^"]+)"', rel_xml)


def _is_background_picture(shape) -> bool:
    if not hasattr(shape, "image"):
        return False
    x, y, w, h = _box(shape)
    return x <= 0.02 and y <= 0.02 and w >= SLIDE_W - 0.08 and h >= SLIDE_H - 0.08


def _box(shape) -> tuple[float, float, float, float]:
    return (
        shape.left / EMU_PER_INCH,
        shape.top / EMU_PER_INCH,
        shape.width / EMU_PER_INCH,
        shape.height / EMU_PER_INCH,
    )


def _intersection_area(a: tuple[float, float, float, float], b: tuple[float, float, float, float]) -> float:
    ax, ay, aw, ah = a
    bx, by, bw, bh = b
    ix = max(0.0, min(ax + aw, bx + bw) - max(ax, bx))
    iy = max(0.0, min(ay + ah, by + bh) - max(ay, by))
    return ix * iy


def _score(report: QualityReport) -> None:
    report.score = max(0.0, 100.0 - 18.0 * len(report.errors) - 5.0 * len(report.warnings))
    report.info.append(f"quality_score={report.score:.1f}")
