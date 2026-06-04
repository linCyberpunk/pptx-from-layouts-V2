from __future__ import annotations

from dataclasses import dataclass, field
from itertools import combinations
from pathlib import Path
import zipfile

from pptx import Presentation

from .model import DocumentModel


EMU_PER_INCH = 914400


@dataclass
class QualityReport:
    errors: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    info: list[str] = field(default_factory=list)

    @property
    def ok(self) -> bool:
        return not self.errors


def validate_content_model(doc: DocumentModel, base_dir: Path, project_root: Path | None = None) -> QualityReport:
    report = QualityReport()
    report.warnings.extend(doc.diagnostics)
    for slide in doc.slides:
        for block in slide.blocks:
            if block.type == "chart" and block.chart:
                chart = block.chart
                if not chart.categories:
                    report.errors.append(f"Slide '{slide.title}': chart has no categories.")
                for series in chart.series:
                    if len(series.get("values", [])) != len(chart.categories):
                        report.errors.append(
                            f"Slide '{slide.title}': chart series '{series.get('name', 'Series')}' "
                            f"has {len(series.get('values', []))} values but {len(chart.categories)} categories."
                        )
            if block.type == "image" and block.image:
                path = Path(block.image.path)
                candidates = [path] if path.is_absolute() else [base_dir / path]
                if project_root is not None and not path.is_absolute():
                    candidates.append(project_root / path)
                if not any(candidate.exists() for candidate in candidates):
                    report.errors.append(f"Slide '{slide.title}': image not found: {block.image.path}")
    return report


def validate_pptx(output: Path) -> QualityReport:
    report = QualityReport()
    prs = Presentation(str(output))
    for idx, slide in enumerate(prs.slides, 1):
        boxes = []
        for shape in slide.shapes:
            if getattr(shape, "has_text_frame", False) and shape.text.strip() and shape.left >= 0 and shape.top >= 0:
                boxes.append((shape.text.strip()[:40], shape.left / EMU_PER_INCH, shape.top / EMU_PER_INCH, shape.width / EMU_PER_INCH, shape.height / EMU_PER_INCH))
        for a, b in combinations(boxes, 2):
            ax, ay, aw, ah = a[1:]
            bx, by, bw, bh = b[1:]
            ix = max(0, min(ax + aw, bx + bw) - max(ax, bx))
            iy = max(0, min(ay + ah, by + bh) - max(ay, by))
            if ix * iy > 0.05:
                report.errors.append(f"Slide {idx}: text overlap between '{a[0]}' and '{b[0]}'.")
    with zipfile.ZipFile(output) as zf:
        xml = zf.read("ppt/presentation.xml").decode("utf-8", errors="replace")
    if "sectionLst" in xml:
        report.errors.append("Generated PPTX still contains inherited template sections.")
    return report
