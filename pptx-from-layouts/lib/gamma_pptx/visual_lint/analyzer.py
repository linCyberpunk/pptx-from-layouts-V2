from __future__ import annotations

from pathlib import Path

from PIL import Image, ImageChops, ImageFilter, ImageStat

from .report import VisualIssue, VisualLintReport, VisualSlideReport


def analyze_pngs(images: list[Path]) -> VisualLintReport:
    report = VisualLintReport()
    if not images:
        report.warnings.append("No slide images available; visual lint skipped.")
        report.score = 100.0
        report.ok = True
        return report

    slides: list[VisualSlideReport] = []
    for index, image_path in enumerate(images, start=1):
        slides.append(_analyze_slide(index, image_path))
    report.slides = slides
    report.score = round(sum(slide.score for slide in slides) / max(1, len(slides)), 1)
    report.ok = not any(issue.severity == "error" for slide in slides for issue in slide.issues)
    return report


def _analyze_slide(slide_no: int, image_path: Path) -> VisualSlideReport:
    img = Image.open(image_path).convert("RGB")
    gray = img.convert("L")
    w, h = img.size
    issues: list[VisualIssue] = []

    edge = gray.filter(ImageFilter.FIND_EDGES)
    edge_mean = ImageStat.Stat(edge).mean[0] / 255.0
    diff = ImageChops.difference(gray, gray.filter(ImageFilter.GaussianBlur(18)))
    complexity = ImageStat.Stat(diff).mean[0] / 255.0
    non_white = _non_white_ratio(img)
    border_ratio = _border_activity(gray)

    if non_white < 0.05 and edge_mean < 0.012:
        issues.append(VisualIssue("low_content_density", "warning", "Slide appears too sparse.", "Increase visual weight or use a summary/card layout."))
    if non_white > 0.82 or complexity > 0.18:
        issues.append(VisualIssue("high_visual_density", "warning", "Slide appears visually crowded.", "Reduce decorations, split content, or switch layout."))
    if border_ratio > 0.35:
        issues.append(VisualIssue("content_near_edge", "warning", "Important pixels are close to slide edges.", "Increase safe margins."))
    if _top_title_activity(gray) < 0.01:
        issues.append(VisualIssue("weak_title_area", "warning", "Top title area has little foreground activity.", "Ensure title slot is visible and contrasted."))

    score = max(55.0, 100.0 - len(issues) * 8.0)
    return VisualSlideReport(slide_no=slide_no, score=score, issues=issues, image=str(image_path))


def _non_white_ratio(img: Image.Image) -> float:
    data = img.resize((160, 90)).convert("RGB").tobytes()
    active = 0
    for idx in range(0, len(data), 3):
        if min(data[idx], data[idx + 1], data[idx + 2]) < 245:
            active += 1
    return active / 14400.0


def _border_activity(gray: Image.Image) -> float:
    w, h = gray.size
    margin_x = max(1, int(w * 0.035))
    margin_y = max(1, int(h * 0.045))
    border = Image.new("L", gray.size, 255)
    border.paste(gray.crop((0, 0, w, margin_y)), (0, 0))
    border.paste(gray.crop((0, h - margin_y, w, h)), (0, h - margin_y))
    border.paste(gray.crop((0, 0, margin_x, h)), (0, 0))
    border.paste(gray.crop((w - margin_x, 0, w, h)), (w - margin_x, 0))
    return 1.0 - ImageStat.Stat(border).mean[0] / 255.0


def _top_title_activity(gray: Image.Image) -> float:
    w, h = gray.size
    top = gray.crop((0, 0, w, int(h * 0.18)))
    edge = top.filter(ImageFilter.FIND_EDGES)
    return ImageStat.Stat(edge).mean[0] / 255.0
