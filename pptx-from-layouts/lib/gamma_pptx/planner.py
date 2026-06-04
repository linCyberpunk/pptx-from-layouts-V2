from __future__ import annotations

from .model import DocumentModel, SlidePlan


def plan_document(doc: DocumentModel) -> list[SlidePlan]:
    return [plan_slide(slide) for slide in doc.slides]


def plan_slide(slide) -> SlidePlan:
    visual = (slide.visual or "content").lower()
    block_types = {b.type for b in slide.blocks}
    if "chart" in block_types or visual.startswith("chart-"):
        return SlidePlan(slide=slide, layout_kind="chart", background_kind="chart")
    if "image" in block_types or "image" in visual:
        return SlidePlan(slide=slide, layout_kind="image", background_kind="image")
    if "table" in block_types or "table" in visual:
        return SlidePlan(slide=slide, layout_kind="table", background_kind=_semantic_background(slide, "table"))
    if "kpi" in visual or "metric" in visual or "metric" in block_types:
        return SlidePlan(slide=slide, layout_kind="metrics", background_kind="kpi")
    if "timeline" in visual:
        return SlidePlan(slide=slide, layout_kind="timeline", background_kind=_semantic_background(slide, "project"))
    if "process" in visual:
        return SlidePlan(slide=slide, layout_kind="process", background_kind=_semantic_background(slide, "project"))
    if "data-contrast" in visual or "contrast" in visual:
        return SlidePlan(slide=slide, layout_kind="contrast", background_kind=_semantic_background(slide, "summary"))
    if "cards" in visual or "cards" in block_types:
        return SlidePlan(slide=slide, layout_kind="cards", background_kind=_semantic_background(slide, "cards"))
    if "comparison" in visual:
        return SlidePlan(slide=slide, layout_kind="comparison", background_kind="summary")
    if "hero" in visual:
        return SlidePlan(slide=slide, layout_kind="hero", background_kind="cover")
    if "closing" in visual:
        return SlidePlan(slide=slide, layout_kind="hero", background_kind="section")
    return SlidePlan(slide=slide, layout_kind="content", background_kind="content")


def _semantic_background(slide, fallback: str) -> str:
    title = (slide.title or "").lower()
    visual = (slide.visual or "").lower()
    text = f"{title} {visual}"
    if any(word in text for word in ["摘要", "summary", "管理层"]):
        return "summary"
    if any(word in text for word in ["行动", "计划", "next", "下周"]):
        return "action"
    if any(word in text for word in ["项目", "推进", "project"]):
        return "project"
    if any(word in text for word in ["风险", "risk"]):
        return "risk"
    return fallback
