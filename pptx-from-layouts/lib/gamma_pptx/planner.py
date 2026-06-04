from __future__ import annotations

from .model import DocumentModel, SlidePlan


def plan_document(doc: DocumentModel) -> list[SlidePlan]:
    return [plan_slide(slide, index=i) for i, slide in enumerate(doc.slides)]


def plan_slide(slide, index: int = 0) -> SlidePlan:
    raw_visual = (slide.visual or "auto").lower()
    if raw_visual in ("auto", "content", ""):
        visual = _infer_visual(slide, index)
    else:
        visual = raw_visual
    block_types = {b.type for b in slide.blocks}
    if "hero" in visual:
        return SlidePlan(slide=slide, layout_kind="hero", background_kind="cover")
    if "closing" in visual:
        return SlidePlan(slide=slide, layout_kind="hero", background_kind="section")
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
    return SlidePlan(slide=slide, layout_kind="content", background_kind="content")


def _infer_visual(slide, index: int) -> str:
    """当用户未指定 **Visual:** 时，根据 slide 内容自动推断 visual_type。"""
    block_types = {b.type for b in slide.blocks}
    if "chart" in block_types:
        return "chart-bar"
    if "table" in block_types:
        return "table"
    cards_blocks = [b for b in slide.blocks if b.type == "cards"]
    if cards_blocks:
        n = len(cards_blocks[0].cards or [])
        if 2 <= n <= 6:
            return f"cards-{n}"
    total_metrics = sum(len(b.metrics) for b in slide.blocks if b.type == "metric")
    if total_metrics >= 3:
        return "kpi-dashboard"
    if total_metrics == 2:
        return "data-contrast"
    if index == 0:
        return "hero-statement"
    if "总结" in slide.title or "summary" in slide.title.lower():
        return "summary"
    if "下一步" in slide.title or "计划" in slide.title:
        return "closing"
    text_content = " ".join(b.text for b in slide.blocks if b.type == "text")
    bullets = [bu for b in slide.blocks if b.type == "text" for bu in b.bullets]
    if bullets:
        return "bullets"
    if text_content:
        return "hero-statement"
    return "bullets"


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
