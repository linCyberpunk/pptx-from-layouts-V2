from __future__ import annotations

import re

from .model import DocumentModel, SlideModel, SlidePlan


def plan_document(doc: DocumentModel) -> list[SlidePlan]:
    return [plan_slide(slide, index=i, total=len(doc.slides)) for i, slide in enumerate(doc.slides)]


def plan_slide(slide: SlideModel, index: int = 0, total: int | None = None) -> SlidePlan:
    visual = _resolve_visual(slide, index, total)
    layout = _layout_for(visual, slide)
    background = _background_for(visual, slide, layout)
    assets = _assets_for(visual, slide, layout)
    return SlidePlan(slide=slide, layout_kind=layout, background_kind=background, visual=visual, assets=assets)


def _resolve_visual(slide: SlideModel, index: int, total: int | None) -> str:
    raw = (slide.visual or "auto").strip().lower()
    if raw not in {"", "auto", "content"}:
        return raw
    return _infer_visual(slide, index, total)


def _infer_visual(slide: SlideModel, index: int = 0, total: int | None = None) -> str:
    block_types = {block.type for block in slide.blocks}
    metric_count = sum(len(block.metrics) for block in slide.blocks if block.type == "metric")
    card_count = sum(len(block.cards) for block in slide.blocks if block.type == "cards")
    bullets = [item for block in slide.blocks if block.type == "text" for item in block.bullets]
    title_text = f"{slide.title} {_all_text(slide)}".lower()

    if index == 0 and "image" not in block_types and "chart" not in block_types:
        return "hero-statement"
    if total is not None and index == total - 1 and _has_any(title_text, ["thanks", "thank", "结束", "致谢", "谢谢", "感谢"]):
        return "closing"
    if "chart" in block_types:
        chart = next((block.chart for block in slide.blocks if block.chart), None)
        return f"chart-{chart.chart_type}" if chart else "chart-bar"
    if "image" in block_types:
        image = next((block.image for block in slide.blocks if block.image), None)
        return f"image-{image.role}" if image else "image-right"
    if "table" in block_types:
        return "table"
    if metric_count >= 3:
        return "kpi-dashboard"
    if metric_count == 2:
        return "data-contrast"
    if card_count:
        return f"cards-{min(6, max(2, card_count))}"
    if _has_any(title_text, ["流程", "阶段", "路径", "步骤", "机制", "process", "phase", "flow"]):
        return "process-4-phase"
    if _has_any(title_text, ["里程碑", "计划", "排期", "路线图", "进度", "roadmap", "timeline"]):
        return "timeline-horizontal"
    if len(bullets) >= 4:
        return "cards-4"
    return "content"


def _layout_for(visual: str, slide: SlideModel) -> str:
    blocks = {block.type for block in slide.blocks}
    if "hero" in visual or visual in {"cover", "closing"}:
        return "hero"
    if "chart" in blocks or visual.startswith("chart-"):
        return "chart"
    if "image" in blocks or visual.startswith("image-"):
        return "image"
    if "table" in blocks or "table" in visual:
        return "table"
    if "kpi" in visual or "metric" in visual:
        return "metrics"
    if "timeline" in visual:
        return "timeline"
    if "process" in visual or "phase" in visual:
        return "process"
    if "contrast" in visual:
        return "contrast"
    if "comparison" in visual:
        return "comparison"
    if "cards" in visual or "cards" in blocks:
        return "cards"
    return "content"


def _background_for(visual: str, slide: SlideModel, layout: str) -> str:
    title_semantic = f"{slide.title} {visual}".lower()
    full_semantic = f"{title_semantic} {_all_text(slide)}".lower()
    if layout == "hero":
        return "cover" if "closing" not in visual else "section"

    if _has_any(title_semantic, ["risk", "风险", "告警", "预警", "合规", "问题", "异常", "compliance"]):
        return "risk"
    if _has_any(title_semantic, ["project", "项目", "里程碑", "路线图", "排期", "进度", "roadmap", "timeline"]):
        return "project"
    if _has_any(title_semantic, ["action", "next", "下一步", "计划", "推进", "行动", "待办", "落地"]):
        return "action"
    if _has_any(title_semantic, ["summary", "摘要", "总览", "概览", "结论", "复盘", "管理层"]):
        return "summary"

    if layout in {"chart", "table", "metrics", "image"}:
        return {"chart": "chart", "table": "table", "metrics": "kpi", "image": "image"}[layout]
    if layout in {"comparison", "contrast"}:
        return "summary"
    if layout in {"process", "timeline"}:
        return "project"
    if _has_any(full_semantic, ["risk", "风险", "告警", "预警", "合规", "问题", "异常", "compliance"]):
        return "risk"
    if _has_any(full_semantic, ["project", "项目", "里程碑", "路线图", "排期", "进度", "roadmap", "timeline"]):
        return "project"
    if _has_any(full_semantic, ["action", "next", "下一步", "计划", "推进", "行动", "待办", "落地"]):
        return "action"
    if _has_any(full_semantic, ["summary", "摘要", "总览", "概览", "结论", "复盘", "管理层"]):
        return "summary"
    if layout == "cards":
        return "summary"
    return "content"


def _assets_for(visual: str, slide: SlideModel, layout: str) -> list[str]:
    semantic = f"{slide.title} {visual} {_all_text(slide)}".lower()
    assets: list[str] = []
    if layout == "metrics":
        assets.extend(["dashboard", "kpi", "trend-up", "status-ok"])
    elif layout == "chart":
        assets.extend(["dashboard", "trend-up", "insight"])
    elif layout == "table":
        assets.extend(["table", "database", "data-grid"])
    elif layout == "image":
        assets.extend(["insight", "dashboard"])
    elif layout == "process":
        assets.extend(["process", "milestone", "decision-gate"])
    elif layout == "timeline":
        assets.extend(["timeline", "milestone", "milestone-roadmap"])
    elif layout in {"comparison", "contrast"}:
        assets.extend(["compare", "status-ok", "status-risk"])
    elif layout == "cards":
        assets.extend(["strategy", "target", "efficiency", "quality"])
    elif layout == "hero":
        assets.extend(["strategy", "target", "section-accent"])
    else:
        assets.extend(["insight", "target"])

    keyword_assets = [
        (["revenue", "收入", "营收", "增长", "销售"], "revenue"),
        (["cost", "成本", "费用", "降本"], "cost"),
        (["roi", "回报", "收益", "利润"], "roi"),
        (["risk", "风险", "告警", "预警", "异常"], "alert"),
        (["customer", "客户", "用户"], "customer"),
        (["market", "市场", "竞争"], "market"),
        (["automation", "自动化", "自动"], "automation"),
        (["cloud", "云", "平台", "基础设施", "容量"], "cloud"),
        (["governance", "治理", "管理", "合规"], "governance"),
        (["quality", "质量", "稳定", "可靠"], "quality"),
    ]
    for words, asset in keyword_assets:
        if _has_any(semantic, words):
            assets.insert(0, asset)
    return _unique(assets)[:6]


def _all_text(slide: SlideModel) -> str:
    parts: list[str] = []
    for block in slide.blocks:
        parts.append(block.text)
        parts.extend(block.bullets)
        parts.extend(metric.label + " " + metric.value for metric in block.metrics)
        parts.extend(card.title + " " + " ".join(card.bullets) for card in block.cards)
        if block.chart:
            parts.append(block.chart.title)
        if block.table:
            parts.extend(block.table.headers)
    return " ".join(str(x) for x in parts if x)


def _has_any(text: str, words: list[str]) -> bool:
    return any(word.lower() in text for word in words)


def _unique(items: list[str]) -> list[str]:
    seen: set[str] = set()
    out: list[str] = []
    for item in items:
        key = re.sub(r"\s+", "-", item.strip().lower())
        if key and key not in seen:
            seen.add(key)
            out.append(key)
    return out
