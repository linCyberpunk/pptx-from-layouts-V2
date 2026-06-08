from __future__ import annotations

import re
from typing import Any

from .deck_plan import DeckBlock, DeckPlan, DeckSlide, deck_plan_from_dict, document_to_deck_plan
from .markdown import parse_markdown


class PlannerLLM:
    def complete_json(self, prompt: str, schema_hint: dict) -> dict:
        raise NotImplementedError


class HeuristicPlanner:
    """No-network planner that creates a DeckPlan from markdown or raw text."""

    def plan(self, text: str, *, audience: str = "general", slides: int | None = None, language: str = "zh-CN") -> DeckPlan:
        if _looks_like_structured_markdown(text):
            doc = parse_markdown(text)
            return document_to_deck_plan(doc, audience=audience, language=language)

        lines = [line.strip() for line in text.splitlines() if line.strip()]
        title = lines[0][:48] if lines else "Enterprise Report"
        target = max(3, min(20, slides or 6))
        chunks = _chunk_lines(lines[1:] or lines, max(1, target - 2))
        plan = DeckPlan(title=title, audience=audience, language=language)
        plan.slides.append(DeckSlide(intent="cover", title=title, key_message=_join_take(lines[1:], 120) or "Executive update"))
        summary_cards = _cards_from_lines(lines[1:9], default_titles=["核心结论", "关键进展", "主要风险", "下一步"])
        plan.slides.append(DeckSlide(intent="executive_summary", title="管理层摘要", blocks=[DeckBlock(kind="cards", cards=summary_cards)]))
        intents = ["key_points", "metrics_dashboard", "problem_analysis", "roadmap", "conclusion"]
        for idx, chunk in enumerate(chunks[: max(0, target - 3)]):
            intent = intents[idx % len(intents)]
            title_text = _infer_chunk_title(chunk, idx)
            plan.slides.append(DeckSlide(intent=intent, title=title_text, blocks=[DeckBlock(kind="cards", cards=_cards_from_lines(chunk, default_titles=["要点一", "要点二", "要点三", "要点四"]))]))
        plan.slides.append(DeckSlide(intent="closing", title="结论与行动", key_message="聚焦关键事项闭环，按计划推进下一阶段交付。"))
        if slides and len(plan.slides) > slides:
            plan.slides = plan.slides[:slides]
        return plan


class JsonLLMPlanner:
    def __init__(self, llm: PlannerLLM):
        self.llm = llm

    def plan(self, text: str, *, audience: str = "executive", slides: int | None = None, language: str = "zh-CN") -> DeckPlan:
        schema_hint = {
            "title": "string",
            "audience": audience,
            "language": language,
            "slides": [{"intent": "cover|executive_summary|key_points|metrics_dashboard|data_chart|table_report|closing", "title": "string", "blocks": []}],
        }
        prompt = (
            "Create a concise enterprise PPT deck plan as JSON. "
            "Do not output slide coordinates, font sizes, or colors. "
            f"Audience: {audience}. Target slides: {slides or 'auto'}. Language: {language}.\n\n{text}"
        )
        data = self.llm.complete_json(prompt, schema_hint)
        return deck_plan_from_dict(data)


def _looks_like_structured_markdown(text: str) -> bool:
    return bool(re.search(r"(?m)^#\s+|^\*\*Visual:\s*|^\[Chart\]|^\|.+\|", text))


def _chunk_lines(lines: list[str], count: int) -> list[list[str]]:
    if count <= 0:
        return []
    chunks: list[list[str]] = [[] for _ in range(count)]
    for idx, line in enumerate(lines):
        chunks[idx % count].append(line)
    return [chunk for chunk in chunks if chunk]


def _join_take(lines: list[str], limit: int) -> str:
    text = " ".join(lines).strip()
    return text[:limit].rstrip()


def _cards_from_lines(lines: list[str], default_titles: list[str]) -> list[dict[str, Any]]:
    cleaned = [re.sub(r"^[-*]\s*", "", line).strip() for line in lines if line.strip()]
    if not cleaned:
        cleaned = ["保持核心指标稳定", "推进重点项目交付", "识别风险并闭环", "明确下一步行动"]
    cards = []
    for idx, title in enumerate(default_titles[:4]):
        bullet = cleaned[idx] if idx < len(cleaned) else cleaned[idx % len(cleaned)]
        cards.append({"title": title, "bullets": [bullet[:84]]})
    return cards


def _infer_chunk_title(chunk: list[str], idx: int) -> str:
    candidates = ["关键进展", "指标与趋势", "问题分析", "项目路线图", "行动计划"]
    for line in chunk:
        stripped = re.sub(r"^[-*#]\s*", "", line).strip()
        if 4 <= len(stripped) <= 28:
            return stripped
    return candidates[idx % len(candidates)]

