from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Any

from .model import Card, ChartSpec, ContentBlock, DocumentModel, ImageSpec, Metric, SlideModel, TableSpec


VISUAL_RE = re.compile(r"^\s*\*\*Visual:\s*([^*]+)\*\*\s*$", re.I)
SLIDE_RE = re.compile(r"^\s*#{1,3}\s*(?:Slide\s+\d+\s*:\s*)?(.+?)\s*$", re.I)
COLUMN_RE = re.compile(r"^\s*\[Column\s*(\d+)?\s*:\s*(.+?)\]\s*$", re.I)
IMAGE_RE = re.compile(r"^\s*\[Image\s*:\s*(.+?)\]\s*$", re.I)
CHART_RE = re.compile(r"^\s*\[Chart\]\s*$", re.I)


def load_document(path: Path) -> DocumentModel:
    if path.suffix.lower() == ".json":
        return _load_json_document(path)
    return parse_markdown(path.read_text(encoding="utf-8-sig"), source_path=path)


def _load_json_document(path: Path) -> DocumentModel:
    data = json.loads(path.read_text(encoding="utf-8-sig"))
    doc = DocumentModel(title=data.get("title", ""), source_path=path)
    for idx, raw in enumerate(data.get("slides", []), 1):
        slide = SlideModel(
            title=raw.get("title") or f"Slide {idx}",
            visual=raw.get("visual") or raw.get("visual_type") or "content",
            subtitle=raw.get("subtitle", ""),
            source_line=idx,
        )
        for block in raw.get("blocks", []):
            slide.blocks.append(_block_from_json(block))
        doc.slides.append(slide)
    return doc


def _block_from_json(block: dict[str, Any]) -> ContentBlock:
    kind = block.get("type", "text")
    if kind == "chart":
        return ContentBlock(
            type="chart",
            chart=ChartSpec(
                chart_type=block.get("chart_type") or block.get("chart", {}).get("type", "bar"),
                title=block.get("title") or block.get("chart", {}).get("title", ""),
                categories=block.get("categories") or block.get("chart", {}).get("categories", []),
                series=block.get("series") or block.get("chart", {}).get("series", []),
            ),
        )
    if kind == "table":
        return ContentBlock(type="table", table=TableSpec(headers=block.get("headers", []), rows=block.get("rows", [])))
    if kind == "image":
        return ContentBlock(type="image", image=ImageSpec(path=block.get("path", ""), role=block.get("role", "right"), caption=block.get("caption", "")))
    return ContentBlock(type="text", text=block.get("text", ""), bullets=block.get("bullets", []))


def parse_markdown(text: str, source_path: Path | None = None) -> DocumentModel:
    doc = DocumentModel(source_path=source_path)
    chunks = _split_slides(text)
    for start_line, chunk in chunks:
        slide = _parse_slide(chunk, start_line, doc)
        if slide:
            doc.slides.append(slide)
    if doc.slides and not doc.title:
        doc.title = doc.slides[0].title
    return doc


def _split_slides(text: str) -> list[tuple[int, list[str]]]:
    lines = text.replace("\r\n", "\n").split("\n")
    chunks: list[tuple[int, list[str]]] = []
    current: list[str] = []
    start = 1
    for i, line in enumerate(lines, 1):
        if line.strip() == "---":
            if any(x.strip() for x in current):
                chunks.append((start, current))
            current = []
            start = i + 1
            continue
        if (
            SLIDE_RE.match(line)
            and any(x.strip() for x in current)
            and not any(VISUAL_RE.match(x) for x in current)
        ):
            chunks.append((start, current))
            current = [line]
            start = i
            continue
        current.append(line)
    if any(x.strip() for x in current):
        chunks.append((start, current))
    return chunks


def _parse_slide(lines: list[str], start_line: int, doc: DocumentModel) -> SlideModel | None:
    title = ""
    visual = "content"
    body: list[str] = []
    for offset, line in enumerate(lines):
        if not title:
            m = SLIDE_RE.match(line)
            if m:
                title = _clean(m.group(1))
                continue
        vm = VISUAL_RE.match(line)
        if vm:
            visual = _clean(vm.group(1)).lower()
            continue
        body.append(line)
    if not title:
        doc.diagnostics.append(f"Line {start_line}: slide has no heading; using first text as title.")
        first = next((x.strip() for x in body if x.strip()), "Untitled")
        title = first[:48]
    slide = SlideModel(title=title, visual=visual, source_line=start_line)
    _parse_blocks(slide, body, doc)
    return slide


def _parse_blocks(slide: SlideModel, lines: list[str], doc: DocumentModel) -> None:
    i = 0
    plain: list[str] = []
    while i < len(lines):
        line = lines[i].rstrip()
        if not line.strip():
            i += 1
            continue
        if CHART_RE.match(line):
            chart_lines, i = _collect_until_blank_or_marker(lines, i + 1)
            slide.blocks.append(ContentBlock(type="chart", chart=_parse_chart(chart_lines, slide, doc)))
            continue
        im = IMAGE_RE.match(line)
        if im:
            path = _clean(im.group(1))
            role, caption, i = _parse_image_meta(lines, i + 1)
            slide.blocks.append(ContentBlock(type="image", image=ImageSpec(path=path, role=role, caption=caption)))
            continue
        if line.strip().startswith("|"):
            table_lines, i = _collect_table(lines, i)
            slide.blocks.append(ContentBlock(type="table", table=_parse_table(table_lines, doc, slide.source_line + i)))
            continue
        cm = COLUMN_RE.match(line)
        if cm:
            cards, i = _parse_columns(lines, i)
            slide.blocks.append(ContentBlock(type="cards", cards=cards))
            continue
        plain.append(line)
        i += 1

    metrics, bullets, text = _parse_plain(plain)
    if metrics:
        slide.blocks.insert(0, ContentBlock(type="metric", metrics=metrics))
    if bullets or text:
        slide.blocks.insert(0, ContentBlock(type="text", text=text, bullets=bullets))


def _parse_plain(lines: list[str]) -> tuple[list[Metric], list[str], str]:
    metrics: list[Metric] = []
    bullets: list[str] = []
    paras: list[str] = []
    for raw in lines:
        line = _clean(raw)
        if not line:
            continue
        if line.startswith(("- ", "* ", "• ")):
            bullets.append(_clean(line[2:]))
            continue
        kv = re.match(r"^([^:：]{1,28})[:：]\s*(.+)$", line)
        if kv and re.search(r"\d", kv.group(2)):
            metrics.append(Metric(label=_clean(kv.group(1)), value=_clean(kv.group(2))))
        else:
            paras.append(line)
    return metrics, bullets, "\n".join(paras)


def _parse_columns(lines: list[str], start: int) -> tuple[list[Card], int]:
    cards: list[Card] = []
    i = start
    current: Card | None = None
    while i < len(lines):
        line = lines[i].rstrip()
        cm = COLUMN_RE.match(line)
        if cm:
            if current:
                cards.append(current)
            current = Card(title=_clean(cm.group(2)))
            i += 1
            continue
        if not line.strip():
            i += 1
            continue
        if line.strip() == "---" or CHART_RE.match(line) or IMAGE_RE.match(line) or line.strip().startswith("|"):
            break
        if current is None:
            break
        item = _clean(line.lstrip("-*• "))
        if item:
            current.bullets.append(item)
        i += 1
    if current:
        cards.append(current)
    return cards, i


def _parse_table(lines: list[str], doc: DocumentModel, line_no: int) -> TableSpec:
    rows = [[_clean(cell) for cell in line.strip().strip("|").split("|")] for line in lines if line.strip()]
    rows = [row for row in rows if not all(re.match(r"^-+$", c.replace(" ", "")) for c in row)]
    if not rows:
        doc.diagnostics.append(f"Line {line_no}: empty markdown table.")
        return TableSpec(headers=[], rows=[])
    return TableSpec(headers=rows[0], rows=rows[1:])


def _parse_chart(lines: list[str], slide: SlideModel, doc: DocumentModel) -> ChartSpec:
    data: dict[str, Any] = {"type": "bar", "title": slide.title, "categories": [], "series": []}
    current_series: dict[str, Any] | None = None
    for raw in lines:
        line = raw.strip()
        if not line:
            continue
        key_value = re.match(r"^([A-Za-z_]+)\s*:\s*(.+)$", line)
        if key_value:
            key, value = key_value.group(1).lower(), key_value.group(2).strip()
            if key == "type":
                data["type"] = value.lower()
            elif key == "title":
                data["title"] = _clean(value)
            elif key == "categories":
                data["categories"] = _parse_list(value)
            elif key == "name":
                current_series = {"name": _clean(value), "values": []}
                data["series"].append(current_series)
            elif key == "values" and current_series is not None:
                current_series["values"] = [_to_number(x) for x in _parse_list(value)]
            continue
        series_line = re.match(r"^-\s*([^:：]+)[:：]\s*(.+)$", line)
        if series_line:
            data["series"].append({"name": _clean(series_line.group(1)), "values": [_to_number(x) for x in _parse_list(series_line.group(2))]})
    if not data["categories"] or not data["series"]:
        doc.diagnostics.append(f"Line {slide.source_line}: chart block needs categories and at least one series.")
    return ChartSpec(chart_type=data["type"], title=data["title"], categories=data["categories"], series=data["series"])


def _parse_image_meta(lines: list[str], start: int) -> tuple[str, str, int]:
    role = "right"
    caption = ""
    i = start
    while i < len(lines):
        line = lines[i].strip()
        if not line:
            i += 1
            continue
        if any((VISUAL_RE.match(line), CHART_RE.match(line), COLUMN_RE.match(line), IMAGE_RE.match(line), line.startswith("|"))):
            break
        kv = re.match(r"^(role|caption)\s*:\s*(.+)$", line, re.I)
        if not kv:
            break
        if kv.group(1).lower() == "role":
            role = _clean(kv.group(2)).lower()
        else:
            caption = _clean(kv.group(2))
        i += 1
    return role, caption, i


def _collect_table(lines: list[str], start: int) -> tuple[list[str], int]:
    i = start
    out: list[str] = []
    while i < len(lines) and lines[i].strip().startswith("|"):
        out.append(lines[i])
        i += 1
    return out, i


def _collect_until_blank_or_marker(lines: list[str], start: int) -> tuple[list[str], int]:
    i = start
    out: list[str] = []
    while i < len(lines):
        line = lines[i]
        if line.strip() == "---" or IMAGE_RE.match(line) or COLUMN_RE.match(line) or line.strip().startswith("|"):
            break
        if not line.strip() and out:
            break
        out.append(line)
        i += 1
    return out, i


def _parse_list(value: str) -> list[str]:
    value = value.strip()
    if value.startswith("[") and value.endswith("]"):
        value = value[1:-1]
    return [_clean(x.strip().strip("\"'")) for x in value.split(",") if x.strip()]


def _to_number(value: str) -> float:
    cleaned = re.sub(r"[%千,，\s]", "", str(value))
    try:
        return float(cleaned)
    except ValueError:
        return 0.0


def _clean(text: str) -> str:
    text = str(text or "").strip()
    text = re.sub(r"\*\*([^*]+)\*\*", r"\1", text)
    return text
