from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Any

from .model import Card, ChartSpec, ContentBlock, DocumentModel, ImageSpec, Metric, SlideModel, TableSpec


VISUAL_RE = re.compile(r"^\s*\*\*Visual:\s*([^*]+)\*\*\s*$", re.I)
SLIDE_RE = re.compile(r"^\s*#{1,3}\s*(?:Slide\s+\d+\s*[:：]\s*)?(.+?)\s*$", re.I)
COLUMN_RE = re.compile(r"^\s*\[Column\s*(\d+)?\s*[:：]\s*(.+?)\]\s*$", re.I)
IMAGE_RE = re.compile(r"^\s*\[Image\s*[:：]\s*(.+?)\]\s*$", re.I)
CHART_RE = re.compile(r"^\s*\[Chart\]\s*$", re.I)
NOTES_RE = re.compile(r"^\s*(?:notes?|speaker notes|备注)\s*[:：]\s*(.*)$", re.I)


IMAGE_SUFFIXES = {".png", ".jpg", ".jpeg", ".webp", ".bmp"}
EXCEL_SUFFIXES = {".xlsx", ".xlsm"}


def load_document(path: Path) -> DocumentModel:
    suffix = path.suffix.lower()
    if suffix == ".json":
        return _load_json_document(path)
    if suffix in EXCEL_SUFFIXES:
        return _load_excel_document(path)
    if suffix in IMAGE_SUFFIXES:
        return _load_image_document(path)
    return parse_markdown(path.read_text(encoding="utf-8-sig"), source_path=path)


def parse_markdown(text: str, source_path: Path | None = None) -> DocumentModel:
    doc = DocumentModel(source_path=source_path)
    chunks = _split_slides(text)
    for start_line, chunk in chunks:
        slide = _parse_slide(chunk, start_line, doc)
        if slide:
            doc.slides.append(slide)
    if doc.slides and not doc.title:
        doc.title = doc.slides[0].title
    if not doc.slides:
        doc.diagnostics.append("No slides were parsed from input.")
    return doc


def _split_slides(text: str) -> list[tuple[int, list[str]]]:
    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    chunks: list[tuple[int, list[str]]] = []
    current: list[str] = []
    start = 1
    in_fence = False

    for line_no, line in enumerate(lines, 1):
        stripped = line.strip()
        if stripped.startswith("```"):
            in_fence = not in_fence
        if not in_fence and stripped == "---":
            if any(x.strip() for x in current):
                chunks.append((start, current))
            current = []
            start = line_no + 1
            continue
        if not in_fence and SLIDE_RE.match(line) and any(x.strip() for x in current):
            chunks.append((start, current))
            current = [line]
            start = line_no
            continue
        current.append(line)

    if any(x.strip() for x in current):
        chunks.append((start, current))
    return chunks


def _parse_slide(lines: list[str], start_line: int, doc: DocumentModel) -> SlideModel | None:
    title = ""
    visual = "auto"
    body: list[str] = []
    notes: list[str] = []
    notes_mode = False

    for line in lines:
        if not title:
            heading = SLIDE_RE.match(line)
            if heading:
                title = _clean(heading.group(1))
                continue
        visual_match = VISUAL_RE.match(line)
        if visual_match:
            visual = _clean(visual_match.group(1)).lower()
            continue
        notes_match = NOTES_RE.match(line)
        if notes_match:
            notes_mode = True
            first = _clean(notes_match.group(1))
            if first:
                notes.append(first)
            continue
        if notes_mode:
            if line.strip() and not _is_marker(line):
                notes.append(_clean(line.lstrip("-*• ")))
                continue
            notes_mode = False
        body.append(line)

    if not title:
        first = next((x.strip() for x in body if x.strip()), "Untitled")
        title = _clean(first)[:48]
        doc.diagnostics.append(f"Line {start_line}: slide has no heading; using first text as title.")

    slide = SlideModel(title=title, visual=visual, notes=notes, source_line=start_line)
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
            chart_lines, i = _collect_until_marker(lines, i + 1)
            slide.blocks.append(ContentBlock(type="chart", chart=_parse_chart(chart_lines, slide, doc)))
            continue
        image_match = IMAGE_RE.match(line)
        if image_match:
            path = _clean(image_match.group(1))
            role, caption, i = _parse_image_meta(lines, i + 1)
            slide.blocks.append(ContentBlock(type="image", image=ImageSpec(path=path, role=role, caption=caption)))
            continue
        if line.strip().startswith("|"):
            table_lines, i = _collect_table(lines, i)
            slide.blocks.append(ContentBlock(type="table", table=_parse_table(table_lines, doc, slide.source_line + i)))
            continue
        if COLUMN_RE.match(line):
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
        metric_match = re.match(r"^([^:：]{1,32})[:：]\s*(.+)$", line)
        if metric_match and re.search(r"\d", metric_match.group(2)):
            metrics.append(
                Metric(
                    label=_clean(metric_match.group(1)),
                    value=_clean(metric_match.group(2)),
                    status=_status_from_text(line),
                )
            )
        else:
            paras.append(line)
    return metrics, bullets, "\n".join(paras)


def _parse_columns(lines: list[str], start: int) -> tuple[list[Card], int]:
    cards: list[Card] = []
    current: Card | None = None
    i = start
    while i < len(lines):
        line = lines[i].rstrip()
        column_match = COLUMN_RE.match(line)
        if column_match:
            if current:
                cards.append(current)
            current = Card(title=_clean(column_match.group(2)))
            i += 1
            continue
        if not line.strip():
            i += 1
            continue
        if _is_marker(line):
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
    rows = [row for row in rows if not all(re.match(r"^:?-{2,}:?$", c.replace(" ", "")) for c in row)]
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
        key_value = re.match(r"^([A-Za-z_]+)\s*[:：]\s*(.+)$", line)
        if key_value:
            key, value = key_value.group(1).lower(), key_value.group(2).strip()
            if key == "type":
                data["type"] = value.lower()
            elif key == "title":
                data["title"] = _clean(value)
            elif key == "categories":
                data["categories"] = _parse_list(value)
            elif key in {"name", "series"}:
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
        if _is_marker(line):
            break
        kv = re.match(r"^(role|caption)\s*[:：]\s*(.+)$", line, re.I)
        if not kv:
            break
        if kv.group(1).lower() == "role":
            role = _clean(kv.group(2)).lower()
        else:
            caption = _clean(kv.group(2))
        i += 1
    return role, caption, i


def _load_json_document(path: Path) -> DocumentModel:
    data = json.loads(path.read_text(encoding="utf-8-sig"))
    doc = DocumentModel(title=data.get("title", ""), source_path=path)
    for idx, raw in enumerate(data.get("slides", []), 1):
        slide = SlideModel(
            title=raw.get("title") or f"Slide {idx}",
            visual=raw.get("visual") or raw.get("visual_type") or "auto",
            subtitle=raw.get("subtitle", ""),
            notes=list(raw.get("notes", [])),
            source_line=idx,
        )
        for block in raw.get("blocks", []):
            slide.blocks.append(_block_from_json(block))
        doc.slides.append(slide)
    if doc.slides and not doc.title:
        doc.title = doc.slides[0].title
    return doc


def _block_from_json(block: dict[str, Any]) -> ContentBlock:
    kind = block.get("type", "text")
    if kind == "metric":
        return ContentBlock(type="metric", metrics=[Metric(**m) for m in block.get("metrics", [])])
    if kind == "cards":
        return ContentBlock(type="cards", cards=[Card(title=c.get("title", ""), bullets=list(c.get("bullets", [])), icon=c.get("icon", "")) for c in block.get("cards", [])])
    if kind == "chart":
        raw_chart = block.get("chart", {})
        return ContentBlock(
            type="chart",
            chart=ChartSpec(
                chart_type=block.get("chart_type") or raw_chart.get("type", "bar"),
                title=block.get("title") or raw_chart.get("title", ""),
                categories=block.get("categories") or raw_chart.get("categories", []),
                series=block.get("series") or raw_chart.get("series", []),
            ),
        )
    if kind == "table":
        raw_table = block.get("table", {})
        return ContentBlock(type="table", table=TableSpec(headers=block.get("headers") or raw_table.get("headers", []), rows=block.get("rows") or raw_table.get("rows", [])))
    if kind == "image":
        raw_image = block.get("image", {})
        return ContentBlock(type="image", image=ImageSpec(path=block.get("path") or raw_image.get("path", ""), role=block.get("role") or raw_image.get("role", "right"), caption=block.get("caption") or raw_image.get("caption", "")))
    return ContentBlock(type="text", text=block.get("text", ""), bullets=list(block.get("bullets", [])))


def _load_image_document(path: Path) -> DocumentModel:
    title = path.stem.replace("_", " ").replace("-", " ").strip().title() or "Image"
    slide = SlideModel(
        title=title,
        visual="image-full",
        blocks=[ContentBlock(type="image", image=ImageSpec(path=str(path), role="full"))],
        source_line=1,
    )
    return DocumentModel(title=title, slides=[slide], source_path=path)


def _load_excel_document(path: Path) -> DocumentModel:
    try:
        from openpyxl import load_workbook
    except ImportError as exc:
        raise RuntimeError("Excel input requires openpyxl. Install requirements.txt first.") from exc

    wb = load_workbook(path, data_only=True, read_only=True)
    doc = DocumentModel(title=path.stem, source_path=path)
    for sheet in wb.worksheets:
        rows = [[_clean(cell) for cell in row] for row in sheet.iter_rows(values_only=True)]
        rows = [row for row in rows if any(cell for cell in row)]
        if not rows:
            continue
        headers = [str(x) for x in rows[0]]
        body = [[str(x) for x in row] for row in rows[1:9]]
        slide = SlideModel(title=sheet.title, visual="table", source_line=1)
        slide.blocks.append(ContentBlock(type="table", table=TableSpec(headers=headers, rows=body)))
        chart = _chart_from_sheet(sheet.title, headers, body)
        if chart:
            slide.blocks.append(ContentBlock(type="chart", chart=chart))
            slide.visual = "chart-bar"
        doc.slides.append(slide)
    if not doc.slides:
        doc.diagnostics.append(f"Excel file has no non-empty sheets: {path}")
    return doc


def _chart_from_sheet(title: str, headers: list[str], rows: list[list[str]]) -> ChartSpec | None:
    if len(headers) < 2 or not rows:
        return None
    categories: list[str] = []
    values: list[float] = []
    for row in rows[:8]:
        if len(row) < 2:
            continue
        num = _to_number(row[1])
        if num == 0 and not re.search(r"\d", str(row[1])):
            continue
        categories.append(str(row[0]))
        values.append(num)
    if len(categories) < 2:
        return None
    return ChartSpec(chart_type="bar", title=title, categories=categories, series=[{"name": headers[1], "values": values}])


def _collect_table(lines: list[str], start: int) -> tuple[list[str], int]:
    i = start
    out: list[str] = []
    while i < len(lines) and lines[i].strip().startswith("|"):
        out.append(lines[i])
        i += 1
    return out, i


def _collect_until_marker(lines: list[str], start: int) -> tuple[list[str], int]:
    i = start
    out: list[str] = []
    while i < len(lines):
        line = lines[i]
        if _is_marker(line):
            break
        if not line.strip() and out:
            break
        out.append(line)
        i += 1
    return out, i


def _is_marker(line: str) -> bool:
    stripped = line.strip()
    return bool(
        stripped == "---"
        or VISUAL_RE.match(stripped)
        or CHART_RE.match(stripped)
        or IMAGE_RE.match(stripped)
        or COLUMN_RE.match(stripped)
        or stripped.startswith("|")
    )


def _parse_list(value: str) -> list[str]:
    value = str(value).strip()
    if value.startswith("[") and value.endswith("]"):
        value = value[1:-1]
    return [_clean(x.strip().strip("\"'")) for x in value.split(",") if x.strip()]


def _to_number(value: Any) -> float:
    if isinstance(value, (int, float)):
        return float(value)
    cleaned = re.sub(r"[%,，\s]", "", str(value))
    try:
        return float(cleaned)
    except ValueError:
        return 0.0


def _status_from_text(text: str) -> str:
    lower = text.lower()
    if any(key in lower for key in ["risk", "red", "高风险", "异常", "告警", "watch"]):
        return "risk"
    if any(key in lower for key in ["ok", "green", "达标", "健康", "完成"]):
        return "ok"
    return "neutral"


def _clean(text: Any) -> str:
    text = "" if text is None else str(text)
    text = text.strip()
    text = re.sub(r"\*\*([^*]+)\*\*", r"\1", text)
    return text
