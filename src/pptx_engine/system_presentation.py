from __future__ import annotations

import json
import re
import shutil
from pathlib import Path

from .adaptive_experiment import BLUE, GRAY, TEXT, _card, _clear_content, _overflow, _replace_title, _set_font
from .component_catalog import _label, _rect
from .component_registry import ComponentInstance, ComponentRegistry, SlidePlan
from .draft import SlideContent, extract_slide_content
from .powerpoint import powerpoint_app


def _clean(value: str) -> str:
    return re.sub(r"\s+", " ", value.replace("\x0b", " ").replace("\\", " ")).strip()


def _chunks(value: str, limit: int = 440) -> list[str]:
    value = _clean(value)
    if len(value) <= limit:
        return [value] if value else []
    sentences = re.split(r"(?<=[.!?])\s+", value)
    result, current = [], ""
    for sentence in sentences:
        if len(current) + len(sentence) + 1 <= limit:
            current = f"{current} {sentence}".strip()
        else:
            if current:
                result.append(current)
            current = sentence
    if current:
        result.append(current)
    return result


def _title(value: str, fallback: str) -> str:
    value = _clean(value)
    if not value or value.isdigit():
        return fallback
    if len(value) <= 78:
        return value
    stop = value.find(". ", 45, 78)
    return value[: stop + 1 if stop > 0 else 75].rstrip() + ("" if stop > 0 else "…")


def _meaningful_items(content: SlideContent) -> list[str]:
    result = []
    for item in content.items:
        value = _clean(item)
        if not value or value.isdigit() or set(value) <= {"/", "\\", "-"}:
            continue
        if value.lower() in {"источник", "источник:", "подробнее"}:
            continue
        result.extend(_chunks(value))
    return result


def _compact_short_items(items: list[str]) -> list[str]:
    """Combine adjacent labels/values into one semantic summary card."""
    if len(items) <= 6:
        return items
    result: list[str] = []
    buffer: list[str] = []
    def flush():
        nonlocal buffer
        if buffer:
            result.append("Ключевые данные. " + " · ".join(buffer))
            buffer = []
    for item in items:
        if len(item) <= 90:
            buffer.append(item)
            if len(buffer) == 5:
                flush()
        else:
            flush(); result.append(item)
    flush()
    return result


def _split_heading_body(text: str) -> list[str]:
    match = re.search(r"[.!?](?:\s|$)", text)
    if match and 28 <= match.end() <= 125:
        return [text[: match.end()].strip(), text[match.end():].strip()]
    words = text.split()
    if len(words) > 18:
        return [" ".join(words[:10]), " ".join(words[10:])]
    return [text]


def _new_slide(presentation, seed: Path, title: str):
    presentation.Slides.InsertFromFile(str(seed), presentation.Slides.Count)
    slide = presentation.Slides(presentation.Slides.Count)
    _clear_content(slide)
    if title:
        _replace_title(slide.Shapes(1), title)
    else:
        slide.Shapes(1).TextFrame2.TextRange.Text = " "
    return slide


def _render_cover(slide, title: str, subtitle: str):
    _clear_content(slide)
    title_shape = slide.Shapes(1)
    title_shape.Left, title_shape.Top, title_shape.Width, title_shape.Height = 48, 140, 650, 150
    _replace_title(title_shape, title)
    _set_font(title_shape.TextFrame2.TextRange.Font, size=40, bold=False, color=TEXT)
    _rect(slide, 48, 320, 864, 108)
    _label(slide, 72, 346, 816, 54, subtitle, 20, True, BLUE)


def _render_section(slide, number: str, label: str):
    _clear_content(slide)
    title_shape = slide.Shapes(1); title_shape.TextFrame2.TextRange.Text = ""
    _rect(slide, 48, 150, 864, 270)
    _label(slide, 82, 188, 180, 92, number, 56, True, BLUE)
    _label(slide, 82, 292, 760, 90, label, 28, True)


def _render_contents(slide, content: SlideContent):
    _clear_content(slide); _replace_title(slide.Shapes(1), "Содержание")
    items = [item for item in _meaningful_items(content) if len(item) > 3][:12]
    midpoint = (len(items) + 1) // 2
    for index, group in enumerate((items[:midpoint], items[midpoint:])):
        _card(slide, 48 + index * 444, 150, 432, ["Разделы", *group])


def _render_cards(presentation, seed: Path, title: str, items: list[str], source_number: int,
                  plans: list[dict], warnings: list[dict]):
    registry = ComponentRegistry(); index = 0; continuation = 1
    while index < len(items):
        page_title = title if continuation == 1 else f"{title} — продолжение {continuation}"
        slide = _new_slide(presentation, seed, page_title)
        columns = [{"x": 48.0, "y": 150.0}, {"x": 486.0, "y": 150.0}]
        page_components = []
        placed = 0
        while index < len(items):
            if placed >= 4:
                break
            text = items[index]
            column_index = 0 if columns[0]["y"] <= columns[1]["y"] else 1
            column = columns[column_index]
            shape = _card(slide, column["x"], column["y"], 426, _split_heading_body(text))
            bottom = float(shape.Top) + float(shape.Height)
            if bottom > 505:
                shape.Delete()
                other = 1 - column_index; column = columns[other]
                shape = _card(slide, column["x"], column["y"], 426, _split_heading_body(text))
                bottom = float(shape.Top) + float(shape.Height)
                if bottom > 505:
                    shape.Delete()
                    break
                column_index = other
            columns[column_index]["y"] = bottom + 12
            parts = _split_heading_body(text)
            body = parts[1] if len(parts) > 1 and parts[1] else text
            page_components.append(ComponentInstance(component="thesis", columns=6, data={"title": parts[0][:90], "body": body[:500]}))
            index += 1; placed += 1
        if placed == 0:
            # A single unusually long chunk receives the full row.
            text = items[index]
            shape = _card(slide, 48, 150, 864, _split_heading_body(text))
            parts = _split_heading_body(text)
            body = parts[1] if len(parts) > 1 and parts[1] else text
            page_components.append(ComponentInstance(component="thesis", columns=12, data={"title": parts[0][:90], "body": body[:500]}))
            index += 1
        plan = SlidePlan(title=page_title, main_message=page_title, components=page_components,
                         source_notes=[f"Исходный слайд {source_number}"])
        registry.validate_plan(plan)
        plans.append({"output_slide": int(slide.SlideIndex), "source_slide": source_number, "plan": plan.model_dump(mode="json")})
        slide_warnings = _overflow(slide, float(presentation.PageSetup.SlideHeight))
        if slide_warnings:
            warnings.append({"output_slide": int(slide.SlideIndex), "warnings": slide_warnings})
        continuation += 1


def build_system_presentation(source: Path, seed: Path, output_dir: Path) -> dict:
    source, seed, output_dir = source.resolve(), seed.resolve(), output_dir.resolve()
    output_dir.mkdir(parents=True, exist_ok=True); previews = output_dir / "previews"; previews.mkdir(exist_ok=True)
    output = output_dir / "fintech-pulse-design-system.pptx"
    contents = extract_slide_content(source)
    shutil.copy2(seed, output)
    plans: list[dict] = []; warnings: list[dict] = []
    section_labels: dict[int, str] = {}
    for position, content in enumerate(contents):
        if _clean(content.title).isdigit() and content.items:
            section_labels[content.number] = _clean(content.items[0])

    with powerpoint_app() as app:
        presentation = app.Presentations.Open(str(output), ReadOnly=False, Untitled=False, WithWindow=False)
        try:
            _render_cover(presentation.Slides(1), _clean(contents[0].title), _clean(contents[0].items[0]))
            plans.append({"output_slide": 1, "source_slide": 1, "kind": "cover"})
            for content in contents[1:]:
                raw_title = _clean(content.title)
                if content.number == 2:
                    slide = _new_slide(presentation, seed, "Содержание"); _render_contents(slide, content)
                    plans.append({"output_slide": int(slide.SlideIndex), "source_slide": 2, "kind": "contents"})
                    continue
                if raw_title.isdigit() and content.number in section_labels:
                    slide = _new_slide(presentation, seed, ""); _render_section(slide, raw_title, section_labels[content.number])
                    plans.append({"output_slide": int(slide.SlideIndex), "source_slide": content.number, "kind": "section"})
                    continue
                fallback = section_labels.get(content.number - 1, f"Материалы раздела {content.number}")
                title = _title(raw_title, fallback)
                items = _compact_short_items(_meaningful_items(content))
                if raw_title and len(raw_title) > 105:
                    items.insert(0, raw_title)
                if not items:
                    slide = _new_slide(presentation, seed, title)
                    plans.append({"output_slide": int(slide.SlideIndex), "source_slide": content.number, "kind": "divider"})
                else:
                    _render_cards(presentation, seed, title, items, content.number, plans, warnings)
            presentation.Save()
            for index in range(1, int(presentation.Slides.Count) + 1):
                presentation.Slides(index).Export(str(previews / f"slide-{index:03d}.png"), "PNG")
        finally:
            presentation.Close()
    report = {"source": str(source), "output": str(output), "source_slide_count": len(contents),
              "output_slide_count": len(plans), "plans": plans, "warnings": warnings,
              "rules": ["No automatic font reduction", "Dense source slides continue on additional slides", "All generated content remains editable"]}
    (output_dir / "build-report.json").write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    return report
