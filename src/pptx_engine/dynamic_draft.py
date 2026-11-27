from __future__ import annotations

import json
import shutil
from dataclasses import dataclass
from pathlib import Path

from .draft import (
    SlideContent, _replace_semantic_card, _replace_title,
    balanced_chunks, extract_slide_content,
)
from .editor import _find_shape
from .powerpoint import powerpoint_app


@dataclass
class PlannedSlide:
    source_slide: int
    part: int
    part_count: int
    title: str
    items: list[str]
    layout: str


def plan_dynamic_slides(source: Path) -> list[PlannedSlide]:
    result: list[PlannedSlide] = []
    output_index = 0
    for content in extract_slide_content(source):
        part_count = 2 if len(content.items) > 15 else 1
        parts = balanced_chunks(content.items, part_count)
        for part, items in enumerate(parts, 1):
            if len(items) <= 4:
                layout = "bands"
            elif len(items) <= 6:
                layout = "two"
            elif len(items) <= 9:
                layout = "three"
            elif len(items) <= 12:
                layout = "hero" if output_index % 2 else "grid"
            else:
                layout = "grid"
            title = content.title if part == 1 else f"{content.title} — продолжение"
            result.append(PlannedSlide(content.number, part, part_count, title, items, layout))
            output_index += 1
    return result


def _set_box(shape, left: float, top: float, width: float, height: float) -> None:
    frame = shape.TextFrame2
    if int(frame.AutoSize) != 0:
        frame.AutoSize = 0
    shape.Left, shape.Top, shape.Width, shape.Height = left, top, width, height
    shape.Visible = -1


def _configure_layout(slide, layout: str) -> list[str]:
    if layout == "three":
        names = ["CardLeft", "CardCenter", "CardRight"]
        for name in names:
            _find_shape(slide, name).Visible = -1
        return names

    names = ["CardLeft", "CardRightTop", "CardRightMiddle", "CardRightBottom"]
    shapes = {name: _find_shape(slide, name) for name in names}
    if layout == "two":
        _set_box(shapes["CardLeft"], 34, 176.5, 438, 320.3)
        _set_box(shapes["CardRightTop"], 488, 176.5, 425.6, 320.3)
        shapes["CardRightMiddle"].Visible = 0
        shapes["CardRightBottom"].Visible = 0
        return ["CardLeft", "CardRightTop"]
    if layout == "grid":
        positions = {
            "CardLeft": (34, 176.5, 438, 151),
            "CardRightTop": (488, 176.5, 425.6, 151),
            "CardRightMiddle": (34, 345.5, 438, 151),
            "CardRightBottom": (488, 345.5, 425.6, 151),
        }
        for name, box in positions.items():
            _set_box(shapes[name], *box)
        return names
    if layout == "bands":
        for index, name in enumerate(names):
            _set_box(shapes[name], 34, 176.5 + index * 82, 879.6, 68)
        return names
    if layout == "hero":
        positions = {
            "CardLeft": (34, 176.5, 438, 320.3),
            "CardRightTop": (488, 176.5, 425.6, 96),
            "CardRightMiddle": (488, 288.5, 425.6, 96),
            "CardRightBottom": (488, 400.5, 425.6, 96),
        }
        for name, box in positions.items():
            _set_box(shapes[name], *box)
        return names
    raise ValueError(f"Unknown dynamic layout: {layout}")


def _weighted_chunks(items: list[str], weights: list[float]) -> list[list[str]]:
    if not items:
        return [[] for _ in weights]
    chunks: list[list[str]] = [[] for _ in weights]
    total = sum(max(len(item), 1) for item in items)
    remaining_weight = sum(weights)
    position = 0
    for index, weight in enumerate(weights):
        if position >= len(items):
            break
        remaining_slots = len(weights) - index
        if index == len(weights) - 1:
            chunks[index] = items[position:]
            break
        target = total * weight / remaining_weight
        current = 0
        while position < len(items) and len(items) - position > remaining_slots - 1:
            item = items[position]
            if chunks[index] and current >= target:
                break
            chunks[index].append(item)
            current += max(len(item), 1)
            position += 1
        total -= current
        remaining_weight -= weight
    return chunks


def _chunks_for_layout(items: list[str], layout: str, count: int) -> list[list[str]]:
    if layout == "hero":
        return _weighted_chunks(items, [3, 1, 1, 1])
    return balanced_chunks(items, count)


def create_dynamic_anton_deck(
    source: Path,
    template_three: Path,
    template_four: Path,
    output: Path,
    preview_dir: Path,
    report_path: Path,
) -> dict:
    plan = plan_dynamic_slides(source)
    template_for = lambda item: template_three if item.layout == "three" else template_four
    output.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(template_for(plan[0]), output)
    preview_dir.mkdir(parents=True, exist_ok=True)
    reports: list[dict] = []
    with powerpoint_app() as app:
        presentation = app.Presentations.Open(str(output.resolve()), ReadOnly=False, Untitled=False, WithWindow=False)
        try:
            for item in plan[1:]:
                presentation.Slides.InsertFromFile(str(template_for(item).resolve()), presentation.Slides.Count)
            presentation.PageSetup.FirstSlideNumber = 1
            for index, item in enumerate(plan, 1):
                slide = presentation.Slides(index)
                card_names = _configure_layout(slide, item.layout)
                chunks = _chunks_for_layout(item.items, item.layout, len(card_names))
                warnings = _replace_title(_find_shape(slide, "SlideTitle"), item.title)
                for name, chunk in zip(card_names, chunks):
                    shape = _find_shape(slide, name)
                    if chunk:
                        warnings.extend(_replace_semantic_card(shape, chunk))
                    else:
                        shape.Visible = 0
                reports.append({
                    "output_slide": index,
                    "source_slide": item.source_slide,
                    "part": item.part,
                    "part_count": item.part_count,
                    "layout": item.layout,
                    "title": item.title,
                    "text_blocks": len(item.items) + 1,
                    "warnings": warnings,
                })
            presentation.Save()
            for index in range(1, presentation.Slides.Count + 1):
                presentation.Slides(index).Export(str((preview_dir / f"slide-{index:03d}.png").resolve()), "PNG")
        finally:
            presentation.Close()
    report = {
        "source": str(source.resolve()),
        "output": str(output.resolve()),
        "slide_count": len(plan),
        "source_slide_count": 15,
        "all_source_slides_present": {item.source_slide for item in plan} == set(range(1, 16)),
        "slides": reports,
        "layout_counts": {name: sum(item.layout == name for item in plan) for name in ("two", "three", "grid", "hero", "bands")},
        "limitations": [
            "All source text blocks are preserved, with continuation labels added where a source slide is split.",
            "Charts, source diagrams, and source images are not transferred in this iteration.",
            "No font-size reduction is performed; any remaining overflow is reported.",
            "Layouts are composed from approved template shapes; no new PowerPoint master/layout is created.",
        ],
    }
    report_path.parent.mkdir(parents=True, exist_ok=True)
    report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    return report
