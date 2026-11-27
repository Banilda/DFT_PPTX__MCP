from __future__ import annotations

import json
import shutil
from dataclasses import dataclass
from pathlib import Path

from pptx import Presentation

from .editor import _apply_font, _find_shape, _font_key
from .powerpoint import powerpoint_app


@dataclass
class SlideContent:
    number: int
    title: str
    items: list[str]


def _shape_texts(shape) -> list[str]:
    result: list[str] = []
    if getattr(shape, "has_text_frame", False):
        value = shape.text.strip()
        if value:
            result.append(value)
    if getattr(shape, "has_table", False):
        for row in shape.table.rows:
            for cell in row.cells:
                value = cell.text.strip()
                if value:
                    result.append(value)
    if hasattr(shape, "shapes"):
        for child in shape.shapes:
            result.extend(_shape_texts(child))
    return result


def extract_slide_content(source: Path) -> list[SlideContent]:
    presentation = Presentation(str(source))
    result: list[SlideContent] = []
    for number, slide in enumerate(presentation.slides, 1):
        texts: list[str] = []
        for shape in slide.shapes:
            texts.extend(_shape_texts(shape))
        if texts:
            result.append(SlideContent(number=number, title=texts[0], items=texts[1:]))
        else:
            result.append(SlideContent(number=number, title=f"Slide {number}", items=[]))
    return result


def balanced_chunks(items: list[str], count: int) -> list[list[str]]:
    """Split contiguous content into visually balanced text columns."""
    if count < 1:
        raise ValueError("count must be positive")
    chunks: list[list[str]] = [[] for _ in range(count)]
    if not items:
        return chunks
    total = sum(max(len(item), 1) for item in items)
    target = total / count
    chunk_index = 0
    current = 0
    for position, item in enumerate(items):
        remaining_items = len(items) - position
        remaining_chunks = count - chunk_index
        must_leave_one_per_chunk = remaining_items == remaining_chunks - 1
        if (
            chunk_index < count - 1
            and chunks[chunk_index]
            and (current >= target or must_leave_one_per_chunk)
            and remaining_items >= remaining_chunks - 1
        ):
            chunk_index += 1
            current = 0
        chunks[chunk_index].append(item)
        current += max(len(item), 1)
    return chunks


def _paragraph_format_key(paragraph) -> dict:
    fmt = paragraph.ParagraphFormat
    fields = ("Alignment", "SpaceBefore", "SpaceAfter", "SpaceWithin", "FirstLineIndent", "LeftIndent")
    result = {}
    for field in fields:
        try:
            result[field] = getattr(fmt, field)
        except Exception:
            result[field] = None
    return result


def _apply_paragraph_format(paragraph, values: dict) -> None:
    fmt = paragraph.ParagraphFormat
    for field, value in values.items():
        if value is not None:
            try:
                setattr(fmt, field, value)
            except Exception:
                pass


def _replace_semantic_card(shape, items: list[str]) -> list[str]:
    warnings: list[str] = []
    frame = shape.TextFrame2
    original = frame.TextRange
    runs = original.Runs
    title_font = _font_key(runs.Item(1).Font)
    body_font = _font_key(runs.Item(2).Font) if runs.Count >= 2 else title_font
    paragraphs = original.Paragraphs
    title_paragraph = _paragraph_format_key(paragraphs.Item(1))
    body_paragraph = _paragraph_format_key(paragraphs.Item(2)) if paragraphs.Count >= 2 else title_paragraph
    geometry = (float(shape.Left), float(shape.Top), float(shape.Width), float(shape.Height), float(shape.Rotation))
    if int(frame.AutoSize) != 0:
        frame.AutoSize = 0
        warnings.append(f"{shape.Name}: AutoSize disabled in the generated copy to prevent geometry/font changes.")
    frame.TextRange.Text = "\r".join(items)
    shape.Left, shape.Top, shape.Width, shape.Height, shape.Rotation = geometry
    new_paragraphs = frame.TextRange.Paragraphs
    for index in range(1, int(new_paragraphs.Count) + 1):
        paragraph = new_paragraphs.Item(index)
        _apply_font(paragraph.Font, title_font if index == 1 else body_font)
        _apply_paragraph_format(paragraph, title_paragraph if index == 1 else body_paragraph)
    available_height = float(shape.Height) - float(frame.MarginTop) - float(frame.MarginBottom)
    available_width = float(shape.Width) - float(frame.MarginLeft) - float(frame.MarginRight)
    if float(frame.TextRange.BoundHeight) > available_height + 0.5:
        warnings.append(
            f"{shape.Name}: vertical overflow ({float(frame.TextRange.BoundHeight):.1f} > {available_height:.1f} pt)."
        )
    if not bool(frame.WordWrap) and float(frame.TextRange.BoundWidth) > available_width + 0.5:
        warnings.append(
            f"{shape.Name}: horizontal overflow ({float(frame.TextRange.BoundWidth):.1f} > {available_width:.1f} pt)."
        )
    return warnings


def _replace_title(shape, value: str) -> list[str]:
    warnings: list[str] = []
    frame = shape.TextFrame2
    font = _font_key(frame.TextRange.Runs.Item(1).Font)
    paragraph_format = _paragraph_format_key(frame.TextRange.Paragraphs.Item(1))
    frame.TextRange.Text = value
    _apply_font(frame.TextRange.Font, font)
    _apply_paragraph_format(frame.TextRange.Paragraphs.Item(1), paragraph_format)
    available_height = float(shape.Height) - float(frame.MarginTop) - float(frame.MarginBottom)
    if float(frame.TextRange.BoundHeight) > available_height + 0.5:
        warnings.append(f"SlideTitle: vertical overflow ({float(frame.TextRange.BoundHeight):.1f} > {available_height:.1f} pt).")
    return warnings


def create_anton_draft(
    source: Path,
    template_three: Path,
    template_four: Path,
    output: Path,
    preview_dir: Path,
    report_path: Path,
) -> dict:
    contents = extract_slide_content(source)
    layouts = ["four" if len(item.items) > 9 or sum(map(len, item.items)) > 700 else "three" for item in contents]
    first_template = template_four if layouts[0] == "four" else template_three
    output.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(first_template, output)
    preview_dir.mkdir(parents=True, exist_ok=True)
    slide_reports: list[dict] = []
    with powerpoint_app() as app:
        presentation = app.Presentations.Open(str(output.resolve()), ReadOnly=False, Untitled=False, WithWindow=False)
        try:
            for index in range(1, len(contents)):
                template = template_four if layouts[index] == "four" else template_three
                presentation.Slides.InsertFromFile(str(template.resolve()), presentation.Slides.Count)
            presentation.PageSetup.FirstSlideNumber = 1
            for index, content in enumerate(contents, 1):
                slide = presentation.Slides(index)
                if layouts[index - 1] == "four":
                    card_names = ["CardLeft", "CardRightTop", "CardRightMiddle", "CardRightBottom"]
                else:
                    card_names = ["CardLeft", "CardCenter", "CardRight"]
                chunks = balanced_chunks(content.items, len(card_names))
                warnings = _replace_title(_find_shape(slide, "SlideTitle"), content.title)
                for name, chunk in zip(card_names, chunks):
                    warnings.extend(_replace_semantic_card(_find_shape(slide, name), chunk))
                slide_reports.append({
                    "source_slide": content.number,
                    "layout": layouts[index - 1],
                    "title": content.title,
                    "source_text_blocks": len(content.items) + 1,
                    "assigned_text_blocks": sum(len(chunk) for chunk in chunks) + 1,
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
        "slide_count": len(contents),
        "all_text_blocks_assigned": all(
            item["source_text_blocks"] == item["assigned_text_blocks"] for item in slide_reports
        ),
        "slides": slide_reports,
        "limitations": [
            "Charts, source diagrams, and source images are not transferred in this experiment.",
            "Text is preserved as blocks but redistributed across the selected card templates.",
            "Font sizes are not reduced; overflow is reported per shape.",
        ],
    }
    report_path.parent.mkdir(parents=True, exist_ok=True)
    report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    return report
