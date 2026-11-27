from __future__ import annotations

import contextlib
import json
import shutil
from pathlib import Path
from typing import Any

from .models import EditResult
from .powerpoint import powerpoint_app


def _read(callable_, fallback=None):
    try:
        return callable_()
    except Exception:
        return fallback


def _shape_signature(shape, include_text: bool = True) -> dict[str, Any]:
    signature = {
        "name": str(shape.Name),
        "type": int(shape.Type),
        "left": float(shape.Left), "top": float(shape.Top),
        "width": float(shape.Width), "height": float(shape.Height),
        "rotation": float(shape.Rotation), "z_order": int(shape.ZOrderPosition),
        "visible": _read(lambda: int(shape.Visible)),
        "fill": {
            "visible": _read(lambda: int(shape.Fill.Visible)),
            "type": _read(lambda: int(shape.Fill.Type)),
            "rgb": _read(lambda: int(shape.Fill.ForeColor.RGB)),
            "theme": _read(lambda: int(shape.Fill.ForeColor.ObjectThemeColor)),
            "transparency": _read(lambda: float(shape.Fill.Transparency)),
        },
        "line": {
            "visible": _read(lambda: int(shape.Line.Visible)),
            "rgb": _read(lambda: int(shape.Line.ForeColor.RGB)),
            "theme": _read(lambda: int(shape.Line.ForeColor.ObjectThemeColor)),
            "weight": _read(lambda: float(shape.Line.Weight)),
            "dash": _read(lambda: int(shape.Line.DashStyle)),
            "begin_arrow": _read(lambda: int(shape.Line.BeginArrowheadStyle)),
            "end_arrow": _read(lambda: int(shape.Line.EndArrowheadStyle)),
        },
    }
    if include_text and _read(lambda: bool(shape.HasTextFrame), False):
        signature["text"] = _read(lambda: str(shape.TextFrame2.TextRange.Text))
    return signature


def _snapshot(slide, target_name: str) -> dict[str, dict[str, Any]]:
    result = {}
    for index in range(1, slide.Shapes.Count + 1):
        shape = slide.Shapes(index)
        result[str(shape.Name)] = _shape_signature(shape, include_text=str(shape.Name) != target_name)
    return result


def _font_key(font) -> tuple:
    fields = ("Name", "Size", "Bold", "Italic", "UnderlineStyle", "BaselineOffset")
    values = [_read(lambda field=field: getattr(font, field)) for field in fields]
    values.extend([
        _read(lambda: font.Fill.ForeColor.RGB),
        _read(lambda: font.Fill.ForeColor.ObjectThemeColor),
    ])
    return tuple(values)


def _capture_style_runs(text_range) -> list[tuple[int, int, tuple]]:
    count = int(text_range.Length)
    if count == 0:
        return []
    runs: list[tuple[int, int, tuple]] = []
    start = 1
    collection = text_range.Runs
    for index in range(1, int(collection.Count) + 1):
        run = collection.Item(index)
        run_length = int(run.Length)
        runs.append((start, run_length, _font_key(run.Font)))
        start += run_length
    return runs


def _apply_font(font, key: tuple) -> None:
    fields = ("Name", "Size", "Bold", "Italic", "UnderlineStyle", "BaselineOffset")
    for field, value in zip(fields, key[:6]):
        if value is not None:
            with contextlib.suppress(Exception):
                setattr(font, field, value)
    if key[6] is not None:
        with contextlib.suppress(Exception):
            font.Fill.ForeColor.RGB = key[6]
    elif key[7] is not None:
        with contextlib.suppress(Exception):
            font.Fill.ForeColor.ObjectThemeColor = key[7]


def _replace_preserving_runs(text_range, new_text: str) -> list[str]:
    runs = _capture_style_runs(text_range)
    old_length = max(int(text_range.Length), 1)
    warnings: list[str] = []
    text_range.Text = new_text
    if not runs or not new_text:
        return warnings
    if len(runs) > 1:
        warnings.append(
            "The source contains multiple character styles; styles were mapped proportionally to the replacement text. "
            "Review the PNG because semantic run boundaries cannot be inferred automatically."
        )
    cursor = 1
    for i, (old_start, old_count, key) in enumerate(runs):
        if i == len(runs) - 1:
            count = len(new_text) - cursor + 1
        else:
            boundary = round((old_start - 1 + old_count) / old_length * len(new_text))
            count = max(0, boundary - cursor + 1)
        if count > 0:
            for position in range(cursor, cursor + count):
                _apply_font(text_range.Characters.Item(position).Font, key)
            cursor += count
    return warnings


def _find_shape(slide, shape_name: str):
    def search(shapes):
        for index in range(1, shapes.Count + 1):
            shape = shapes(index)
            if str(shape.Name) == shape_name:
                return shape
            if int(shape.Type) == 6:  # msoGroup
                found = search(shape.GroupItems)
                if found is not None:
                    return found
        return None

    found = search(slide.Shapes)
    if found is not None:
        return found
    raise ValueError(f"Shape {shape_name!r} was not found on the template slide.")


def edit_template(
    template_file: Path, shape_name: str, new_text: str, output_file: Path,
    preview_file: Path | None = None,
) -> EditResult:
    """Edit a copy using PowerPoint itself, preserving geometry and explicit run formatting."""
    template_file, output_file = template_file.resolve(), output_file.resolve()
    if template_file == output_file:
        raise ValueError("Output must differ from the template; templates are never edited in place.")
    output_file.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(template_file, output_file)
    warnings: list[str] = []
    differences: list[str] = []
    with powerpoint_app() as app:
        presentation = app.Presentations.Open(str(output_file), ReadOnly=False, Untitled=False, WithWindow=False)
        try:
            if presentation.Slides.Count < 1:
                raise ValueError("Template presentation contains no slides.")
            slide = presentation.Slides(1)
            target = _find_shape(slide, shape_name)
            if not _read(lambda: bool(target.HasTextFrame), False):
                raise ValueError(f"Shape {shape_name!r} has no text frame.")
            auto_size = _read(lambda: int(target.TextFrame2.AutoSize), 0)
            if auto_size != 0:
                raise ValueError(
                    f"Shape {shape_name!r} uses PowerPoint AutoSize ({auto_size}). Replacing its text would change "
                    "geometry or font size, so the edit was refused. Mark a fixed-size text shape with AutoSize disabled."
                )
            before = _snapshot(slide, shape_name)
            target_geometry = (
                float(target.Left), float(target.Top), float(target.Width),
                float(target.Height), float(target.Rotation),
            )
            target_range = target.TextFrame2.TextRange
            warnings.extend(_replace_preserving_runs(target_range, new_text))
            # msoAutoSizeShapeToFitText can resize immediately after assigning
            # TextRange.Text. Restore the exact template geometry afterwards.
            target.Left, target.Top, target.Width, target.Height, target.Rotation = target_geometry
            available_height = float(target.Height) - float(target.TextFrame2.MarginTop) - float(target.TextFrame2.MarginBottom)
            available_width = float(target.Width) - float(target.TextFrame2.MarginLeft) - float(target.TextFrame2.MarginRight)
            bound_height = float(target_range.BoundHeight)
            if bound_height > available_height + 0.5:
                warnings.append(
                    f"Text may overflow vertically: bound height {bound_height:.2f} pt exceeds available {available_height:.2f} pt. "
                    "Font size was not changed."
                )
            if not bool(target.TextFrame2.WordWrap) and float(target_range.BoundWidth) > available_width + 0.5:
                warnings.append(
                    f"Text may overflow horizontally: bound width {float(target_range.BoundWidth):.2f} pt exceeds "
                    f"available {available_width:.2f} pt. Font size was not changed."
                )
            after = _snapshot(slide, shape_name)
            for name, signature in before.items():
                if name not in after:
                    differences.append(f"Shape removed: {name}")
                elif signature != after[name]:
                    differences.append(f"Unexpected parameter change in shape: {name}")
            for name in after.keys() - before.keys():
                differences.append(f"Shape added: {name}")
            presentation.Save()
            if preview_file is not None:
                preview_file = preview_file.resolve()
                preview_file.parent.mkdir(parents=True, exist_ok=True)
                slide.Export(str(preview_file), "PNG")
        finally:
            presentation.Close()
    return EditResult(
        output_file=str(output_file),
        preview_file=str(preview_file) if preview_file else None,
        warnings=warnings,
        unchanged_geometry_verified=not differences,
        differences=differences,
    )
