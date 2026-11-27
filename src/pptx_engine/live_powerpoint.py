from __future__ import annotations

import contextlib
import time
from contextlib import contextmanager
from pathlib import Path
from typing import Any, Iterator

from .powerpoint import PowerPointUnavailable
from .presets import get_preset, list_presets, preset_template_path
from .layout_recommender import recommend_layouts_for_slide
from .presentation_audit import audit_presentation_summary


PLACEHOLDER_TYPES = {
    "title": 1,
    "body": 2,
    "center_title": 3,
    "subtitle": 4,
    "vertical_title": 5,
    "vertical_body": 6,
    "object": 7,
    "chart": 8,
    "bitmap": 9,
    "media": 10,
    "org_chart": 11,
    "table": 12,
    "slide_number": 13,
    "header": 14,
    "footer": 15,
    "date": 16,
    "vertical_object": 17,
    "picture": 18,
}

AUTO_SHAPE_TYPES = {
    "rectangle": 1,
    "parallelogram": 2,
    "trapezoid": 3,
    "diamond": 4,
    "rounded_rectangle": 5,
    "octagon": 6,
    "triangle": 7,
    "right_triangle": 8,
    "oval": 9,
    "hexagon": 10,
    "cross": 11,
    "pentagon": 12,
    "cylinder": 13,
    "cube": 14,
    "chevron": 52,
}

ARROWHEAD_STYLES = {
    "none": 1,
    "triangle": 2,
    "open": 3,
    "stealth": 4,
    "diamond": 5,
    "oval": 6,
}

CHART_TYPES = {
    "area": 1,
    "line": 4,
    "pie": 5,
    "column_clustered": 51,
    "bar_clustered": 57,
    "doughnut": -4120,
}

DRAFT_SOURCE_TAG = "PPTX_ENGINE_DRAFT_SOURCE_ID"


TITLE_PLACEHOLDER_TYPES = {1, 3, 5}
SUBTITLE_PLACEHOLDER_TYPES = {4}
CAPTION_PLACEHOLDER_TYPES = {13, 14, 15, 16}


def _read(reader, fallback=None):
    try:
        return reader()
    except Exception:
        return fallback


def _read_retry(reader, fallback=None, attempts: int = 3):
    for attempt in range(attempts):
        try:
            return reader()
        except Exception:
            if attempt + 1 < attempts:
                time.sleep(0.05)
    return fallback


@contextmanager
def active_powerpoint_app() -> Iterator[object]:
    """Attach to the user's running PowerPoint without taking ownership of it."""
    try:
        import pythoncom
        import win32com.client
    except ImportError as exc:
        raise PowerPointUnavailable(
            "pywin32 is required for live PowerPoint automation."
        ) from exc

    pythoncom.CoInitialize()
    try:
        try:
            app = win32com.client.GetActiveObject("PowerPoint.Application")
        except Exception as exc:
            raise PowerPointUnavailable(
                "No running PowerPoint instance was found. Open PowerPoint and a presentation first."
            ) from exc
        yield app
    finally:
        pythoncom.CoUninitialize()


def _presentation_info(presentation, active=None) -> dict[str, Any]:
    return {
        "name": str(presentation.Name),
        "full_name": _read(lambda: str(presentation.FullName)),
        "saved": bool(_read(lambda: presentation.Saved, False)),
        "read_only": bool(_read(lambda: presentation.ReadOnly, False)),
        "slide_count": int(presentation.Slides.Count),
        "is_active": presentation is active or (
            active is not None and _read(lambda: str(presentation.FullName)) == _read(lambda: str(active.FullName))
        ),
    }


def powerpoint_status() -> dict[str, Any]:
    try:
        with active_powerpoint_app() as app:
            active = _read(lambda: app.ActivePresentation)
            return {
                "running": True,
                "version": _read(lambda: str(app.Version)),
                "visible": bool(_read(lambda: app.Visible, False)),
                "presentation_count": int(app.Presentations.Count),
                "active_presentation": str(active.Name) if active is not None else None,
            }
    except PowerPointUnavailable as exc:
        return {"running": False, "error": str(exc)}


def list_presentations() -> list[dict[str, Any]]:
    with active_powerpoint_app() as app:
        active = _read(lambda: app.ActivePresentation)
        return [
            _presentation_info(app.Presentations.Item(index), active)
            for index in range(1, int(app.Presentations.Count) + 1)
        ]


def inspect_preset(preset_id: str) -> dict[str, Any]:
    """Return a complete, immutable copy of one built-in design preset."""
    return get_preset(preset_id)


def import_design_preset(
    preset_id: str,
    checkpoint_file: str | Path,
) -> dict[str, Any]:
    """Import a preset's native PowerPoint design without applying it to existing slides."""
    preset = get_preset(preset_id)
    if preset["kind"] != "powerpoint_design":
        raise ValueError(f"Preset {preset_id!r} does not contain a PowerPoint design.")
    template = preset_template_path(preset_id)
    with active_powerpoint_app() as app:
        presentation = _active_presentation(app)
        checkpoint = _checkpoint_presentation(presentation, Path(checkpoint_file))
        before_count = int(presentation.Designs.Count)
        design = presentation.Designs.Load(str(template))
        design_index = _read(lambda: int(design.Index), before_count + 1)
        if design_index is None:
            design_index = before_count + 1
        imported = presentation.Designs.Item(design_index)
        master = imported.SlideMaster
        return {
            "presentation": str(presentation.Name),
            "preset": preset["id"],
            "template": str(template),
            "checkpoint": str(checkpoint),
            "design_index": int(design_index),
            "design_name": str(imported.Name),
            "master_name": str(master.Name),
            "layouts": [
                _layout_info(master.CustomLayouts.Item(index))
                for index in range(1, int(master.CustomLayouts.Count) + 1)
            ],
            "applied_to_existing_slides": False,
            "next_step": "Use apply_layout with the returned design_index and chosen layout index.",
        }


def recommend_preset_layouts(
    preset_id: str = "cb-dft",
    slide_numbers: list[int] | None = None,
) -> dict[str, Any]:
    """Recommend preset layouts for existing slides without modifying PowerPoint."""
    preset = get_preset(preset_id)
    if preset["kind"] != "powerpoint_design":
        raise ValueError(f"Preset {preset_id!r} does not contain PowerPoint layouts.")
    with active_powerpoint_app() as app:
        presentation = _active_presentation(app)
        if slide_numbers is None:
            selected = list(range(1, int(presentation.Slides.Count) + 1))
        else:
            selected = list(dict.fromkeys(int(number) for number in slide_numbers))
            if not selected:
                raise ValueError("slide_numbers must not be empty.")
        recommendations = []
        for number in selected:
            slide = _active_slide(presentation, number)
            summary = {
                "number": number,
                "name": str(slide.Name),
                "width": float(presentation.PageSetup.SlideWidth),
                "height": float(presentation.PageSetup.SlideHeight),
                "current_layout": _read(lambda: str(slide.CustomLayout.Name)),
                "shapes": [
                    _shape_summary(slide.Shapes.Item(index))
                    for index in range(1, int(slide.Shapes.Count) + 1)
                ],
            }
            recommendations.append({
                "slide_number": number,
                "slide_name": str(slide.Name),
                "current_layout": summary["current_layout"],
                "candidates": recommend_layouts_for_slide(summary, preset["layouts"]),
            })
        return {
            "presentation": str(presentation.Name),
            "preset": preset["id"],
            "read_only": True,
            "recommendations": recommendations,
            "next_step": "Review the candidates, import_design_preset if needed, then call apply_layout explicitly.",
        }


def audit_presentation(
    preset_id: str = "cb-dft",
    slide_numbers: list[int] | None = None,
) -> dict[str, Any]:
    """Audit the active presentation for layout, typography, palette, and overflow issues."""
    preset = get_preset(preset_id)
    with active_powerpoint_app() as app:
        native = _active_presentation(app)
        selected = slide_numbers or list(range(1, int(native.Slides.Count) + 1))
        slides = []
        for number in selected:
            slide = _active_slide(native, int(number))
            shapes = []
            for index in range(1, int(slide.Shapes.Count) + 1):
                shape = slide.Shapes.Item(index)
                summary = _shape_summary(shape)
                if bool(_read(lambda: shape.HasTextFrame, False)):
                    summary["bound_height"] = _read(lambda: float(shape.TextFrame2.TextRange.BoundHeight))
                    summary["frame_height"] = _read(lambda: float(shape.TextFrame2.Height), float(shape.Height))
                    summary["text_overflow"] = bool(
                        str(summary.get("text") or "").strip()
                        and
                        summary["bound_height"] is not None
                        and summary["frame_height"] is not None
                        and summary["bound_height"] > summary["frame_height"] + 1.0
                    )
                shapes.append(summary)
            slides.append({
                "number": int(number),
                "name": str(slide.Name),
                "layout": _read(lambda: str(slide.CustomLayout.Name)),
                "shapes": shapes,
            })
        return audit_presentation_summary({
            "name": str(native.Name),
            "width": float(native.PageSetup.SlideWidth),
            "height": float(native.PageSetup.SlideHeight),
            "slides": slides,
        }, preset)


def fit_slide_text_frames(
    targets: list[dict[str, Any]],
    checkpoint_file: str | Path,
    padding_pt: float = 0.5,
) -> dict[str, Any]:
    """Increase selected text-frame heights to their rendered text height without changing text or width."""
    if not targets:
        raise ValueError("targets must contain at least one slide_number/shape_name pair.")
    if padding_pt < 0:
        raise ValueError("padding_pt must be non-negative.")
    with active_powerpoint_app() as app:
        presentation = _active_presentation(app)
        resolved = []
        seen: set[tuple[int, str]] = set()
        for target in targets:
            try:
                slide_number = int(target["slide_number"])
                shape_name = str(target["shape_name"])
            except (KeyError, TypeError, ValueError) as exc:
                raise ValueError("Each target requires slide_number and shape_name.") from exc
            key = (slide_number, shape_name.casefold())
            if key in seen:
                raise ValueError(f"Duplicate target: slide {slide_number}, shape {shape_name!r}.")
            seen.add(key)
            slide = _active_slide(presentation, slide_number)
            shape = slide.Shapes.Item(shape_name)
            if not bool(_read(lambda: shape.HasTextFrame, False)):
                raise ValueError(f"Shape {shape_name!r} on slide {slide_number} has no text frame.")
            text = str(shape.TextFrame2.TextRange.Text)
            if not text.strip():
                raise ValueError(f"Shape {shape_name!r} on slide {slide_number} has no visible text.")
            bound_height = float(shape.TextFrame2.TextRange.BoundHeight)
            current_height = float(shape.Height)
            requested_height = max(current_height, bound_height + float(padding_pt))
            if float(shape.Top) + requested_height > float(presentation.PageSetup.SlideHeight) + 0.01:
                raise ValueError(f"Fitted shape {shape_name!r} on slide {slide_number} would exceed slide bounds.")
            resolved.append((slide_number, shape_name, shape, bound_height, current_height, requested_height))

        checkpoint = _checkpoint_presentation(presentation, Path(checkpoint_file))
        changes = []
        for slide_number, shape_name, shape, bound_height, before_height, after_height in resolved:
            shape.Height = after_height
            changes.append({
                "slide_number": slide_number,
                "shape_name": shape_name,
                "bound_height": bound_height,
                "before_height": before_height,
                "after_height": float(shape.Height),
                "top": float(shape.Top),
                "bottom": float(shape.Top) + float(shape.Height),
            })
        return {
            "presentation": str(presentation.Name),
            "checkpoint": str(checkpoint),
            "padding_pt": float(padding_pt),
            "changed_count": len(changes),
            "changes": changes,
        }


def update_slide_shape_geometry(
    slide_number: int,
    shape_name: str,
    checkpoint_file: str | Path,
    *,
    left: float | None = None,
    top: float | None = None,
    width: float | None = None,
    height: float | None = None,
) -> dict[str, Any]:
    """Update one slide shape's geometry after checkpointing, preserving its content and style."""
    if all(value is None for value in (left, top, width, height)):
        raise ValueError("Provide at least one geometry value.")
    with active_powerpoint_app() as app:
        presentation = _active_presentation(app)
        slide = _active_slide(presentation, slide_number)
        shape = slide.Shapes.Item(shape_name)
        target_left = float(shape.Left) if left is None else float(left)
        target_top = float(shape.Top) if top is None else float(top)
        target_width = float(shape.Width) if width is None else float(width)
        target_height = float(shape.Height) if height is None else float(height)
        _validate_box(presentation, target_left, target_top, target_width, target_height)
        before = _shape_summary(shape)
        checkpoint = _checkpoint_presentation(presentation, Path(checkpoint_file))
        shape.Left = target_left
        shape.Top = target_top
        shape.Width = target_width
        shape.Height = target_height
        return {
            "presentation": str(presentation.Name),
            "slide_number": slide_number,
            "shape_name": shape_name,
            "checkpoint": str(checkpoint),
            "before": before,
            "after": _shape_summary(shape),
        }


def start_slide_rebuild(
    source_slide_number: int,
    design_index: int,
    layout_index: int,
    checkpoint_file: str | Path,
) -> dict[str, Any]:
    """Create an empty adjacent draft slide while leaving the source slide untouched."""
    with active_powerpoint_app() as app:
        presentation = _active_presentation(app)
        source = _active_slide(presentation, source_slide_number)
        design = _design(presentation, design_index)
        if not 1 <= layout_index <= int(design.SlideMaster.CustomLayouts.Count):
            raise ValueError(f"Layout {layout_index} does not exist in design {design_index}.")
        layout = design.SlideMaster.CustomLayouts.Item(layout_index)
        source_id = int(source.SlideID)
        checkpoint = _checkpoint_presentation(presentation, Path(checkpoint_file))
        draft = presentation.Slides.AddSlide(source_slide_number + 1, layout)
        draft.Tags.Add(DRAFT_SOURCE_TAG, str(source_id))
        return {
            "presentation": str(presentation.Name),
            "checkpoint": str(checkpoint),
            "source_slide_number": source_slide_number,
            "source_slide_id": source_id,
            "source_unchanged": True,
            "draft_slide_number": int(draft.SlideIndex),
            "draft_slide_id": int(draft.SlideID),
            "layout": _layout_info(layout),
            "next_step": "Rebuild content on the draft, render source and draft, then ask the user for approval.",
        }


def approve_slide_rebuild(
    source_slide_number: int,
    draft_slide_number: int,
    checkpoint_file: str | Path,
    *,
    user_approved: bool = False,
) -> dict[str, Any]:
    """Delete a source slide only after approval and validation of its linked draft."""
    if not user_approved:
        raise ValueError("user_approved must be true after the user explicitly approves the rendered draft.")
    with active_powerpoint_app() as app:
        presentation = _active_presentation(app)
        source = _active_slide(presentation, source_slide_number)
        draft = _active_slide(presentation, draft_slide_number)
        source_id = int(source.SlideID)
        linked_source_id = str(_read(lambda: draft.Tags.Item(DRAFT_SOURCE_TAG), ""))
        if linked_source_id != str(source_id):
            raise ValueError("The draft is not linked to the specified source slide; refusing deletion.")
        draft_id = int(draft.SlideID)
        checkpoint = _checkpoint_presentation(presentation, Path(checkpoint_file))
        source.Delete()
        new_index = next(
            index for index in range(1, int(presentation.Slides.Count) + 1)
            if int(presentation.Slides.Item(index).SlideID) == draft_id
        )
        return {
            "presentation": str(presentation.Name),
            "checkpoint": str(checkpoint),
            "deleted_source_slide_id": source_id,
            "approved_draft_slide_id": draft_id,
            "approved_slide_number": new_index,
        }


def _typography_role(shape) -> str:
    placeholder_type = _read(lambda: int(shape.PlaceholderFormat.Type)) if int(shape.Type) == 14 else None
    if placeholder_type in TITLE_PLACEHOLDER_TYPES:
        return "title"
    if placeholder_type in SUBTITLE_PLACEHOLDER_TYPES:
        return "subtitle"
    if placeholder_type in CAPTION_PLACEHOLDER_TYPES:
        return "caption"
    name = str(shape.Name).casefold()
    if any(token in name for token in ("title", "heading", "заголов")):
        return "title"
    if any(token in name for token in ("subtitle", "подзаголов")):
        return "subtitle"
    if any(token in name for token in ("caption", "footer", "footnote", "подпис", "сноск")):
        return "caption"
    return "body"


def _set_text_range_typography(text_range, role: dict[str, Any], change_font_size: bool) -> None:
    font = text_range.Font
    font.Name = role["font_name"]
    font.NameComplexScript = role["font_name"]
    if change_font_size:
        font.Size = float(role["size_pt"])
    font.Bold = -1 if role["bold"] else 0
    font.Italic = -1 if role["italic"] else 0


def _apply_preset_to_shapes(shapes, roles: dict[str, dict[str, Any]], change_font_size: bool) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    changed: list[dict[str, Any]] = []
    skipped: list[dict[str, Any]] = []
    for index in range(1, int(shapes.Count) + 1):
        shape = shapes.Item(index)
        shape_name = str(shape.Name)
        if bool(_read(lambda: shape.HasTable, False)):
            table = shape.Table
            for row in range(1, int(table.Rows.Count) + 1):
                role_name = "table_header" if row == 1 else "table_body"
                for column in range(1, int(table.Columns.Count) + 1):
                    cell_range = table.Cell(row, column).Shape.TextFrame2.TextRange
                    _set_text_range_typography(cell_range, roles[role_name], change_font_size)
            changed.append({"shape": shape_name, "role": "table", "cells": int(table.Rows.Count) * int(table.Columns.Count)})
            continue
        if not bool(_read(lambda: shape.HasTextFrame, False)):
            skipped.append({"shape": shape_name, "reason": "no text frame"})
            continue
        role_name = _typography_role(shape)
        _set_text_range_typography(shape.TextFrame2.TextRange, roles[role_name], change_font_size)
        changed.append({"shape": shape_name, "role": role_name})
    return changed, skipped


def apply_typography_preset(
    preset_id: str,
    checkpoint_path: str | Path,
    *,
    scope: str = "presentation",
    slide_number: int | None = None,
    include_masters: bool = True,
    change_font_size: bool = False,
) -> dict[str, Any]:
    """Apply a typography preset without changing text, geometry, colors, or paragraph layout."""
    preset = get_preset(preset_id)
    if preset["kind"] != "typography":
        raise ValueError(f"Preset {preset_id!r} is not a typography preset.")
    normalized_scope = scope.strip().casefold()
    if normalized_scope not in {"slide", "presentation"}:
        raise ValueError("scope must be 'slide' or 'presentation'.")
    if normalized_scope == "slide" and slide_number is None:
        raise ValueError("slide_number is required when scope='slide'.")

    with active_powerpoint_app() as app:
        presentation = _active_presentation(app)
        checkpoint = _checkpoint_presentation(presentation, Path(checkpoint_path))
        targets = []
        if normalized_scope == "slide":
            targets.append((f"slide:{slide_number}", _active_slide(presentation, int(slide_number)).Shapes))
        else:
            for index in range(1, int(presentation.Slides.Count) + 1):
                targets.append((f"slide:{index}", presentation.Slides.Item(index).Shapes))
            if include_masters:
                for design_index in range(1, int(presentation.Designs.Count) + 1):
                    master = presentation.Designs.Item(design_index).SlideMaster
                    targets.append((f"master:{design_index}", master.Shapes))
                    for layout_index in range(1, int(master.CustomLayouts.Count) + 1):
                        targets.append((f"layout:{design_index}:{layout_index}", master.CustomLayouts.Item(layout_index).Shapes))

        changes: list[dict[str, Any]] = []
        skips: list[dict[str, Any]] = []
        for target_name, shapes in targets:
            changed, skipped = _apply_preset_to_shapes(shapes, preset["roles"], change_font_size)
            changes.extend({"target": target_name, **item} for item in changed)
            skips.extend({"target": target_name, **item} for item in skipped)
        return {
            "presentation": str(presentation.Name),
            "preset": preset["id"],
            "scope": normalized_scope,
            "checkpoint": str(checkpoint),
            "change_font_size": change_font_size,
            "changed_count": len(changes),
            "skipped_count": len(skips),
            "changes": changes,
            "skipped": skips,
        }


def _active_presentation(app):
    presentation = _read(lambda: app.ActivePresentation)
    if presentation is None:
        raise ValueError("PowerPoint has no active presentation.")
    return presentation


def _shape_summary(shape) -> dict[str, Any]:
    has_text = bool(_read(lambda: shape.HasTextFrame, False))
    text = _read(lambda: str(shape.TextFrame2.TextRange.Text)) if has_text else None
    shape_type = int(shape.Type)
    placeholder = None
    if shape_type == 14:  # msoPlaceholder
        placeholder = {
            "type": _read(lambda: int(shape.PlaceholderFormat.Type)),
            "contained_type": _read(lambda: int(shape.PlaceholderFormat.ContainedType)),
            "index": _read(lambda: int(shape.PlaceholderFormat.Index)),
        }
    font = None
    if has_text:
        font = {
            "name": _read(lambda: str(shape.TextFrame2.TextRange.Font.Name)),
            "size_pt": _read(lambda: float(shape.TextFrame2.TextRange.Font.Size)),
            "bold": _read(lambda: int(shape.TextFrame2.TextRange.Font.Bold)),
            "italic": _read(lambda: int(shape.TextFrame2.TextRange.Font.Italic)),
            "rgb": _rgb_hex(_read(lambda: int(shape.TextFrame2.TextRange.Font.Fill.ForeColor.RGB))),
            "theme_color": _read(lambda: int(shape.TextFrame2.TextRange.Font.Fill.ForeColor.ObjectThemeColor)),
        }
    table = None
    if bool(_read(lambda: shape.HasTable, False)):
        native_table = shape.Table
        row_count = int(native_table.Rows.Count)
        column_count = int(native_table.Columns.Count)
        table = {
            "rows": row_count,
            "columns": column_count,
            "data": [
                [
                    str(native_table.Cell(row, column).Shape.TextFrame2.TextRange.Text)
                    for column in range(1, column_count + 1)
                ]
                for row in range(1, row_count + 1)
            ],
        }
    chart = None
    if bool(_read(lambda: shape.HasChart, False)):
        native_chart = shape.Chart
        series_items = []
        series_collection = native_chart.SeriesCollection()
        for series_index in range(1, int(series_collection.Count) + 1):
            series = series_collection.Item(series_index)
            series_items.append({
                "name": _read_retry(lambda: str(series.Name)),
                "categories": _com_sequence(_read_retry(lambda: series.XValues)),
                "values": _com_sequence(_read_retry(lambda: series.Values)),
            })
        chart_type = _read(lambda: int(native_chart.ChartType))
        chart = {
            "type": next((name for name, code in CHART_TYPES.items() if code == chart_type), str(chart_type)),
            "type_code": chart_type,
            "title": _read(lambda: str(native_chart.ChartTitle.Text)) if bool(_read(lambda: native_chart.HasTitle, False)) else None,
            "has_legend": bool(_read(lambda: native_chart.HasLegend, False)),
            "series": series_items,
        }
    return {
        "name": str(shape.Name),
        "type": shape_type,
        "left": float(shape.Left),
        "top": float(shape.Top),
        "width": float(shape.Width),
        "height": float(shape.Height),
        "rotation": float(shape.Rotation),
        "z_order": int(shape.ZOrderPosition),
        "has_text": has_text,
        "text": text,
        "placeholder": placeholder,
        "fill": {
            "visible": _read(lambda: int(shape.Fill.Visible)),
            "type": _read(lambda: int(shape.Fill.Type)),
            "rgb": _rgb_hex(_read(lambda: int(shape.Fill.ForeColor.RGB))),
            "theme_color": _read(lambda: int(shape.Fill.ForeColor.ObjectThemeColor)),
            "transparency": _read(lambda: float(shape.Fill.Transparency)),
        },
        "line": {
            "visible": _read(lambda: int(shape.Line.Visible)),
            "rgb": _rgb_hex(_read(lambda: int(shape.Line.ForeColor.RGB))),
            "theme_color": _read(lambda: int(shape.Line.ForeColor.ObjectThemeColor)),
            "weight_pt": _style_float(_read(lambda: float(shape.Line.Weight))),
        },
        "font": font,
        "table": table,
        "chart": chart,
    }


def _com_sequence(value) -> list[Any]:
    if value is None:
        return []
    if isinstance(value, (str, int, float, bool)):
        return [value]
    try:
        return list(value)
    except TypeError:
        return [value]


def _rgb_hex(value: int | None) -> str | None:
    if value is None or value < 0:
        return None
    red = value & 0xFF
    green = (value >> 8) & 0xFF
    blue = (value >> 16) & 0xFF
    return f"#{red:02X}{green:02X}{blue:02X}"


def _style_float(value: float | None) -> float | None:
    """Normalize Office's INT_MIN mixed/not-applicable sentinel."""
    if value is None or value <= -2_000_000_000:
        return None
    return value


def _rgb_int(value: str) -> int:
    normalized = value.strip().lstrip("#")
    if len(normalized) != 6:
        raise ValueError(f"RGB color must use #RRGGBB format, got {value!r}.")
    try:
        red, green, blue = (int(normalized[index:index + 2], 16) for index in (0, 2, 4))
    except ValueError as exc:
        raise ValueError(f"RGB color must use #RRGGBB format, got {value!r}.") from exc
    return red | (green << 8) | (blue << 16)


def inspect_slide(slide_number: int | None = None) -> dict[str, Any]:
    with active_powerpoint_app() as app:
        presentation = _active_presentation(app)
        if slide_number is None:
            slide_number = _read(lambda: int(app.ActiveWindow.View.Slide.SlideIndex))
        if slide_number is None:
            raise ValueError("No slide is active. Pass slide_number explicitly.")
        if slide_number < 1 or slide_number > int(presentation.Slides.Count):
            raise ValueError(f"Slide {slide_number} does not exist.")
        slide = presentation.Slides.Item(slide_number)
        return {
            "presentation": str(presentation.Name),
            "number": slide_number,
            "name": str(slide.Name),
            "layout": _read(lambda: str(slide.CustomLayout.Name)),
            "master": _read(lambda: str(slide.Master.Name)),
            "shape_count": int(slide.Shapes.Count),
            "shapes": [
                _shape_summary(slide.Shapes.Item(index))
                for index in range(1, int(slide.Shapes.Count) + 1)
            ],
        }


def list_masters() -> list[dict[str, Any]]:
    with active_powerpoint_app() as app:
        presentation = _active_presentation(app)
        result: list[dict[str, Any]] = []
        for design_index in range(1, int(presentation.Designs.Count) + 1):
            design = presentation.Designs.Item(design_index)
            master = design.SlideMaster
            layouts = [
                {
                    "index": layout_index,
                    "name": str(master.CustomLayouts.Item(layout_index).Name),
                    "shape_count": int(master.CustomLayouts.Item(layout_index).Shapes.Count),
                }
                for layout_index in range(1, int(master.CustomLayouts.Count) + 1)
            ]
            result.append({
                "design_index": design_index,
                "design_name": str(design.Name),
                "master_name": str(master.Name),
                "shape_count": int(master.Shapes.Count),
                "layouts": layouts,
            })
        return result


def _master_target(presentation, design_index: int, layout_index: int | None = None):
    if not 1 <= design_index <= int(presentation.Designs.Count):
        raise ValueError(f"Design {design_index} does not exist.")
    master = presentation.Designs.Item(design_index).SlideMaster
    if layout_index is None:
        return master, "master"
    if not 1 <= layout_index <= int(master.CustomLayouts.Count):
        raise ValueError(f"Layout {layout_index} does not exist in design {design_index}.")
    return master.CustomLayouts.Item(layout_index), "layout"


def _layout_info(layout) -> dict[str, Any]:
    return {
        "index": int(layout.Index),
        "name": str(layout.Name),
        "matching_name": _read(lambda: str(layout.MatchingName)),
        "shape_count": int(layout.Shapes.Count),
    }


def _design(presentation, design_index: int):
    if not 1 <= design_index <= int(presentation.Designs.Count):
        raise ValueError(f"Design {design_index} does not exist.")
    return presentation.Designs.Item(design_index)


def _find_presentation(app, identifier: str):
    normalized = identifier.casefold()
    matches = []
    for index in range(1, int(app.Presentations.Count) + 1):
        presentation = app.Presentations.Item(index)
        names = {str(presentation.Name).casefold()}
        full_name = _read(lambda: str(presentation.FullName))
        if full_name:
            names.add(full_name.casefold())
        if normalized in names:
            matches.append(presentation)
    if not matches:
        raise ValueError(f"Open presentation {identifier!r} was not found.")
    if len(matches) > 1:
        raise ValueError(f"Presentation name {identifier!r} is ambiguous; pass its full path.")
    return matches[0]


def _placeholder_type(value: str) -> int:
    normalized = value.strip().lower().replace("-", "_").replace(" ", "_")
    if normalized not in PLACEHOLDER_TYPES:
        allowed = ", ".join(PLACEHOLDER_TYPES)
        raise ValueError(f"Unknown placeholder type {value!r}. Allowed values: {allowed}.")
    return PLACEHOLDER_TYPES[normalized]


def _active_slide(presentation, slide_number: int):
    if not 1 <= slide_number <= int(presentation.Slides.Count):
        raise ValueError(f"Slide {slide_number} does not exist.")
    return presentation.Slides.Item(slide_number)


def _validate_box(presentation, left: float, top: float, width: float, height: float) -> None:
    if left < 0 or top < 0:
        raise ValueError("left and top must be non-negative.")
    if width <= 0 or height <= 0:
        raise ValueError("width and height must be greater than zero.")
    slide_width = float(presentation.PageSetup.SlideWidth)
    slide_height = float(presentation.PageSetup.SlideHeight)
    if left + width > slide_width or top + height > slide_height:
        raise ValueError(f"Object exceeds slide bounds {slide_width:.2f} x {slide_height:.2f} pt.")


def _apply_basic_shape_style(
    shape,
    *,
    fill_rgb: str | None = None,
    fill_transparency: float | None = None,
    line_rgb: str | None = None,
    line_weight_pt: float | None = None,
    font_name: str | None = None,
    font_size_pt: float | None = None,
    font_bold: bool | None = None,
    font_rgb: str | None = None,
) -> None:
    if fill_transparency is not None and not 0 <= fill_transparency <= 1:
        raise ValueError("fill_transparency must be between 0 and 1.")
    if line_weight_pt is not None and line_weight_pt <= 0:
        raise ValueError("line_weight_pt must be greater than zero.")
    if font_size_pt is not None and font_size_pt <= 0:
        raise ValueError("font_size_pt must be greater than zero.")
    if fill_rgb is not None:
        shape.Fill.Solid()
        shape.Fill.Visible = -1
        shape.Fill.ForeColor.RGB = _rgb_int(fill_rgb)
    if fill_transparency is not None:
        shape.Fill.Transparency = float(fill_transparency)
    if line_rgb is not None:
        shape.Line.Visible = -1
        shape.Line.ForeColor.RGB = _rgb_int(line_rgb)
    if line_weight_pt is not None:
        shape.Line.Weight = float(line_weight_pt)
    font_values = (font_name, font_size_pt, font_bold, font_rgb)
    if any(value is not None for value in font_values):
        if not bool(_read(lambda: shape.HasTextFrame, False)):
            raise ValueError(f"Shape {shape.Name!r} has no text frame for font styling.")
        font = shape.TextFrame2.TextRange.Font
        if font_name is not None:
            font.Name = font_name
        if font_size_pt is not None:
            font.Size = float(font_size_pt)
        if font_bold is not None:
            font.Bold = -1 if font_bold else 0
        if font_rgb is not None:
            font.Fill.ForeColor.RGB = _rgb_int(font_rgb)


def inspect_master(design_index: int, layout_index: int | None = None) -> dict[str, Any]:
    """Inspect a slide master, or one of its custom layouts, using PowerPoint's object model."""
    with active_powerpoint_app() as app:
        presentation = _active_presentation(app)
        target, scope = _master_target(presentation, design_index, layout_index)
        return {
            "presentation": str(presentation.Name),
            "scope": scope,
            "design_index": design_index,
            "layout_index": layout_index,
            "name": str(target.Name),
            "shape_count": int(target.Shapes.Count),
            "shapes": [
                _shape_summary(target.Shapes.Item(index))
                for index in range(1, int(target.Shapes.Count) + 1)
            ],
        }


def apply_layout(slide_number: int, design_index: int, layout_index: int) -> dict[str, Any]:
    with active_powerpoint_app() as app:
        presentation = _active_presentation(app)
        if not 1 <= slide_number <= int(presentation.Slides.Count):
            raise ValueError(f"Slide {slide_number} does not exist.")
        if not 1 <= design_index <= int(presentation.Designs.Count):
            raise ValueError(f"Design {design_index} does not exist.")
        design = presentation.Designs.Item(design_index)
        if not 1 <= layout_index <= int(design.SlideMaster.CustomLayouts.Count):
            raise ValueError(f"Layout {layout_index} does not exist in design {design_index}.")
        slide = presentation.Slides.Item(slide_number)
        before = _read(lambda: str(slide.CustomLayout.Name))
        layout = design.SlideMaster.CustomLayouts.Item(layout_index)
        slide.CustomLayout = layout
        return {
            "presentation": str(presentation.Name),
            "slide_number": slide_number,
            "previous_layout": before,
            "layout": str(layout.Name),
            "saved": bool(_read(lambda: presentation.Saved, False)),
        }


def replace_text(slide_number: int, shape_name: str, text: str) -> dict[str, Any]:
    with active_powerpoint_app() as app:
        presentation = _active_presentation(app)
        slide = presentation.Slides.Item(slide_number)
        shape = slide.Shapes.Item(shape_name)
        if not bool(_read(lambda: shape.HasTextFrame, False)):
            raise ValueError(f"Shape {shape_name!r} has no text frame.")
        frame = shape.TextFrame2
        before = str(frame.TextRange.Text)
        geometry = (float(shape.Left), float(shape.Top), float(shape.Width), float(shape.Height), float(shape.Rotation))
        frame.TextRange.Text = text
        shape.Left, shape.Top, shape.Width, shape.Height, shape.Rotation = geometry
        available_height = float(shape.Height) - float(frame.MarginTop) - float(frame.MarginBottom)
        overflow = float(frame.TextRange.BoundHeight) > available_height + 0.5
        return {
            "presentation": str(presentation.Name),
            "slide_number": slide_number,
            "shape_name": shape_name,
            "previous_text": before,
            "text": text,
            "vertical_overflow": overflow,
            "geometry_restored": True,
        }


def render_slide(slide_number: int, output_file: Path) -> dict[str, Any]:
    output_file = output_file.resolve()
    if output_file.suffix.lower() != ".png":
        raise ValueError("Slide preview output must use the .png extension.")
    output_file.parent.mkdir(parents=True, exist_ok=True)
    with active_powerpoint_app() as app:
        presentation = _active_presentation(app)
        presentation.Slides.Item(slide_number).Export(str(output_file), "PNG")
        return {"presentation": str(presentation.Name), "slide_number": slide_number, "output_file": str(output_file)}


def _checkpoint_presentation(presentation, output_file: Path, overwrite: bool = False) -> Path:
    output_file = output_file.resolve()
    if output_file.suffix.lower() != ".pptx":
        raise ValueError("Checkpoint output must use the .pptx extension.")
    if output_file.exists() and not overwrite:
        raise FileExistsError(f"Checkpoint already exists: {output_file}")
    source_name = _read(lambda: str(presentation.FullName))
    if source_name:
        with contextlib.suppress(OSError):
            if Path(source_name).resolve() == output_file:
                raise ValueError("Checkpoint must differ from the active presentation.")
    output_file.parent.mkdir(parents=True, exist_ok=True)
    presentation.SaveCopyAs(str(output_file))
    return output_file


def update_master_shape(
    design_index: int,
    shape_name: str,
    checkpoint_file: Path,
    layout_index: int | None = None,
    text: str | None = None,
    left: float | None = None,
    top: float | None = None,
    width: float | None = None,
    height: float | None = None,
    rotation: float | None = None,
) -> dict[str, Any]:
    """Update text or geometry on a master/layout shape after creating a checkpoint."""
    updates = {
        "text": text,
        "left": left,
        "top": top,
        "width": width,
        "height": height,
        "rotation": rotation,
    }
    if not any(value is not None for value in updates.values()):
        raise ValueError("At least one text or geometry value must be provided.")
    if width is not None and width <= 0:
        raise ValueError("width must be greater than zero.")
    if height is not None and height <= 0:
        raise ValueError("height must be greater than zero.")

    with active_powerpoint_app() as app:
        presentation = _active_presentation(app)
        target, scope = _master_target(presentation, design_index, layout_index)
        shape = target.Shapes.Item(shape_name)
        before = _shape_summary(shape)
        checkpoint = _checkpoint_presentation(presentation, checkpoint_file)

        if text is not None:
            if not bool(_read(lambda: shape.HasTextFrame, False)):
                raise ValueError(f"Shape {shape_name!r} has no text frame.")
            shape.TextFrame2.TextRange.Text = text
        geometry = {
            "Left": left,
            "Top": top,
            "Width": width,
            "Height": height,
            "Rotation": rotation,
        }
        for attribute, value in geometry.items():
            if value is not None:
                setattr(shape, attribute, float(value))

        return {
            "presentation": str(presentation.Name),
            "scope": scope,
            "design_index": design_index,
            "layout_index": layout_index,
            "target_name": str(target.Name),
            "checkpoint": str(checkpoint),
            "before": before,
            "after": _shape_summary(shape),
            "saved": bool(_read(lambda: presentation.Saved, False)),
        }


def update_master_shape_style(
    design_index: int,
    shape_name: str,
    checkpoint_file: Path,
    layout_index: int | None = None,
    fill_rgb: str | None = None,
    fill_theme_color: int | None = None,
    fill_transparency: float | None = None,
    fill_visible: bool | None = None,
    line_rgb: str | None = None,
    line_theme_color: int | None = None,
    line_weight_pt: float | None = None,
    line_visible: bool | None = None,
    font_name: str | None = None,
    font_size_pt: float | None = None,
    font_bold: bool | None = None,
    font_italic: bool | None = None,
    font_rgb: str | None = None,
    font_theme_color: int | None = None,
) -> dict[str, Any]:
    """Set native PowerPoint styling on a master/layout shape after checkpointing."""
    updates = {
        "fill_rgb": fill_rgb,
        "fill_theme_color": fill_theme_color,
        "fill_transparency": fill_transparency,
        "fill_visible": fill_visible,
        "line_rgb": line_rgb,
        "line_theme_color": line_theme_color,
        "line_weight_pt": line_weight_pt,
        "line_visible": line_visible,
        "font_name": font_name,
        "font_size_pt": font_size_pt,
        "font_bold": font_bold,
        "font_italic": font_italic,
        "font_rgb": font_rgb,
        "font_theme_color": font_theme_color,
    }
    if not any(value is not None for value in updates.values()):
        raise ValueError("At least one style value must be provided.")
    if fill_transparency is not None and not 0 <= fill_transparency <= 1:
        raise ValueError("fill_transparency must be between 0 and 1.")
    if line_weight_pt is not None and line_weight_pt <= 0:
        raise ValueError("line_weight_pt must be greater than zero.")
    if font_size_pt is not None and font_size_pt <= 0:
        raise ValueError("font_size_pt must be greater than zero.")
    for rgb_name, rgb_value, theme_name, theme_value in (
        ("fill_rgb", fill_rgb, "fill_theme_color", fill_theme_color),
        ("line_rgb", line_rgb, "line_theme_color", line_theme_color),
        ("font_rgb", font_rgb, "font_theme_color", font_theme_color),
    ):
        if rgb_value is not None and theme_value is not None:
            raise ValueError(f"Provide either {rgb_name} or {theme_name}, not both.")

    colors = {
        "fill_rgb": _rgb_int(fill_rgb) if fill_rgb is not None else None,
        "line_rgb": _rgb_int(line_rgb) if line_rgb is not None else None,
        "font_rgb": _rgb_int(font_rgb) if font_rgb is not None else None,
    }
    with active_powerpoint_app() as app:
        presentation = _active_presentation(app)
        target, scope = _master_target(presentation, design_index, layout_index)
        shape = target.Shapes.Item(shape_name)
        before = _shape_summary(shape)
        checkpoint = _checkpoint_presentation(presentation, checkpoint_file)

        if fill_visible is not None:
            shape.Fill.Visible = -1 if fill_visible else 0
        if fill_rgb is not None:
            shape.Fill.Solid()
            shape.Fill.ForeColor.RGB = colors["fill_rgb"]
        if fill_theme_color is not None:
            shape.Fill.Solid()
            shape.Fill.ForeColor.ObjectThemeColor = int(fill_theme_color)
        if fill_transparency is not None:
            shape.Fill.Transparency = float(fill_transparency)
        if line_visible is not None:
            shape.Line.Visible = -1 if line_visible else 0
        if line_rgb is not None:
            shape.Line.ForeColor.RGB = colors["line_rgb"]
        if line_theme_color is not None:
            shape.Line.ForeColor.ObjectThemeColor = int(line_theme_color)
        if line_weight_pt is not None:
            shape.Line.Weight = float(line_weight_pt)

        font_updates = (font_name, font_size_pt, font_bold, font_italic, font_rgb, font_theme_color)
        if any(value is not None for value in font_updates):
            if not bool(_read(lambda: shape.HasTextFrame, False)):
                raise ValueError(f"Shape {shape_name!r} has no text frame for font styling.")
            font = shape.TextFrame2.TextRange.Font
            if font_name is not None:
                font.Name = font_name
            if font_size_pt is not None:
                font.Size = float(font_size_pt)
            if font_bold is not None:
                font.Bold = -1 if font_bold else 0
            if font_italic is not None:
                font.Italic = -1 if font_italic else 0
            if font_rgb is not None:
                font.Fill.ForeColor.RGB = colors["font_rgb"]
            if font_theme_color is not None:
                font.Fill.ForeColor.ObjectThemeColor = int(font_theme_color)

        return {
            "presentation": str(presentation.Name),
            "scope": scope,
            "design_index": design_index,
            "layout_index": layout_index,
            "target_name": str(target.Name),
            "checkpoint": str(checkpoint),
            "before": before,
            "after": _shape_summary(shape),
            "saved": bool(_read(lambda: presentation.Saved, False)),
        }


def create_custom_layout(
    design_index: int,
    name: str,
    checkpoint_file: Path,
    insert_index: int | None = None,
    clear_shapes: bool = False,
) -> dict[str, Any]:
    """Create an empty native Custom Layout in the active presentation."""
    if not name.strip():
        raise ValueError("Layout name must not be empty.")
    with active_powerpoint_app() as app:
        presentation = _active_presentation(app)
        design = _design(presentation, design_index)
        layouts = design.SlideMaster.CustomLayouts
        index = int(layouts.Count) + 1 if insert_index is None else insert_index
        if not 1 <= index <= int(layouts.Count) + 1:
            raise ValueError(f"insert_index must be between 1 and {int(layouts.Count) + 1}.")
        checkpoint = _checkpoint_presentation(presentation, checkpoint_file)
        layout = layouts.Add(index)
        layout.Name = name.strip()
        if clear_shapes:
            for shape_index in range(int(layout.Shapes.Count), 0, -1):
                layout.Shapes.Item(shape_index).Delete()
        return {
            "presentation": str(presentation.Name),
            "design_index": design_index,
            "checkpoint": str(checkpoint),
            "layout": _layout_info(layout),
        }


def duplicate_custom_layout(
    design_index: int,
    layout_index: int,
    new_name: str,
    checkpoint_file: Path,
) -> dict[str, Any]:
    """Duplicate a Custom Layout using PowerPoint's native Duplicate method."""
    if not new_name.strip():
        raise ValueError("Layout name must not be empty.")
    with active_powerpoint_app() as app:
        presentation = _active_presentation(app)
        source, _ = _master_target(presentation, design_index, layout_index)
        checkpoint = _checkpoint_presentation(presentation, checkpoint_file)
        duplicate = source.Duplicate()
        duplicate.Name = new_name.strip()
        return {
            "presentation": str(presentation.Name),
            "design_index": design_index,
            "source": _layout_info(source),
            "checkpoint": str(checkpoint),
            "layout": _layout_info(duplicate),
        }


def rename_custom_layout(
    design_index: int,
    layout_index: int,
    new_name: str,
    checkpoint_file: Path,
) -> dict[str, Any]:
    if not new_name.strip():
        raise ValueError("Layout name must not be empty.")
    with active_powerpoint_app() as app:
        presentation = _active_presentation(app)
        layout, _ = _master_target(presentation, design_index, layout_index)
        before = _layout_info(layout)
        checkpoint = _checkpoint_presentation(presentation, checkpoint_file)
        layout.Name = new_name.strip()
        return {
            "presentation": str(presentation.Name),
            "design_index": design_index,
            "checkpoint": str(checkpoint),
            "before": before,
            "after": _layout_info(layout),
        }


def _slides_using_layout(presentation, design, layout) -> list[int]:
    used_by: list[int] = []
    for slide_index in range(1, int(presentation.Slides.Count) + 1):
        slide = presentation.Slides.Item(slide_index)
        same_design = _read(lambda: str(slide.Design.Name)) == str(design.Name)
        same_layout = (
            _read(lambda: int(slide.CustomLayout.Index)) == int(layout.Index)
            and _read(lambda: str(slide.CustomLayout.Name)) == str(layout.Name)
        )
        if same_design and same_layout:
            used_by.append(slide_index)
    return used_by


def delete_custom_layout(
    design_index: int,
    layout_index: int,
    checkpoint_file: Path,
    allow_in_use: bool = False,
) -> dict[str, Any]:
    """Delete a layout, refusing layouts used by slides unless explicitly allowed."""
    with active_powerpoint_app() as app:
        presentation = _active_presentation(app)
        design = _design(presentation, design_index)
        layout, _ = _master_target(presentation, design_index, layout_index)
        before = _layout_info(layout)
        used_by = _slides_using_layout(presentation, design, layout)
        if used_by and not allow_in_use:
            raise ValueError(f"Layout is used by slides {used_by}; pass allow_in_use=true to delete it.")
        checkpoint = _checkpoint_presentation(presentation, checkpoint_file)
        layout.Delete()
        return {
            "presentation": str(presentation.Name),
            "design_index": design_index,
            "checkpoint": str(checkpoint),
            "deleted": before,
            "used_by_slides": used_by,
        }


def copy_custom_layout(
    source_presentation: str,
    source_design_index: int,
    source_layout_index: int,
    destination_presentation: str,
    destination_design_index: int,
    new_name: str,
    checkpoint_file: Path,
    insert_index: int | None = None,
) -> dict[str, Any]:
    """Copy a Custom Layout between two open presentations using PowerPoint's clipboard."""
    if not new_name.strip():
        raise ValueError("Layout name must not be empty.")
    with active_powerpoint_app() as app:
        source_deck = _find_presentation(app, source_presentation)
        destination_deck = _find_presentation(app, destination_presentation)
        source, _ = _master_target(source_deck, source_design_index, source_layout_index)
        destination_design = _design(destination_deck, destination_design_index)
        layouts = destination_design.SlideMaster.CustomLayouts
        index = int(layouts.Count) + 1 if insert_index is None else insert_index
        if not 1 <= index <= int(layouts.Count) + 1:
            raise ValueError(f"insert_index must be between 1 and {int(layouts.Count) + 1}.")
        checkpoint = _checkpoint_presentation(destination_deck, checkpoint_file)
        source.Copy()
        pasted = layouts.Paste(index)
        pasted.Name = new_name.strip()
        return {
            "source_presentation": str(source_deck.Name),
            "destination_presentation": str(destination_deck.Name),
            "source": _layout_info(source),
            "destination_design_index": destination_design_index,
            "checkpoint": str(checkpoint),
            "layout": _layout_info(pasted),
        }


def add_layout_placeholder(
    design_index: int,
    layout_index: int,
    placeholder_type: str,
    left: float,
    top: float,
    width: float,
    height: float,
    checkpoint_file: Path,
    name: str | None = None,
) -> dict[str, Any]:
    """Add a native PowerPoint placeholder to a Custom Layout."""
    if left < 0 or top < 0:
        raise ValueError("Placeholder left and top must be non-negative.")
    if width <= 0 or height <= 0:
        raise ValueError("Placeholder width and height must be greater than zero.")
    type_code = _placeholder_type(placeholder_type)
    with active_powerpoint_app() as app:
        presentation = _active_presentation(app)
        layout, _ = _master_target(presentation, design_index, layout_index)
        slide_width = float(presentation.PageSetup.SlideWidth)
        slide_height = float(presentation.PageSetup.SlideHeight)
        if left + width > slide_width or top + height > slide_height:
            raise ValueError(
                f"Placeholder exceeds slide bounds {slide_width:.2f} x {slide_height:.2f} pt."
            )
        checkpoint = _checkpoint_presentation(presentation, checkpoint_file)
        shape = layout.Shapes.AddPlaceholder(type_code, float(left), float(top), float(width), float(height))
        if name is not None:
            if not name.strip():
                raise ValueError("Placeholder name must not be empty.")
            shape.Name = name.strip()
        return {
            "presentation": str(presentation.Name),
            "design_index": design_index,
            "layout_index": layout_index,
            "checkpoint": str(checkpoint),
            "placeholder": _shape_summary(shape),
        }


def delete_layout_shape(
    design_index: int,
    layout_index: int,
    shape_name: str,
    checkpoint_file: Path,
) -> dict[str, Any]:
    """Delete one named shape or placeholder from a Custom Layout."""
    with active_powerpoint_app() as app:
        presentation = _active_presentation(app)
        layout, _ = _master_target(presentation, design_index, layout_index)
        shape = layout.Shapes.Item(shape_name)
        before = _shape_summary(shape)
        checkpoint = _checkpoint_presentation(presentation, checkpoint_file)
        shape.Delete()
        return {
            "presentation": str(presentation.Name),
            "design_index": design_index,
            "layout_index": layout_index,
            "checkpoint": str(checkpoint),
            "deleted": before,
        }


def _resolve_placeholder(slide, key: str, claimed: set[str]):
    for index in range(1, int(slide.Shapes.Count) + 1):
        shape = slide.Shapes.Item(index)
        if str(shape.Name) == key and str(shape.Name) not in claimed:
            return shape

    type_name, separator, ordinal_text = key.partition("#")
    type_code = _placeholder_type(type_name)
    ordinal = 1
    if separator:
        try:
            ordinal = int(ordinal_text)
        except ValueError as exc:
            raise ValueError(f"Placeholder key {key!r} must use a numeric ordinal after #.") from exc
        if ordinal < 1:
            raise ValueError(f"Placeholder ordinal in {key!r} must be at least 1.")
    matches = []
    for index in range(1, int(slide.Shapes.Count) + 1):
        shape = slide.Shapes.Item(index)
        if int(shape.Type) != 14:
            continue
        if _read(lambda: int(shape.PlaceholderFormat.Type)) == type_code:
            matches.append(shape)
    if ordinal > len(matches):
        raise ValueError(f"Slide has no placeholder matching {key!r}.")
    selected = matches[ordinal - 1]
    if str(selected.Name) in claimed:
        raise ValueError(f"Placeholder {selected.Name!r} selected by {key!r} is already assigned.")
    return selected


def _resolve_placeholder_values(slide, values: dict[str, str]) -> list[tuple[object, str, str]]:
    resolved = []
    claimed: set[str] = set()
    for key, text in values.items():
        shape = _resolve_placeholder(slide, key, claimed)
        if not bool(_read(lambda: shape.HasTextFrame, False)):
            raise ValueError(f"Placeholder {shape.Name!r} cannot accept text.")
        name = str(shape.Name)
        claimed.add(name)
        resolved.append((shape, key, text))
    return resolved


def fill_slide_placeholders(
    slide_number: int,
    values: dict[str, str],
    checkpoint_file: Path,
) -> dict[str, Any]:
    """Fill slide placeholders by exact shape name or semantic keys such as title/body#2."""
    if not values:
        raise ValueError("values must contain at least one placeholder value.")
    with active_powerpoint_app() as app:
        presentation = _active_presentation(app)
        if not 1 <= slide_number <= int(presentation.Slides.Count):
            raise ValueError(f"Slide {slide_number} does not exist.")
        slide = presentation.Slides.Item(slide_number)
        resolved = _resolve_placeholder_values(slide, values)
        checkpoint = _checkpoint_presentation(presentation, checkpoint_file)
        changes = []
        for shape, key, text in resolved:
            previous = str(shape.TextFrame2.TextRange.Text)
            shape.TextFrame2.TextRange.Text = text
            changes.append({"key": key, "shape_name": str(shape.Name), "previous_text": previous, "text": text})
        return {
            "presentation": str(presentation.Name),
            "slide_number": slide_number,
            "checkpoint": str(checkpoint),
            "changes": changes,
        }


def create_slide_from_layout(
    design_index: int,
    layout_index: int,
    checkpoint_file: Path,
    values: dict[str, str] | None = None,
    insert_index: int | None = None,
) -> dict[str, Any]:
    """Create a slide from a Custom Layout and optionally fill its placeholders."""
    with active_powerpoint_app() as app:
        presentation = _active_presentation(app)
        layout, _ = _master_target(presentation, design_index, layout_index)
        index = int(presentation.Slides.Count) + 1 if insert_index is None else insert_index
        if not 1 <= index <= int(presentation.Slides.Count) + 1:
            raise ValueError(f"insert_index must be between 1 and {int(presentation.Slides.Count) + 1}.")
        checkpoint = _checkpoint_presentation(presentation, checkpoint_file)
        slide = presentation.Slides.AddSlide(index, layout)
        changes = []
        try:
            if values:
                for shape, key, text in _resolve_placeholder_values(slide, values):
                    previous = str(shape.TextFrame2.TextRange.Text)
                    shape.TextFrame2.TextRange.Text = text
                    changes.append({"key": key, "shape_name": str(shape.Name), "previous_text": previous, "text": text})
        except Exception:
            slide.Delete()
            raise
        return {
            "presentation": str(presentation.Name),
            "slide_number": int(slide.SlideIndex),
            "layout": str(layout.Name),
            "checkpoint": str(checkpoint),
            "changes": changes,
            "slide": {
                "name": str(slide.Name),
                "shape_count": int(slide.Shapes.Count),
                "shapes": [
                    _shape_summary(slide.Shapes.Item(shape_index))
                    for shape_index in range(1, int(slide.Shapes.Count) + 1)
                ],
            },
        }


def add_slide_text_box(
    slide_number: int,
    text: str,
    left: float,
    top: float,
    width: float,
    height: float,
    checkpoint_file: Path,
    name: str | None = None,
    font_name: str | None = None,
    font_size_pt: float | None = None,
    font_bold: bool | None = None,
    font_rgb: str | None = None,
) -> dict[str, Any]:
    """Add an editable native PowerPoint text box to a slide."""
    with active_powerpoint_app() as app:
        presentation = _active_presentation(app)
        slide = _active_slide(presentation, slide_number)
        _validate_box(presentation, left, top, width, height)
        checkpoint = _checkpoint_presentation(presentation, checkpoint_file)
        shape = slide.Shapes.AddTextbox(1, float(left), float(top), float(width), float(height))
        try:
            if name is not None:
                if not name.strip():
                    raise ValueError("Shape name must not be empty.")
                shape.Name = name.strip()
            shape.TextFrame2.TextRange.Text = text
            _apply_basic_shape_style(
                shape,
                font_name=font_name,
                font_size_pt=font_size_pt,
                font_bold=font_bold,
                font_rgb=font_rgb,
            )
        except Exception:
            shape.Delete()
            raise
        return {"presentation": str(presentation.Name), "slide_number": slide_number, "checkpoint": str(checkpoint), "shape": _shape_summary(shape)}


def add_slide_shape(
    slide_number: int,
    shape_type: str,
    left: float,
    top: float,
    width: float,
    height: float,
    checkpoint_file: Path,
    name: str | None = None,
    text: str | None = None,
    fill_rgb: str | None = None,
    fill_transparency: float | None = None,
    line_rgb: str | None = None,
    line_weight_pt: float | None = None,
    font_name: str | None = None,
    font_size_pt: float | None = None,
    font_bold: bool | None = None,
    font_rgb: str | None = None,
) -> dict[str, Any]:
    """Add a common editable AutoShape with optional text and styling."""
    normalized = shape_type.strip().lower().replace("-", "_").replace(" ", "_")
    if normalized not in AUTO_SHAPE_TYPES:
        raise ValueError(f"Unknown shape_type {shape_type!r}. Allowed values: {', '.join(AUTO_SHAPE_TYPES)}.")
    with active_powerpoint_app() as app:
        presentation = _active_presentation(app)
        slide = _active_slide(presentation, slide_number)
        _validate_box(presentation, left, top, width, height)
        checkpoint = _checkpoint_presentation(presentation, checkpoint_file)
        shape = slide.Shapes.AddShape(AUTO_SHAPE_TYPES[normalized], float(left), float(top), float(width), float(height))
        try:
            if name is not None:
                if not name.strip():
                    raise ValueError("Shape name must not be empty.")
                shape.Name = name.strip()
            if text is not None:
                shape.TextFrame2.TextRange.Text = text
            _apply_basic_shape_style(
                shape,
                fill_rgb=fill_rgb,
                fill_transparency=fill_transparency,
                line_rgb=line_rgb,
                line_weight_pt=line_weight_pt,
                font_name=font_name,
                font_size_pt=font_size_pt,
                font_bold=font_bold,
                font_rgb=font_rgb,
            )
        except Exception:
            shape.Delete()
            raise
        return {"presentation": str(presentation.Name), "slide_number": slide_number, "checkpoint": str(checkpoint), "shape": _shape_summary(shape)}


def add_slide_line(
    slide_number: int,
    begin_x: float,
    begin_y: float,
    end_x: float,
    end_y: float,
    checkpoint_file: Path,
    name: str | None = None,
    line_rgb: str | None = None,
    line_weight_pt: float | None = None,
    begin_arrow: str = "none",
    end_arrow: str = "none",
) -> dict[str, Any]:
    """Add an editable line with optional native PowerPoint arrowheads."""
    for value_name, value in (("begin_x", begin_x), ("begin_y", begin_y), ("end_x", end_x), ("end_y", end_y)):
        if value < 0:
            raise ValueError(f"{value_name} must be non-negative.")
    begin_style = begin_arrow.strip().lower()
    end_style = end_arrow.strip().lower()
    if begin_style not in ARROWHEAD_STYLES or end_style not in ARROWHEAD_STYLES:
        raise ValueError(f"Arrow style must be one of: {', '.join(ARROWHEAD_STYLES)}.")
    with active_powerpoint_app() as app:
        presentation = _active_presentation(app)
        slide = _active_slide(presentation, slide_number)
        if max(begin_x, end_x) > float(presentation.PageSetup.SlideWidth) or max(begin_y, end_y) > float(presentation.PageSetup.SlideHeight):
            raise ValueError("Line endpoint exceeds slide bounds.")
        checkpoint = _checkpoint_presentation(presentation, checkpoint_file)
        shape = slide.Shapes.AddLine(float(begin_x), float(begin_y), float(end_x), float(end_y))
        try:
            if name is not None:
                shape.Name = name.strip()
            if line_rgb is not None:
                shape.Line.ForeColor.RGB = _rgb_int(line_rgb)
            if line_weight_pt is not None:
                if line_weight_pt <= 0:
                    raise ValueError("line_weight_pt must be greater than zero.")
                shape.Line.Weight = float(line_weight_pt)
            shape.Line.BeginArrowheadStyle = ARROWHEAD_STYLES[begin_style]
            shape.Line.EndArrowheadStyle = ARROWHEAD_STYLES[end_style]
        except Exception:
            shape.Delete()
            raise
        return {"presentation": str(presentation.Name), "slide_number": slide_number, "checkpoint": str(checkpoint), "shape": _shape_summary(shape)}


def add_slide_image(
    slide_number: int,
    file_path: Path,
    left: float,
    top: float,
    width: float,
    height: float,
    checkpoint_file: Path,
    name: str | None = None,
) -> dict[str, Any]:
    """Insert a local raster image or SVG as a native PowerPoint picture."""
    file_path = file_path.resolve()
    if not file_path.is_file():
        raise FileNotFoundError(f"Image file does not exist: {file_path}")
    supported = {".svg", ".png", ".jpg", ".jpeg", ".gif", ".bmp", ".emf", ".wmf"}
    if file_path.suffix.lower() not in supported:
        raise ValueError(f"Unsupported image type {file_path.suffix!r}. Supported: {', '.join(sorted(supported))}.")
    with active_powerpoint_app() as app:
        presentation = _active_presentation(app)
        slide = _active_slide(presentation, slide_number)
        _validate_box(presentation, left, top, width, height)
        checkpoint = _checkpoint_presentation(presentation, checkpoint_file)
        shape = slide.Shapes.AddPicture(str(file_path), 0, -1, float(left), float(top), float(width), float(height))
        try:
            if name is not None:
                if not name.strip():
                    raise ValueError("Shape name must not be empty.")
                shape.Name = name.strip()
        except Exception:
            shape.Delete()
            raise
        result = _shape_summary(shape)
        result["source_file"] = str(file_path)
        result["is_svg"] = file_path.suffix.lower() == ".svg"
        return {"presentation": str(presentation.Name), "slide_number": slide_number, "checkpoint": str(checkpoint), "shape": result}


def delete_slide_shape(slide_number: int, shape_name: str, checkpoint_file: Path) -> dict[str, Any]:
    """Delete one named shape from a slide after checkpointing."""
    with active_powerpoint_app() as app:
        presentation = _active_presentation(app)
        slide = _active_slide(presentation, slide_number)
        shape = slide.Shapes.Item(shape_name)
        before = _shape_summary(shape)
        checkpoint = _checkpoint_presentation(presentation, checkpoint_file)
        shape.Delete()
        return {"presentation": str(presentation.Name), "slide_number": slide_number, "checkpoint": str(checkpoint), "deleted": before}


def _normalize_table_data(data: list[list[Any]]) -> list[list[str]]:
    if not data or not data[0]:
        raise ValueError("Table data must contain at least one row and one column.")
    column_count = len(data[0])
    if any(len(row) != column_count for row in data):
        raise ValueError("Every table row must contain the same number of columns.")
    if len(data) > 100 or column_count > 50:
        raise ValueError("Table data is limited to 100 rows and 50 columns.")
    return [["" if value is None else str(value) for value in row] for row in data]


def _table_style_values(
    *,
    header_fill_rgb: str | None,
    body_fill_rgb: str | None,
    header_font_rgb: str | None,
    body_font_rgb: str | None,
    border_rgb: str | None,
    font_size_pt: float | None,
    border_weight_pt: float | None,
) -> dict[str, int | None]:
    if font_size_pt is not None and font_size_pt <= 0:
        raise ValueError("font_size_pt must be greater than zero.")
    if border_weight_pt is not None and border_weight_pt <= 0:
        raise ValueError("border_weight_pt must be greater than zero.")
    return {
        "header_fill": _rgb_int(header_fill_rgb) if header_fill_rgb is not None else None,
        "body_fill": _rgb_int(body_fill_rgb) if body_fill_rgb is not None else None,
        "header_font": _rgb_int(header_font_rgb) if header_font_rgb is not None else None,
        "body_font": _rgb_int(body_font_rgb) if body_font_rgb is not None else None,
        "border": _rgb_int(border_rgb) if border_rgb is not None else None,
    }


def _write_table(
    table,
    data: list[list[str]],
    *,
    header_row: bool,
    font_name: str | None,
    font_size_pt: float | None,
    header_bold: bool,
    colors: dict[str, int | None],
    border_weight_pt: float | None,
) -> None:
    for row_index, row in enumerate(data, 1):
        is_header = header_row and row_index == 1
        for column_index, value in enumerate(row, 1):
            cell = table.Cell(row_index, column_index)
            cell_shape = cell.Shape
            text_range = cell_shape.TextFrame2.TextRange
            text_range.Text = value
            font = text_range.Font
            if font_name is not None:
                font.Name = font_name
            if font_size_pt is not None:
                font.Size = float(font_size_pt)
            if is_header:
                font.Bold = -1 if header_bold else 0
            fill_color = colors["header_fill"] if is_header else colors["body_fill"]
            if fill_color is not None:
                cell_shape.Fill.Solid()
                cell_shape.Fill.ForeColor.RGB = fill_color
            font_color = colors["header_font"] if is_header else colors["body_font"]
            if font_color is not None:
                font.Fill.ForeColor.RGB = font_color
            if colors["border"] is not None or border_weight_pt is not None:
                for border_index in range(1, 5):
                    border = cell.Borders.Item(border_index)
                    border.Visible = -1
                    if colors["border"] is not None:
                        border.ForeColor.RGB = colors["border"]
                    if border_weight_pt is not None:
                        border.Weight = float(border_weight_pt)


def add_slide_table(
    slide_number: int,
    data: list[list[Any]],
    left: float,
    top: float,
    width: float,
    height: float,
    checkpoint_file: Path,
    name: str | None = None,
    header_row: bool = True,
    font_name: str | None = None,
    font_size_pt: float | None = None,
    header_bold: bool = True,
    header_fill_rgb: str | None = None,
    body_fill_rgb: str | None = None,
    header_font_rgb: str | None = None,
    body_font_rgb: str | None = None,
    border_rgb: str | None = None,
    border_weight_pt: float | None = None,
) -> dict[str, Any]:
    """Add an editable native PowerPoint table from a rectangular data matrix."""
    normalized = _normalize_table_data(data)
    colors = _table_style_values(
        header_fill_rgb=header_fill_rgb,
        body_fill_rgb=body_fill_rgb,
        header_font_rgb=header_font_rgb,
        body_font_rgb=body_font_rgb,
        border_rgb=border_rgb,
        font_size_pt=font_size_pt,
        border_weight_pt=border_weight_pt,
    )
    with active_powerpoint_app() as app:
        presentation = _active_presentation(app)
        slide = _active_slide(presentation, slide_number)
        _validate_box(presentation, left, top, width, height)
        checkpoint = _checkpoint_presentation(presentation, checkpoint_file)
        shape = slide.Shapes.AddTable(len(normalized), len(normalized[0]), float(left), float(top), float(width), float(height))
        try:
            if name is not None:
                if not name.strip():
                    raise ValueError("Table name must not be empty.")
                shape.Name = name.strip()
            _write_table(
                shape.Table,
                normalized,
                header_row=header_row,
                font_name=font_name,
                font_size_pt=font_size_pt,
                header_bold=header_bold,
                colors=colors,
                border_weight_pt=border_weight_pt,
            )
        except Exception:
            shape.Delete()
            raise
        return {"presentation": str(presentation.Name), "slide_number": slide_number, "checkpoint": str(checkpoint), "shape": _shape_summary(shape)}


def update_slide_table(
    slide_number: int,
    shape_name: str,
    data: list[list[Any]],
    checkpoint_file: Path,
    header_row: bool = True,
    font_name: str | None = None,
    font_size_pt: float | None = None,
    header_bold: bool = True,
    header_fill_rgb: str | None = None,
    body_fill_rgb: str | None = None,
    header_font_rgb: str | None = None,
    body_font_rgb: str | None = None,
    border_rgb: str | None = None,
    border_weight_pt: float | None = None,
) -> dict[str, Any]:
    """Replace data and styling in an existing table with matching dimensions."""
    normalized = _normalize_table_data(data)
    colors = _table_style_values(
        header_fill_rgb=header_fill_rgb,
        body_fill_rgb=body_fill_rgb,
        header_font_rgb=header_font_rgb,
        body_font_rgb=body_font_rgb,
        border_rgb=border_rgb,
        font_size_pt=font_size_pt,
        border_weight_pt=border_weight_pt,
    )
    with active_powerpoint_app() as app:
        presentation = _active_presentation(app)
        slide = _active_slide(presentation, slide_number)
        shape = slide.Shapes.Item(shape_name)
        if not bool(_read(lambda: shape.HasTable, False)):
            raise ValueError(f"Shape {shape_name!r} is not a PowerPoint table.")
        table = shape.Table
        expected = (int(table.Rows.Count), int(table.Columns.Count))
        actual = (len(normalized), len(normalized[0]))
        if actual != expected:
            raise ValueError(f"Table dimensions are {expected[0]}x{expected[1]}, but data is {actual[0]}x{actual[1]}.")
        before = _shape_summary(shape)["table"]
        checkpoint = _checkpoint_presentation(presentation, checkpoint_file)
        _write_table(
            table,
            normalized,
            header_row=header_row,
            font_name=font_name,
            font_size_pt=font_size_pt,
            header_bold=header_bold,
            colors=colors,
            border_weight_pt=border_weight_pt,
        )
        return {
            "presentation": str(presentation.Name),
            "slide_number": slide_number,
            "checkpoint": str(checkpoint),
            "shape_name": shape_name,
            "before": before,
            "after": _shape_summary(shape)["table"],
        }


def _normalize_chart_data(
    categories: list[Any],
    series: dict[str, list[Any]],
    chart_type: str,
) -> tuple[list[str], dict[str, list[float | None]], int]:
    normalized_type = chart_type.strip().lower().replace("-", "_").replace(" ", "_")
    if normalized_type not in CHART_TYPES:
        raise ValueError(f"Unknown chart_type {chart_type!r}. Allowed values: {', '.join(CHART_TYPES)}.")
    if not categories:
        raise ValueError("Chart categories must not be empty.")
    if len(categories) > 100:
        raise ValueError("Charts are limited to 100 categories.")
    if not series:
        raise ValueError("Chart series must not be empty.")
    if len(series) > 20:
        raise ValueError("Charts are limited to 20 series.")
    if normalized_type in {"pie", "doughnut"} and len(series) != 1:
        raise ValueError(f"{normalized_type} charts require exactly one series.")
    normalized_series: dict[str, list[float | None]] = {}
    for name, values in series.items():
        if not name.strip():
            raise ValueError("Chart series names must not be empty.")
        if len(values) != len(categories):
            raise ValueError(
                f"Series {name!r} has {len(values)} values but there are {len(categories)} categories."
            )
        converted = []
        for value in values:
            if value is None:
                converted.append(None)
            elif isinstance(value, bool) or not isinstance(value, (int, float)):
                raise ValueError(f"Series {name!r} contains non-numeric value {value!r}.")
            else:
                converted.append(float(value))
        normalized_series[name.strip()] = converted
    return [str(value) for value in categories], normalized_series, CHART_TYPES[normalized_type]


def _excel_column(index: int) -> str:
    result = ""
    while index:
        index, remainder = divmod(index - 1, 26)
        result = chr(65 + remainder) + result
    return result


def _write_chart_data(chart, categories: list[str], series: dict[str, list[float | None]]) -> None:
    chart.ChartData.Activate()
    workbook = chart.ChartData.Workbook
    try:
        worksheet = workbook.Worksheets.Item(1)
        worksheet.Cells.Clear()
        worksheet.Cells(1, 1).Value = ""
        for category_index, category in enumerate(categories, 2):
            category_cell = worksheet.Cells(1, category_index)
            category_cell.NumberFormat = "@"
            category_cell.Value = category
        for series_index, (name, values) in enumerate(series.items(), 2):
            worksheet.Cells(series_index, 1).Value = name
            for category_index, value in enumerate(values, 2):
                worksheet.Cells(series_index, category_index).Value = value
        last_column = _excel_column(len(categories) + 1)
        last_row = len(series) + 1
        source = f"{worksheet.Name}!$A$1:${last_column}${last_row}"
        chart.SetSourceData(source)
    finally:
        workbook.Close(True)


def _style_chart(chart, title: str | None, show_legend: bool, series_colors: list[str] | None) -> None:
    if title is None:
        chart.HasTitle = False
    else:
        chart.HasTitle = True
        chart.ChartTitle.Text = title
    chart.HasLegend = bool(show_legend)
    if series_colors:
        collection = chart.SeriesCollection()
        if len(series_colors) != int(collection.Count):
            raise ValueError(
                f"series_colors contains {len(series_colors)} colors but the chart has {int(collection.Count)} series."
            )
        for index, color in enumerate(series_colors, 1):
            rgb = _rgb_int(color)
            series = collection.Item(index)
            with contextlib.suppress(Exception):
                series.Format.Fill.ForeColor.RGB = rgb
            with contextlib.suppress(Exception):
                series.Format.Line.ForeColor.RGB = rgb
    with contextlib.suppress(Exception):
        chart.Refresh()


def add_slide_chart(
    slide_number: int,
    chart_type: str,
    categories: list[Any],
    series: dict[str, list[Any]],
    left: float,
    top: float,
    width: float,
    height: float,
    checkpoint_file: Path,
    name: str | None = None,
    title: str | None = None,
    show_legend: bool = True,
    series_colors: list[str] | None = None,
) -> dict[str, Any]:
    """Add a native editable PowerPoint chart backed by an embedded workbook."""
    normalized_categories, normalized_series, type_code = _normalize_chart_data(categories, series, chart_type)
    if series_colors:
        for color in series_colors:
            _rgb_int(color)
        if len(series_colors) != len(normalized_series):
            raise ValueError("series_colors must contain exactly one color per series.")
    with active_powerpoint_app() as app:
        presentation = _active_presentation(app)
        slide = _active_slide(presentation, slide_number)
        _validate_box(presentation, left, top, width, height)
        checkpoint = _checkpoint_presentation(presentation, checkpoint_file)
        shape = slide.Shapes.AddChart2(-1, type_code, float(left), float(top), float(width), float(height), True)
        try:
            if name is not None:
                if not name.strip():
                    raise ValueError("Chart name must not be empty.")
                shape.Name = name.strip()
            shape_name = str(shape.Name)
            _write_chart_data(shape.Chart, normalized_categories, normalized_series)
            shape = slide.Shapes.Item(shape_name)
            _style_chart(shape.Chart, title, show_legend, series_colors)
        except Exception:
            shape.Delete()
            raise
        return {"presentation": str(presentation.Name), "slide_number": slide_number, "checkpoint": str(checkpoint), "shape": _shape_summary(shape)}


def update_slide_chart(
    slide_number: int,
    shape_name: str,
    categories: list[Any],
    series: dict[str, list[Any]],
    checkpoint_file: Path,
    title: str | None = None,
    show_legend: bool = True,
    series_colors: list[str] | None = None,
) -> dict[str, Any]:
    """Replace data and basic styling in an existing native PowerPoint chart."""
    with active_powerpoint_app() as app:
        presentation = _active_presentation(app)
        slide = _active_slide(presentation, slide_number)
        shape = slide.Shapes.Item(shape_name)
        if not bool(_read(lambda: shape.HasChart, False)):
            raise ValueError(f"Shape {shape_name!r} is not a PowerPoint chart.")
        chart_type = next((name for name, code in CHART_TYPES.items() if code == int(shape.Chart.ChartType)), None)
        if chart_type is None:
            raise ValueError(f"Chart type {int(shape.Chart.ChartType)} is not supported for updates.")
        normalized_categories, normalized_series, _ = _normalize_chart_data(categories, series, chart_type)
        if series_colors:
            for color in series_colors:
                _rgb_int(color)
            if len(series_colors) != len(normalized_series):
                raise ValueError("series_colors must contain exactly one color per series.")
        before = _shape_summary(shape)["chart"]
        checkpoint = _checkpoint_presentation(presentation, checkpoint_file)
        stable_name = str(shape.Name)
        _write_chart_data(shape.Chart, normalized_categories, normalized_series)
        shape = slide.Shapes.Item(stable_name)
        _style_chart(shape.Chart, title, show_legend, series_colors)
        return {
            "presentation": str(presentation.Name),
            "slide_number": slide_number,
            "checkpoint": str(checkpoint),
            "shape_name": shape_name,
            "before": before,
            "after": _shape_summary(shape)["chart"],
        }


def save_checkpoint(output_file: Path, overwrite: bool = False) -> dict[str, Any]:
    with active_powerpoint_app() as app:
        presentation = _active_presentation(app)
        checkpoint = _checkpoint_presentation(presentation, output_file, overwrite)
        return {"presentation": str(presentation.Name), "checkpoint": str(checkpoint)}
