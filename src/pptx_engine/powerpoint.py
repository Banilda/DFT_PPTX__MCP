from __future__ import annotations

import contextlib
import shutil
from pathlib import Path
from typing import Iterator


class PowerPointUnavailable(RuntimeError):
    pass


@contextlib.contextmanager
def powerpoint_app(visible: bool = False) -> Iterator[object]:
    """Start an isolated PowerPoint instance and always release it."""
    try:
        import pythoncom
        import win32com.client
    except ImportError as exc:
        raise PowerPointUnavailable("pywin32 is required for PowerPoint automation.") from exc
    pythoncom.CoInitialize()
    app = None
    try:
        app = win32com.client.DispatchEx("PowerPoint.Application")
        if visible:
            app.Visible = True
        app.DisplayAlerts = 1  # ppAlertsNone
    except Exception as exc:
        raise PowerPointUnavailable(
            "Microsoft PowerPoint automation failed. Ensure desktop PowerPoint is installed and no modal dialog is open."
        ) from exc
    try:
        yield app
    finally:
        if app is not None:
            with contextlib.suppress(Exception):
                app.Quit()
        pythoncom.CoUninitialize()


def export_previews(source: Path, output_dir: Path) -> list[Path]:
    source = source.resolve()
    output_dir = output_dir.resolve()
    output_dir.mkdir(parents=True, exist_ok=True)
    exported: list[Path] = []
    with powerpoint_app() as app:
        presentation = app.Presentations.Open(str(source), ReadOnly=True, Untitled=False, WithWindow=False)
        try:
            for index in range(1, presentation.Slides.Count + 1):
                destination = output_dir / f"slide-{index:03d}.png"
                presentation.Slides(index).Export(str(destination), "PNG")
                exported.append(destination)
        finally:
            presentation.Close()
    return exported


def _safe_value(reader):
    try:
        value = reader()
        if isinstance(value, (str, int, float, bool)) or value is None:
            return value
        return str(value)
    except Exception:
        return None


def _computed_shape(shape) -> dict:
    result = {
        "source": "computed",
        "name": str(shape.Name),
        "visibility": _safe_value(lambda: int(shape.Visible)),
        "fill": {
            "visible": _safe_value(lambda: int(shape.Fill.Visible)),
            "type": _safe_value(lambda: int(shape.Fill.Type)),
            "rgb": _safe_value(lambda: int(shape.Fill.ForeColor.RGB)),
            "theme_color": _safe_value(lambda: int(shape.Fill.ForeColor.ObjectThemeColor)),
            "transparency": _safe_value(lambda: float(shape.Fill.Transparency)),
        },
        "line": {
            "visible": _safe_value(lambda: int(shape.Line.Visible)),
            "rgb": _safe_value(lambda: int(shape.Line.ForeColor.RGB)),
            "theme_color": _safe_value(lambda: int(shape.Line.ForeColor.ObjectThemeColor)),
            "weight_pt": _safe_value(lambda: float(shape.Line.Weight)),
            "dash_style": _safe_value(lambda: int(shape.Line.DashStyle)),
            "begin_arrow": _safe_value(lambda: int(shape.Line.BeginArrowheadStyle)),
            "end_arrow": _safe_value(lambda: int(shape.Line.EndArrowheadStyle)),
        },
    }
    if _safe_value(lambda: bool(shape.HasTextFrame)):
        frame = shape.TextFrame2
        text_range = frame.TextRange
        runs = []
        position = 1
        run_collection = text_range.Runs
        for index in range(1, int(run_collection.Count) + 1):
            character = run_collection.Item(index)
            style = {
                "name": _safe_value(lambda: str(character.Font.Name)),
                "size_pt": _safe_value(lambda: float(character.Font.Size)),
                "bold": _safe_value(lambda: int(character.Font.Bold)),
                "italic": _safe_value(lambda: int(character.Font.Italic)),
                "underline": _safe_value(lambda: int(character.Font.UnderlineStyle)),
                "rgb": _safe_value(lambda: int(character.Font.Fill.ForeColor.RGB)),
                "theme_color": _safe_value(lambda: int(character.Font.Fill.ForeColor.ObjectThemeColor)),
            }
            text = _safe_value(lambda: str(character.Text)) or ""
            run_length = int(character.Length)
            runs.append({
                "start": position,
                "end": position + run_length - 1,
                "text": text,
                "font": style,
            })
            position += run_length
        paragraphs = []
        paragraph_collection = text_range.Paragraphs
        for index in range(1, int(paragraph_collection.Count) + 1):
            paragraph = paragraph_collection.Item(index)
            fmt = paragraph.ParagraphFormat
            paragraphs.append({
                "text": _safe_value(lambda: str(paragraph.Text)),
                "alignment": _safe_value(lambda: int(fmt.Alignment)),
                "space_before_pt": _safe_value(lambda: float(fmt.SpaceBefore)),
                "space_after_pt": _safe_value(lambda: float(fmt.SpaceAfter)),
                "space_within": _safe_value(lambda: float(fmt.SpaceWithin)),
                "bullet_type": _safe_value(lambda: int(fmt.Bullet.Type)),
            })
        result["text"] = {
            "value": _safe_value(lambda: str(text_range.Text)),
            "margins_pt": {
                "left": _safe_value(lambda: float(frame.MarginLeft)),
                "right": _safe_value(lambda: float(frame.MarginRight)),
                "top": _safe_value(lambda: float(frame.MarginTop)),
                "bottom": _safe_value(lambda: float(frame.MarginBottom)),
            },
            "vertical_anchor": _safe_value(lambda: int(frame.VerticalAnchor)),
            "auto_size": _safe_value(lambda: int(frame.AutoSize)),
            "word_wrap": _safe_value(lambda: int(frame.WordWrap)),
            "resolved_runs": runs,
            "resolved_paragraphs": paragraphs,
        }
    return result


def resolve_effective_properties(source: Path) -> list[list[dict]]:
    """Resolve theme/layout/master inheritance through PowerPoint's object model."""
    source = source.resolve()
    slides: list[list[dict]] = []
    with powerpoint_app() as app:
        presentation = app.Presentations.Open(str(source), ReadOnly=True, Untitled=False, WithWindow=False)
        try:
            for slide_index in range(1, presentation.Slides.Count + 1):
                slide = presentation.Slides(slide_index)
                slides.append([_computed_shape(slide.Shapes(i)) for i in range(1, slide.Shapes.Count + 1)])
        finally:
            presentation.Close()
    return slides


def copy_slide_to_presentation(source: Path, slide_number: int, destination: Path) -> None:
    source, destination = source.resolve(), destination.resolve()
    if source == destination:
        raise ValueError("Template destination must differ from the source presentation.")
    destination.parent.mkdir(parents=True, exist_ok=True)
    # Copying the whole package first preserves the exact source theme, masters,
    # layouts, embedded fonts and relationships. Pasting into a blank deck can
    # silently adopt the destination theme.
    shutil.copy2(source, destination)
    with powerpoint_app() as app:
        target = app.Presentations.Open(str(destination), ReadOnly=False, Untitled=False, WithWindow=False)
        try:
            if slide_number < 1 or slide_number > target.Slides.Count:
                raise ValueError(f"Slide {slide_number} does not exist in {source.name}.")
            original_first_number = int(target.PageSetup.FirstSlideNumber)
            for index in range(target.Slides.Count, 0, -1):
                if index != slide_number:
                    target.Slides(index).Delete()
            # Dynamic slide-number fields must keep the value they displayed in
            # the source deck even though the selected slide is now index 1.
            target.PageSetup.FirstSlideNumber = original_first_number + slide_number - 1
            target.Save()
        finally:
            target.Close()
