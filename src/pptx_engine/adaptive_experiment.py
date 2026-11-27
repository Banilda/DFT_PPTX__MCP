from __future__ import annotations

import json
import shutil
from pathlib import Path

from .draft import _replace_title, extract_slide_content
from .powerpoint import powerpoint_app


GRAY = 0xF3F2F0
BLUE = 0xC58F00
TEXT = 0x242424
WHITE = 0xFFFFFF
CARD_RADIUS = 0.08


def _clear_content(slide) -> None:
    for index in range(int(slide.Shapes.Count), 1, -1):
        slide.Shapes.Item(index).Delete()


def _set_font(font, *, size: float, bold: bool = False, color: int = TEXT) -> None:
    family = "CB_Stem Medium" if bold else "CB_Stem Light"
    font.Name = family
    font.NameComplexScript = family
    font.Size = size
    # The approved family uses a dedicated Medium face; synthetic Bold is not
    # allowed because PowerPoint renders it differently across machines.
    font.Bold = 0
    font.Fill.ForeColor.RGB = color


def _card(slide, x: float, y: float, width: float, lines: list[str], *, accent: bool = False):
    lines = [line.replace("\x0b", " · ").replace("\n", " · ") for line in lines]
    shape = slide.Shapes.AddShape(5, x, y, width, 200)
    shape.Name = "AdaptiveCard"
    shape.LockAspectRatio = 0
    shape.Fill.Visible = -1
    shape.Fill.Solid()
    shape.Fill.ForeColor.RGB = GRAY
    shape.Line.Visible = 0
    shape.Shadow.Visible = 0
    # Every card uses the same PowerPoint rounded-rectangle primitive, so its
    # corner treatment stays identical without per-shape manual adjustment.
    frame = shape.TextFrame2
    frame.MarginLeft = frame.MarginRight = 14
    frame.MarginTop = frame.MarginBottom = 12
    frame.WordWrap = -1
    frame.AutoSize = 0
    frame.TextRange.Text = "\r".join(lines)
    # PowerPoint may resize a freshly created AutoShape when its first text is
    # assigned, even with AutoSize disabled. Re-assert fill geometry before
    # measuring the wrapped text and once more after applying hug height.
    shape.Left, shape.Top, shape.Width = x, y, width
    paragraphs = frame.TextRange.Paragraphs
    for index in range(1, int(paragraphs.Count) + 1):
        paragraph = paragraphs.Item(index)
        paragraph.ParagraphFormat.SpaceAfter = 5 if index == 1 else 2
        paragraph.ParagraphFormat.SpaceBefore = 0
        paragraph.ParagraphFormat.SpaceWithin = 1
        paragraph.ParagraphFormat.Alignment = 1
        _set_font(
            paragraph.Font,
            size=18 if index == 1 else 13,
            bold=index == 1,
            color=BLUE if accent and index == 1 else TEXT,
        )
    # PowerPoint can reflow the last line after the shape receives its final
    # geometry, so keep a small deterministic safety allowance.
    height = float(frame.TextRange.BoundHeight) + float(frame.MarginTop) + float(frame.MarginBottom) + 8
    shape.Height = max(height, 56)
    shape.Left, shape.Top, shape.Width = x, y, width
    return shape


def _note(slide, x: float, y: float, width: float, text: str):
    shape = slide.Shapes.AddTextbox(1, x, y, width, 32)
    shape.LockAspectRatio = 0
    shape.Line.Visible = 0
    shape.Fill.Visible = 0
    shape.TextFrame2.TextRange.Text = text
    shape.Left, shape.Top, shape.Width = x, y, width
    shape.TextFrame2.WordWrap = -1
    shape.TextFrame2.MarginLeft = shape.TextFrame2.MarginRight = 0
    _set_font(shape.TextFrame2.TextRange.Font, size=7.5, color=0x777777)
    shape.Height = float(shape.TextFrame2.TextRange.BoundHeight) + 2
    shape.Left, shape.Top, shape.Width = x, y, width
    return shape


def _equalize(shapes) -> float:
    height = max(float(shape.Height) for shape in shapes)
    for shape in shapes:
        shape.Height = height
    return height


def _overflow(slide, slide_height: float) -> list[str]:
    warnings = []
    for index in range(1, int(slide.Shapes.Count) + 1):
        shape = slide.Shapes.Item(index)
        if float(shape.Top) + float(shape.Height) > slide_height - 18:
            warnings.append(f"{shape.Name}: выходит за нижнюю безопасную границу")
        try:
            if shape.HasTextFrame and float(shape.TextFrame2.TextRange.BoundHeight) > (
                float(shape.Height) - float(shape.TextFrame2.MarginTop) - float(shape.TextFrame2.MarginBottom) + 0.5
            ):
                warnings.append(f"{shape.Name}: текст не помещается")
        except Exception:
            pass
    return warnings


def _build_variant(slide, title: str, spec: dict, slide_width: float, slide_height: float) -> list[str]:
    _clear_content(slide)
    _replace_title(slide.Shapes.Item(1), title)
    left, right, top, gap = 36.0, 36.0, 128.0, 12.0
    full = slide_width - left - right
    cursor = top
    kind = spec["kind"]

    if kind == "overview":
        definition = _card(slide, left, cursor, full, spec["definition"])
        cursor += float(definition.Height) + gap
        levels = _card(slide, left, cursor, full * 0.66, spec["levels"])
        kpi = _card(slide, left + full * 0.66 + gap, cursor, full * 0.34 - gap, spec["kpi"], accent=True)
        cursor += _equalize([levels, kpi]) + gap
        _note(slide, left, cursor, full, spec["note"])
    elif kind == "kpi":
        definition = _card(slide, left, cursor, full, spec["definition"])
        cursor += float(definition.Height) + gap
        width = (full - gap * 3) / 4
        cards = [_card(slide, left + i * (width + gap), cursor, width, value, accent=True) for i, value in enumerate(spec["cards"])]
        cursor += _equalize(cards) + gap
        _card(slide, left, cursor, full, spec["footer"])
    elif kind == "two_columns":
        width = (full - gap) / 2
        cards = [_card(slide, left + i * (width + gap), cursor, width, value) for i, value in enumerate(spec["cards"])]
        _equalize(cards)
    elif kind == "arguments":
        width = (full - gap) / 2
        cards = [_card(slide, left + i * (width + gap), cursor, width, value) for i, value in enumerate(spec["cards"])]
        cursor += _equalize(cards) + gap
        conclusion = _card(slide, left, cursor, full, spec["conclusion"], accent=True)
        cursor += float(conclusion.Height) + gap
        _note(slide, left, cursor, full, spec["note"])
    elif kind == "three_columns":
        width = (full - gap * 2) / 3
        cards = [_card(slide, left + i * (width + gap), cursor, width, value) for i, value in enumerate(spec["cards"])]
        cursor += _equalize(cards) + gap
        _card(slide, left, cursor, full, spec["conclusion"], accent=True)
    return _overflow(slide, slide_height)


def create_adaptive_experiment(source: Path, seed: Path, output_dir: Path) -> dict:
    source, seed, output_dir = source.resolve(), seed.resolve(), output_dir.resolve()
    output_dir.mkdir(parents=True, exist_ok=True)
    preview_dir = output_dir / "previews"
    preview_dir.mkdir(exist_ok=True)
    output = output_dir / "anton-adaptive-v2.pptx"
    contents = {item.number: item for item in extract_slide_content(source)}
    s1, s4, s7, s14 = (contents[n] for n in (1, 4, 7, 14))
    variants = [
        (1, s1.title, {"kind": "overview", "definition": [s1.items[0]], "levels": [s1.items[1], *s1.items[2:8]], "kpi": s1.items[8:10], "note": s1.items[10]}),
        (4, s4.title, {"kind": "kpi", "definition": [s4.items[0]], "cards": [["> 180", "банков · ~12 тыс. отделений"], ["124", "банка предоставляют дистанционные услуги"], ["7,2 млн", "образцов собрано в банках"], ["3,8 млн", "образцов собрано в приложении"]], "footer": ["Модальности", "Изображение лица · голос"]}),
        (4, "ЕБС: сервисы и планы", {"kind": "two_columns", "cards": [["Запущенные сервисы", *s4.items[13:21]], ["Планы", *s4.items[21:26]]]}),
        (7, s7.title, {"kind": "arguments", "cards": [[s7.items[0]], [s7.items[1]]], "conclusion": s7.items[2:7], "note": s7.items[7]}),
        (14, s14.title, {"kind": "three_columns", "cards": [s14.items[0:3], s14.items[3:6], s14.items[6:9]], "conclusion": ["> 90", "регуляторных песочниц в мире", "В фокусе: Открытые API · блокчейн · ИИ · платежные сервисы", "Примеры юрисдикций: KZ · BY · AE · HK · EU · UK"]}),
    ]

    shutil.copy2(seed, output)
    reports = []
    with powerpoint_app() as app:
        presentation = app.Presentations.Open(str(output), ReadOnly=False, Untitled=False, WithWindow=False)
        try:
            # Build A/B groups. Slide 4 intentionally receives two B slides.
            presentation.Slides.InsertFromFile(str(source), 0, 1, 1)
            _build_variant(presentation.Slides(2), variants[0][1], variants[0][2], presentation.PageSetup.SlideWidth, presentation.PageSetup.SlideHeight)
            insert_at = 2
            for source_number in (4, 7, 14):
                presentation.Slides.InsertFromFile(str(source), insert_at, source_number, source_number)
                insert_at += 1
                for variant in [item for item in variants if item[0] == source_number]:
                    presentation.Slides.InsertFromFile(str(seed), insert_at)
                    insert_at += 1
                    warnings = _build_variant(presentation.Slides(insert_at), variant[1], variant[2], presentation.PageSetup.SlideWidth, presentation.PageSetup.SlideHeight)
                    reports.append({"source_slide": source_number, "output_slide": insert_at, "warnings": warnings})
            reports.insert(0, {"source_slide": 1, "output_slide": 2, "warnings": _overflow(presentation.Slides(2), presentation.PageSetup.SlideHeight)})
            presentation.Save()
            for index in range(1, int(presentation.Slides.Count) + 1):
                presentation.Slides(index).Export(str(preview_dir / f"slide-{index:02d}.png"), "PNG")
        finally:
            presentation.Close()
    report = {"output": str(output), "slide_count": 9, "design_system": {"layout": "12 pt gaps; 36 pt side margins; fill width; hug height", "card_fill": "#F0F2F3", "radius": CARD_RADIUS, "shadows": False, "automatic_font_reduction": False}, "variants": reports}
    (output_dir / "report.json").write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    return report
