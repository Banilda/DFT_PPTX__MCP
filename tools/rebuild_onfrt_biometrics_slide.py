from __future__ import annotations

import json
from pathlib import Path

from pptx_engine.live_powerpoint import (
    active_powerpoint_app,
    audit_presentation,
    render_slide,
    start_slide_rebuild,
)


FONT_LIGHT = "CB_Stem Light"
FONT_MEDIUM = "CB_Stem Medium"
CARD_RADIUS_PT = 12.0


def rgb(hex_color: str) -> int:
    value = hex_color.lstrip("#")
    red, green, blue = (int(value[index : index + 2], 16) for index in (0, 2, 4))
    return red | (green << 8) | (blue << 16)


BLACK = rgb("#20262C")
WHITE = rgb("#FFFFFF")
GRAY = rgb("#F1F3F4")
BLUE = rgb("#0088BB")
ORANGE = rgb("#FFBB44")
ACCENT = rgb("#007EA6")
MUTED = rgb("#68737C")


def set_font(text_range, *, size: float, medium: bool = False, color: int = BLACK) -> None:
    font = text_range.Font
    font.Name = FONT_MEDIUM if medium else FONT_LIGHT
    font.NameComplexScript = font.Name
    font.Size = size
    font.Bold = 0
    font.Fill.ForeColor.RGB = color


def add_text(
    slide,
    name: str,
    text: str,
    left: float,
    top: float,
    width: float,
    height: float,
    *,
    size: float,
    medium: bool = False,
    color: int = BLACK,
    align: int = 1,
):
    shape = slide.Shapes.AddTextbox(1, left, top, width, height)
    shape.Name = name
    frame = shape.TextFrame2
    frame.MarginLeft = frame.MarginRight = frame.MarginTop = frame.MarginBottom = 0
    frame.WordWrap = -1
    frame.AutoSize = 0
    frame.VerticalAnchor = 1
    frame.TextRange.Text = text
    frame.TextRange.ParagraphFormat.Alignment = align
    frame.TextRange.ParagraphFormat.SpaceWithin = 1.0
    frame.TextRange.ParagraphFormat.SpaceAfter = 0
    set_font(frame.TextRange, size=size, medium=medium, color=color)
    # PowerPoint can reset AddTextbox geometry when TextFrame2 is first touched.
    # Reapply it after typography, as the composition renderer does.
    shape.Left, shape.Top, shape.Width, shape.Height = left, top, width, height
    return shape


def add_card(slide, name: str, left: float, top: float, width: float, height: float, color: int = GRAY):
    shape = slide.Shapes.AddShape(5, left, top, width, height)
    shape.Name = name
    shape.Fill.Solid()
    shape.Fill.ForeColor.RGB = color
    shape.Line.Visible = 0
    shape.Shadow.Visible = 0
    shape.Adjustments[1] = min(CARD_RADIUS_PT / min(width, height), 0.5)
    return shape


def add_rect(slide, name: str, left: float, top: float, width: float, height: float, color: int):
    shape = slide.Shapes.AddShape(1, left, top, width, height)
    shape.Name = name
    shape.Fill.Solid()
    shape.Fill.ForeColor.RGB = color
    shape.Line.Visible = 0
    return shape


def render_bank_kpis(slide, left: float, top: float, width: float, height: float) -> None:
    add_card(slide, "DS.Bio.Bank.Card", left, top, width, height)
    padding = 18.0
    add_text(slide, "DS.Bio.Bank.Title", "Банки", left + padding, top + 15, width - 2 * padding, 18, size=12.0, medium=True)
    items = [(">180", "осуществляют\nсбор"), ("≈12 тыс.", "отделений"), ("124", "предоставляют\nуслуги удаленно")]
    gap = 12.0
    column_width = (width - 2 * padding - 2 * gap) / 3
    for index, (value, label) in enumerate(items):
        item_left = left + padding + index * (column_width + gap)
        add_text(slide, f"DS.Bio.Bank.Value.{index}", value, item_left, top + 47, column_width, 26, size=20.0, medium=True, color=ACCENT)
        add_text(slide, f"DS.Bio.Bank.Label.{index}", label, item_left, top + 76, column_width, height - 79, size=9.5)


def render_samples_chart(slide, left: float, top: float, width: float, height: float) -> None:
    add_card(slide, "DS.Bio.Chart.Card", left, top, width, height)
    padding = 18.0
    add_text(slide, "DS.Bio.Chart.Title", "Образцы в ЕБС, млн ед.", left + padding, top + 14, width - 2 * padding, 18, size=12.0, medium=True)

    legend_top = top + 39
    add_rect(slide, "DS.Bio.Chart.Legend.Bank", left + padding, legend_top + 1, 9, 9, BLUE)
    add_text(slide, "DS.Bio.Chart.Legend.Bank.Text", "в банках", left + padding + 14, legend_top, 72, 14, size=8.8, color=MUTED)
    add_rect(slide, "DS.Bio.Chart.Legend.App", left + padding + 88, legend_top + 1, 9, 9, ORANGE)
    add_text(slide, "DS.Bio.Chart.Legend.App.Text", "в приложении", left + padding + 102, legend_top, 92, 14, size=8.8, color=MUTED)

    years = ["2023", "2024", "2025", "ноя. 2026"]
    banks = [0.8, 1.8, 6.1, 8.4]
    apps = [0.1, 0.7, 2.8, 4.5]
    baseline = top + height - 26
    plot_top = top + 58
    plot_height = baseline - plot_top
    chart_left = left + padding + 8
    chart_width = width - 2 * padding - 16
    group_width = chart_width / len(years)
    bar_width = 13.0
    max_value = 9.0

    line = slide.Shapes.AddLine(left + padding, baseline, left + width - padding, baseline)
    line.Name = "DS.Bio.Chart.Baseline"
    line.Line.ForeColor.RGB = rgb("#D9D9D9")
    line.Line.Weight = 0.7

    for index, year in enumerate(years):
        center = chart_left + group_width * (index + 0.5)
        for series_name, value, color, offset in (
            ("Bank", banks[index], BLUE, -bar_width - 2),
            ("App", apps[index], ORANGE, 2),
        ):
            bar_height = max(2.0, plot_height * value / max_value)
            bar_left = center + offset
            bar_top = baseline - bar_height
            add_rect(slide, f"DS.Bio.Chart.{series_name}.{index}", bar_left, bar_top, bar_width, bar_height, color)
            label = str(value).replace(".", ",")
            add_text(slide, f"DS.Bio.Chart.{series_name}.Label.{index}", label, bar_left - 2, bar_top - 13, bar_width + 4, 12, size=8.3, color=MUTED, align=2)
        add_text(slide, f"DS.Bio.Chart.Year.{index}", year, center - group_width / 2, baseline + 5, group_width, 14, size=8.5, color=MUTED, align=2)


def render_results(slide, left: float, top: float, width: float, height: float) -> None:
    add_card(slide, "DS.Bio.Results.Card", left, top, width, height)
    padding = 18.0
    add_text(slide, "DS.Bio.Results.Title", "Результаты за 2025–2026 годы", left + padding, top + 16, width - 2 * padding, 18, size=12.0, medium=True, color=ACCENT)
    items = [
        "Клиентский путь сбора биометрии сокращен до 2 минут",
        "Запущена делегированная идентификация заемщиков МФО",
        "Реализована идентификация в МФО по изображению лица",
        "Запущено 15 сервисов: метро, подтверждение возраста, посадка на самолет и поезд",
        "Запущено мобильное приложение RuID",
        "Для покупки SIM-карт нерезидентам требуется биометрия",
    ]
    body = add_text(slide, "DS.Bio.Results.Items", "\r".join(items), left + padding, top + 47, width - 2 * padding, height - 60, size=9.7)
    body.TextFrame.Ruler.Levels(1).FirstMargin = 3.0
    body.TextFrame.Ruler.Levels(1).LeftMargin = 13.0
    for paragraph_index in range(1, len(items) + 1):
        paragraph = body.TextFrame.TextRange.Paragraphs(paragraph_index, 1)
        paragraph.ParagraphFormat.Bullet.Visible = -1
        paragraph.ParagraphFormat.Bullet.Type = 1
        paragraph.ParagraphFormat.Bullet.Character = 8226
        paragraph.ParagraphFormat.SpaceAfter = 4.0


def render_plans(slide, left: float, top: float, width: float, height: float) -> None:
    add_card(slide, "DS.Bio.Plans.Card", left, top, width, height, ACCENT)
    padding = 18.0
    add_text(slide, "DS.Bio.Plans.Title", "Планы на 2027 год", left + padding, top + 16, width - 2 * padding, 18, size=12.0, medium=True, color=WHITE)
    items = [
        "Запуск не менее 7 сервисов в рамках ДК ОНРФТ 2026–2028",
        "Регистрация биометрии в ЕБС через мобильные приложения банков",
        "Идентификация клиентов-физлиц посредством КБС",
    ]
    body = add_text(slide, "DS.Bio.Plans.Items", "\r".join(items), left + padding, top + 50, width - 2 * padding, height - 64, size=9.7, color=WHITE)
    body.TextFrame.Ruler.Levels(1).FirstMargin = 3.0
    body.TextFrame.Ruler.Levels(1).LeftMargin = 13.0
    for paragraph_index in range(1, len(items) + 1):
        paragraph = body.TextFrame.TextRange.Paragraphs(paragraph_index, 1)
        paragraph.ParagraphFormat.Bullet.Visible = -1
        paragraph.ParagraphFormat.Bullet.Type = 1
        paragraph.ParagraphFormat.Bullet.Character = 8226
        paragraph.ParagraphFormat.SpaceAfter = 8.0


def main() -> None:
    started = start_slide_rebuild(
        source_slide_number=5,
        design_index=1,
        layout_index=3,
        checkpoint_file=Path("output/checkpoints/onfrt-before-slide5-draft-v2-20261127.pptx"),
    )
    draft_number = started["draft_slide_number"]
    with active_powerpoint_app() as app:
        presentation = app.ActivePresentation
        slide = presentation.Slides.Item(draft_number)
        title = slide.Shapes.Title
        title.TextFrame2.TextRange.Text = "Единая биометрическая система"
        set_font(title.TextFrame2.TextRange, size=22.0, medium=True)

        # Remove the empty body placeholder while preserving the native title,
        # master footer, slide number and theme inheritance.
        for index in range(slide.Shapes.Count, 0, -1):
            shape = slide.Shapes.Item(index)
            if shape.Type == 14 and shape.Name != title.Name and not shape.TextFrame2.HasText:
                shape.Delete()

        frame_left, frame_top, frame_width, frame_height = 34.02, 169.2, 891.62, 317.18
        row_gap, column_gap = 12.0, 12.0
        top_height = 124.0
        bottom_top = frame_top + top_height + row_gap
        bottom_height = frame_height - top_height - row_gap

        bank_width = 330.0
        chart_left = frame_left + bank_width + column_gap
        chart_width = frame_width - bank_width - column_gap
        render_bank_kpis(slide, frame_left, frame_top, bank_width, top_height)
        render_samples_chart(slide, chart_left, frame_top, chart_width, top_height)

        plans_width = 296.0
        results_width = frame_width - plans_width - column_gap
        render_results(slide, frame_left, bottom_top, results_width, bottom_height)
        render_plans(slide, frame_left + results_width + column_gap, bottom_top, plans_width, bottom_height)

        presentation.Save()
        app.ActiveWindow.View.GotoSlide(draft_number)

    rendered = render_slide(draft_number, Path("output/work/slide5-draft-20261127.png"))
    audit = audit_presentation(slide_numbers=[draft_number])
    print(json.dumps({"started": started, "rendered": rendered, "audit": audit}, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
