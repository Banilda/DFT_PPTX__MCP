from __future__ import annotations

import json
from pathlib import Path

from pptx_engine.live_powerpoint import active_powerpoint_app, audit_presentation, render_slide
from rebuild_onfrt_biometrics_slide import (
    ACCENT,
    BLACK,
    BLUE,
    GRAY,
    MUTED,
    ORANGE,
    WHITE,
    add_card,
    add_text,
    rgb,
    set_font,
)


XL_BAR_STACKED_100 = 59
XL_CATEGORY = 1
XL_VALUE = 2
MSO_FALSE = 0


def delete_prefix(slide, prefix: str) -> None:
    for index in range(slide.Shapes.Count, 0, -1):
        shape = slide.Shapes.Item(index)
        if shape.Name.startswith(prefix):
            shape.Delete()


def add_native_ai_distribution(slide) -> None:
    delete_prefix(slide, "DS.AI.Status")
    left, top, width = 34.02, 390.0, 891.62
    add_text(slide, "DS.AI.Distribution.Title", "Текущий уровень внедрения ИИ", left, top, width, 18, size=12.0, medium=True)

    chart_shape = slide.Shapes.AddChart2(201, XL_BAR_STACKED_100, left, top + 24, width, 47, -1)
    chart_shape.Name = "DS.AI.Distribution.NativeChart"
    chart = chart_shape.Chart
    chart.ChartData.Activate()
    workbook = chart.ChartData.Workbook
    worksheet = workbook.Worksheets(1)
    worksheet.Cells.Clear()
    values = [
        ["Уровень", "Используют постоянно", "Пилотируют", "Тестируют", "Не планируют"],
        ["ИИ", 21, 15, 29, 35],
    ]
    for row_index, row in enumerate(values, start=1):
        for column_index, value in enumerate(row, start=1):
            worksheet.Cells(row_index, column_index).Value = value

    while chart.SeriesCollection().Count:
        chart.SeriesCollection(1).Delete()
    sheet = str(worksheet.Name).replace("'", "''")
    colors = [ACCENT, BLUE, ORANGE, GRAY]
    label_colors = [WHITE, WHITE, BLACK, BLACK]
    for index in range(1, 5):
        series = chart.SeriesCollection().NewSeries()
        column = chr(ord("A") + index)
        series.Formula = f"=SERIES('{sheet}'!${column}$1,'{sheet}'!$A$2,'{sheet}'!${column}$2,1)"
        series.Format.Fill.Solid()
        series.Format.Fill.ForeColor.RGB = colors[index - 1]
        series.Format.Line.Visible = MSO_FALSE
        series.ApplyDataLabels()
        labels = series.DataLabels()
        labels.ShowValue = True
        labels.ShowSeriesName = False
        labels.ShowCategoryName = False
        labels.Position = -4108  # xlLabelPositionCenter
        labels.NumberFormat = '0"%"'
        labels.Font.Name = "CB_Stem Medium"
        labels.Font.Size = 10
        labels.Font.Color = label_colors[index - 1]

    chart.HasTitle = False
    chart.HasLegend = False
    chart.ChartArea.Format.Fill.Visible = MSO_FALSE
    chart.ChartArea.Format.Line.Visible = MSO_FALSE
    chart.PlotArea.Format.Fill.Visible = MSO_FALSE
    chart.PlotArea.Format.Line.Visible = MSO_FALSE
    try:
        chart.Axes(XL_CATEGORY).Delete()
        chart.Axes(XL_VALUE).Delete()
    except Exception:
        pass
    chart.ChartGroups(1).GapWidth = 0
    chart.ChartGroups(1).Overlap = 100
    chart.Refresh()
    workbook.Close(True)

    labels = ["используют постоянно", "пилотируют", "тестируют", "не планируют"]
    values_pct = [21, 15, 29, 35]
    cursor = left
    for index, (label, value) in enumerate(zip(labels, values_pct)):
        segment_width = width * value / 100
        add_text(slide, f"DS.AI.Distribution.Label.{index}", label, cursor + 4, top + 75, segment_width - 8, 18, size=10.0, color=MUTED, align=2)
        cursor += segment_width


def table_shapes(presentation):
    for slide_number in (18, 20):
        slide = presentation.Slides.Item(slide_number)
        for index in range(1, slide.Shapes.Count + 1):
            shape = slide.Shapes.Item(index)
            if shape.HasTable:
                yield slide_number, shape


def apply_neutral_table(shape) -> None:
    table = shape.Table
    border_color = rgb("#D5DADD")
    for row in range(1, table.Rows.Count + 1):
        for col in range(1, table.Columns.Count + 1):
            cell = table.Cell(row, col).Shape
            cell.Fill.Solid()
            cell.Fill.ForeColor.RGB = GRAY if row == 1 else WHITE
            cell.TextFrame2.MarginLeft = cell.TextFrame2.MarginRight = 7
            cell.TextFrame2.MarginTop = cell.TextFrame2.MarginBottom = 5
            set_font(cell.TextFrame2.TextRange, size=10.0, medium=(row == 1), color=BLACK)
            for border_index in (1, 2, 3, 4):
                try:
                    border = table.Cell(row, col).Borders.Item(border_index)
                    border.Visible = -1
                    border.ForeColor.RGB = border_color
                    border.Weight = 0.75
                except Exception:
                    pass


def rebuild_status_bento(slide) -> None:
    delete_prefix(slide, "DS.Status")
    left, top, width, height = 34.02, 169.2, 891.62, 317.18
    gap = 12.0
    hero_width = 525.0
    side_left = left + hero_width + gap
    side_width = width - hero_width - gap

    add_card(slide, "DS.StatusBento.Hero.Card", left, top, hero_width, height, ACCENT)
    add_text(slide, "DS.StatusBento.Hero.Eyebrow", "ВЫПОЛНЕНО", left + 24, top + 24, hero_width - 48, 18, size=12.0, medium=True, color=WHITE)
    add_text(slide, "DS.StatusBento.Hero.Value", "XX", left + 24, top + 63, hero_width - 48, 48, size=28.0, medium=True, color=WHITE)
    add_text(slide, "DS.StatusBento.Hero.Label", "мероприятий дорожной карты завершено", left + 24, top + 118, hero_width - 48, 48, size=18.0, medium=True, color=WHITE)
    add_text(slide, "DS.StatusBento.Hero.Note", "Замените XX на подтвержденное значение — композиция автоматически сохраняет иерархию.", left + 24, top + height - 66, hero_width - 48, 40, size=10.0, color=WHITE)

    cards = [
        ("В процессе реализации", "XX", BLUE, WHITE),
        ("Не начато", "XX", GRAY, BLACK),
        ("Исключено / отменено", "XX", MUTED, WHITE),
    ]
    card_height = (height - 2 * gap) / 3
    for index, (label, value, fill, color) in enumerate(cards):
        y = top + index * (card_height + gap)
        add_card(slide, f"DS.StatusBento.Side.{index}.Card", side_left, y, side_width, card_height, fill)
        add_text(slide, f"DS.StatusBento.Side.{index}.Label", label, side_left + 18, y + 17, side_width - 112, 24, size=12.0, medium=True, color=color)
        add_text(slide, f"DS.StatusBento.Side.{index}.Value", value, side_left + side_width - 88, y + 14, 70, 30, size=24.0, medium=True, color=color, align=2)


def main() -> None:
    with active_powerpoint_app() as app:
        presentation = app.ActivePresentation
        add_native_ai_distribution(presentation.Slides.Item(8))
        for _, table in table_shapes(presentation):
            apply_neutral_table(table)
        rebuild_status_bento(presentation.Slides.Item(22))
        presentation.Save()
        app.ActiveWindow.View.GotoSlide(8)

    output_dir = Path("output/onfrt-professional/final-previews-20261127")
    rendered = [render_slide(number, output_dir / f"slide-{number:02d}.png") for number in (8, 18, 20, 22)]
    audit = audit_presentation(slide_numbers=[8, 18, 20, 22])
    print(json.dumps({"rendered": rendered, "audit": audit}, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
