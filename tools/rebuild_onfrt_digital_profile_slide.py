from __future__ import annotations

import json
from pathlib import Path

from pptx_engine.live_powerpoint import (
    active_powerpoint_app,
    audit_presentation,
    render_slide,
    start_slide_rebuild,
)
from rebuild_onfrt_biometrics_slide import (
    ACCENT,
    BLACK,
    BLUE,
    FONT_LIGHT,
    GRAY,
    MUTED,
    WHITE,
    add_card,
    add_rect,
    add_text,
    set_font,
)


XL_COLUMN_CLUSTERED = 51
XL_CATEGORY = 1
XL_VALUE = 2
XL_LEGEND_POSITION_TOP = -4160
XL_TICK_LABEL_POSITION_NONE = -4142
MSO_FALSE = 0


def add_bullets(shape, count: int, *, color: int = BLACK, space_after: float = 7.0) -> None:
    set_font(shape.TextFrame2.TextRange, size=12.0, color=color)
    shape.TextFrame.Ruler.Levels(1).FirstMargin = 3.0
    shape.TextFrame.Ruler.Levels(1).LeftMargin = 13.0
    for index in range(1, count + 1):
        paragraph = shape.TextFrame.TextRange.Paragraphs(index, 1)
        paragraph.ParagraphFormat.Bullet.Visible = -1
        paragraph.ParagraphFormat.Bullet.Type = 1
        paragraph.ParagraphFormat.Bullet.Character = 8226
        paragraph.ParagraphFormat.SpaceAfter = space_after


def add_native_comparison_chart(
    slide,
    *,
    prefix: str,
    title: str,
    left: float,
    top: float,
    width: float,
    height: float,
    earlier: tuple[int, int],
    current: tuple[int, int],
    maximum: int,
) -> None:
    add_card(slide, f"{prefix}.Card", left, top, width, height, GRAY)
    add_text(slide, f"{prefix}.Title", title, left + 18, top + 14, width - 36, 18, size=14.0, medium=True)

    chart_shape = slide.Shapes.AddChart2(201, XL_COLUMN_CLUSTERED, left + 10, top + 38, width - 20, height - 46, -1)
    chart_shape.Name = f"{prefix}.Native"
    chart = chart_shape.Chart
    chart.ChartData.Activate()
    workbook = chart.ChartData.Workbook
    worksheet = workbook.Worksheets(1)
    worksheet.Cells.Clear()
    values = [
        ["Показатель", "2024", "ноя. 2026"],
        ["Организации", earlier[0], current[0]],
        ["Виды сведений", earlier[1], current[1]],
    ]
    for row_index, row in enumerate(values, start=1):
        for column_index, value in enumerate(row, start=1):
            worksheet.Cells(row_index, column_index).Value = value

    while chart.SeriesCollection().Count:
        chart.SeriesCollection(1).Delete()
    sheet = str(worksheet.Name).replace("'", "''")
    first = chart.SeriesCollection().NewSeries()
    first.Formula = f"=SERIES('{sheet}'!$B$1,'{sheet}'!$A$2:$A$3,'{sheet}'!$B$2:$B$3,1)"
    second = chart.SeriesCollection().NewSeries()
    second.Formula = f"=SERIES('{sheet}'!$C$1,'{sheet}'!$A$2:$A$3,'{sheet}'!$C$2:$C$3,2)"

    chart.HasTitle = False
    chart.HasLegend = False

    legend_top = top + 16.0
    legend_left = left + width - 126.0
    add_rect(slide, f"{prefix}.Legend.2024.Swatch", legend_left, legend_top + 2, 6, 6, MUTED)
    add_text(slide, f"{prefix}.Legend.2024.Text", "2024", legend_left + 9, legend_top, 31, 11, size=8.5, color=MUTED)
    current_left = legend_left + 52.0
    add_rect(slide, f"{prefix}.Legend.2026.Swatch", current_left, legend_top + 2, 6, 6, BLUE)
    add_text(slide, f"{prefix}.Legend.2026.Text", "ноя. 2026", current_left + 9, legend_top, 58, 11, size=8.5, color=MUTED)

    chart.ChartArea.Format.Fill.Visible = MSO_FALSE
    chart.ChartArea.Format.Line.Visible = MSO_FALSE
    chart.PlotArea.Format.Fill.Visible = MSO_FALSE
    chart.PlotArea.Format.Line.Visible = MSO_FALSE
    chart.PlotArea.Left = 5
    chart.PlotArea.Top = 2
    chart.PlotArea.Width = width - 35
    chart.PlotArea.Height = height - 54

    category_axis = chart.Axes(XL_CATEGORY)
    category_axis.TickLabels.Font.Name = FONT_LIGHT
    category_axis.TickLabels.Font.Size = 8.5
    category_axis.TickLabels.Font.Color = MUTED
    category_axis.Format.Line.ForeColor.RGB = MUTED
    category_axis.Format.Line.Transparency = 0.65
    category_axis.Format.Line.Weight = 0.75

    value_axis = chart.Axes(XL_VALUE)
    value_axis.MinimumScale = 0
    value_axis.MaximumScale = maximum
    value_axis.HasMajorGridlines = False
    value_axis.TickLabelPosition = XL_TICK_LABEL_POSITION_NONE
    value_axis.Format.Line.Visible = MSO_FALSE

    for series_index, color in ((1, MUTED), (2, BLUE)):
        series = chart.SeriesCollection(series_index)
        series.Format.Fill.Solid()
        series.Format.Fill.ForeColor.RGB = color
        series.Format.Line.Visible = MSO_FALSE
        series.ApplyDataLabels()
        labels = series.DataLabels()
        labels.ShowValue = True
        labels.ShowLegendKey = False
        labels.Position = 2
        labels.NumberFormatLocal = "0"
        labels.Font.Name = FONT_LIGHT
        labels.Font.Size = 8.5
        labels.Font.Color = MUTED

    chart.ChartGroups(1).GapWidth = 75
    chart.ChartGroups(1).Overlap = 0
    chart.Refresh()
    workbook.Close(True)
    slide.Shapes.Item(f"{prefix}.Title").ZOrder(0)


def add_kpi_card(slide, left: float, top: float, width: float, height: float) -> None:
    add_card(slide, "DS.Profile.KPI.Card", left, top, width, height, ACCENT)
    add_text(slide, "DS.Profile.KPI.Eyebrow", "Более", left + 18, top + 16, width - 36, 17, size=12.0, medium=True, color=WHITE)
    add_text(slide, "DS.Profile.KPI.Value", "282 млн", left + 18, top + 38, width - 36, 42, size=31.0, medium=True, color=WHITE)
    add_text(slide, "DS.Profile.KPI.Label", "согласий выдано гражданами", left + 18, top + 89, width - 36, 30, size=12.0, color=WHITE)


def main() -> None:
    started = start_slide_rebuild(
        source_slide_number=6,
        design_index=1,
        layout_index=3,
        checkpoint_file=Path("output/checkpoints/onfrt-before-slide6-draft-20261127.pptx"),
    )
    draft_number = started["draft_slide_number"]

    with active_powerpoint_app() as app:
        presentation = app.ActivePresentation
        slide = presentation.Slides.Item(draft_number)
        title = slide.Shapes.Title
        title.TextFrame2.TextRange.Text = "Цифровой профиль"
        set_font(title.TextFrame2.TextRange, size=22.0, medium=True)
        for index in range(slide.Shapes.Count, 0, -1):
            shape = slide.Shapes.Item(index)
            if shape.Type == 14 and shape.Name != title.Name and not shape.TextFrame2.HasText:
                shape.Delete()

        frame_left, frame_top, frame_width, frame_height = 34.02, 169.2, 891.62, 317.18
        gap = 12.0
        top_height = 132.0
        kpi_width = 250.0
        chart_width = (frame_width - kpi_width - 2 * gap) / 2
        chart2_left = frame_left + chart_width + gap
        kpi_left = chart2_left + chart_width + gap

        add_native_comparison_chart(
            slide,
            prefix="DS.Profile.FL",
            title="Физические лица",
            left=frame_left,
            top=frame_top,
            width=chart_width,
            height=top_height,
            earlier=(163, 39),
            current=(204, 42),
            maximum=220,
        )
        add_native_comparison_chart(
            slide,
            prefix="DS.Profile.UL",
            title="Юридические лица",
            left=chart2_left,
            top=frame_top,
            width=chart_width,
            height=top_height,
            earlier=(6, 14),
            current=(6, 19),
            maximum=22,
        )
        add_kpi_card(slide, kpi_left, frame_top, kpi_width, top_height)

        bottom_top = frame_top + top_height + gap
        bottom_height = frame_height - top_height - gap
        plans_width = 330.0
        results_width = frame_width - plans_width - gap
        plans_left = frame_left + results_width + gap

        results_card = add_card(slide, "DS.Profile.Results.Card", frame_left, bottom_top, results_width, bottom_height, GRAY)
        add_text(slide, "DS.Profile.Results.Title", "Результаты за 2025–2026 годы", frame_left + 18, bottom_top + 16, results_width - 36, 18, size=14.0, medium=True, color=ACCENT)
        left_items = [
            "Актуальные сведения о доходах передаются банкам и МФО не более чем за 1 минуту",
            "Подключены КПК, СКПК, ломбарды и организаторы торговли",
        ]
        right_items = [
            "В ПП РФ № 710 включены 13 новых видов сведений",
            "Восстановлен REST API и скорректированы сроки согласий",
            "Копии учредительных документов выведены в ЦП ЮЛ",
        ]
        inner_gap = 14.0
        column_width = (results_width - 36 - inner_gap) / 2
        body_top = bottom_top + 49
        body_height = bottom_height - 62
        body_left = add_text(slide, "DS.Profile.Results.Left", "\r".join(left_items), frame_left + 18, body_top, column_width, body_height, size=12.0)
        body_right = add_text(slide, "DS.Profile.Results.Right", "\r".join(right_items), frame_left + 18 + column_width + inner_gap, body_top, column_width, body_height, size=12.0)
        add_bullets(body_left, len(left_items))
        add_bullets(body_right, len(right_items), space_after=5.0)

        add_card(slide, "DS.Profile.Plans.Card", plans_left, bottom_top, plans_width, bottom_height, ACCENT)
        add_text(slide, "DS.Profile.Plans.Title", "Планы на постоянной основе", plans_left + 18, bottom_top + 16, plans_width - 36, 18, size=14.0, medium=True, color=WHITE)
        plans = [
            "Расширение перечня видов сведений в цифровом профиле",
            "Подключение новых участников и вывод сведений в ЦП ФЛ и ЮЛ",
        ]
        plans_body = add_text(slide, "DS.Profile.Plans.Items", "\r".join(plans), plans_left + 18, body_top, plans_width - 36, body_height, size=12.0, color=WHITE)
        add_bullets(plans_body, len(plans), color=WHITE, space_after=12.0)

        presentation.Save()
        app.ActiveWindow.View.GotoSlide(draft_number)

    rendered = render_slide(draft_number, Path("output/work/slide6-draft-20261127.png"))
    audit = audit_presentation(slide_numbers=[draft_number])
    print(json.dumps({"started": started, "rendered": rendered, "audit": audit}, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
