from __future__ import annotations

import json
from pathlib import Path

from pptx_engine.live_powerpoint import active_powerpoint_app, audit_presentation, render_slide, save_checkpoint
from rebuild_onfrt_biometrics_slide import FONT_LIGHT, MUTED, ORANGE, BLUE


XL_COLUMN_CLUSTERED = 51
XL_CATEGORY = 1
XL_VALUE = 2
XL_LEGEND_POSITION_TOP = -4160
XL_TICK_LABEL_POSITION_NONE = -4142
MSO_FALSE = 0


def main() -> None:
    checkpoint = save_checkpoint(Path("output/checkpoints/onfrt-before-slide5-native-chart-v5-20261127.pptx"))

    with active_powerpoint_app() as app:
        presentation = app.ActivePresentation
        slide = presentation.Slides.Item(6)
        assert int(slide.SlideID) == 288, f"Unexpected draft slide id: {slide.SlideID}"

        # Remove only the manually drawn chart internals. The card and its
        # external heading remain part of the slide composition.
        keep = {"DS.Bio.Chart.Card", "DS.Bio.Chart.Title"}
        for index in range(slide.Shapes.Count, 0, -1):
            shape = slide.Shapes.Item(index)
            name = str(shape.Name)
            if name.startswith("DS.Bio.Chart.") and name not in keep:
                shape.Delete()

        left, top, width, height = 388.0, 183.2, 525.5, 101.0
        chart_shape = slide.Shapes.AddChart2(201, XL_COLUMN_CLUSTERED, left, top, width, height, -1)
        chart_shape.Name = "DS.Bio.Chart.Native"
        chart = chart_shape.Chart

        chart.ChartData.Activate()
        workbook = chart.ChartData.Workbook
        worksheet = workbook.Worksheets(1)
        worksheet.Cells.Clear()
        values = [
            ["Период", "в банках", "в приложении"],
            ["2023", 0.8, 0.1],
            ["2024", 1.8, 0.7],
            ["2025", 6.1, 2.8],
            ["ноя. 2026", 8.4, 4.5],
        ]
        for row_index, row in enumerate(values, start=1):
            for column_index, value in enumerate(row, start=1):
                worksheet.Cells(row_index, column_index).Value = value
        while chart.SeriesCollection().Count:
            chart.SeriesCollection(1).Delete()
        sheet = str(worksheet.Name).replace("'", "''")
        bank_series = chart.SeriesCollection().NewSeries()
        bank_series.Formula = f"=SERIES('{sheet}'!$B$1,'{sheet}'!$A$2:$A$5,'{sheet}'!$B$2:$B$5,1)"
        app_series = chart.SeriesCollection().NewSeries()
        app_series.Formula = f"=SERIES('{sheet}'!$C$1,'{sheet}'!$A$2:$A$5,'{sheet}'!$C$2:$C$5,2)"

        chart.HasTitle = False
        chart.HasLegend = True
        chart.Legend.Position = XL_LEGEND_POSITION_TOP
        chart.Legend.IncludeInLayout = False
        chart.Legend.Left = 155
        chart.Legend.Top = 1
        chart.Legend.Width = 210
        chart.Legend.Height = 16
        chart.Legend.Format.TextFrame2.TextRange.Font.Name = FONT_LIGHT
        chart.Legend.Format.TextFrame2.TextRange.Font.NameComplexScript = FONT_LIGHT
        chart.Legend.Format.TextFrame2.TextRange.Font.Size = 9
        chart.Legend.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = MUTED

        chart.ChartArea.Format.Fill.Visible = MSO_FALSE
        chart.ChartArea.Format.Line.Visible = MSO_FALSE
        chart.PlotArea.Format.Fill.Visible = MSO_FALSE
        chart.PlotArea.Format.Line.Visible = MSO_FALSE
        chart.PlotArea.Left = 8
        chart.PlotArea.Top = 25
        chart.PlotArea.Width = 505
        chart.PlotArea.Height = 70

        category_axis = chart.Axes(XL_CATEGORY)
        category_axis.TickLabels.Font.Name = FONT_LIGHT
        category_axis.TickLabels.Font.Size = 9
        category_axis.TickLabels.Font.Color = MUTED
        category_axis.Format.Line.ForeColor.RGB = MUTED
        category_axis.Format.Line.Transparency = 0.65
        category_axis.Format.Line.Weight = 0.75

        value_axis = chart.Axes(XL_VALUE)
        value_axis.MinimumScale = 0
        value_axis.MaximumScale = 9
        value_axis.HasMajorGridlines = False
        value_axis.TickLabelPosition = XL_TICK_LABEL_POSITION_NONE
        value_axis.Format.Line.Visible = MSO_FALSE

        for series_index, color in ((1, BLUE), (2, ORANGE)):
            series = chart.SeriesCollection(series_index)
            series.Format.Fill.Solid()
            series.Format.Fill.ForeColor.RGB = color
            series.Format.Line.Visible = MSO_FALSE
            series.ApplyDataLabels()
            labels = series.DataLabels()
            labels.ShowValue = True
            labels.ShowLegendKey = False
            labels.Position = 2  # xlLabelPositionOutsideEnd
            labels.NumberFormatLocal = "0,0"
            labels.Font.Name = FONT_LIGHT
            labels.Font.Size = 9
            labels.Font.Color = MUTED

        chart.ChartGroups(1).GapWidth = 90
        chart.ChartGroups(1).Overlap = 0
        chart.Refresh()
        workbook.Close(True)

        presentation.Save()
        app.ActiveWindow.View.GotoSlide(6)

    rendered = render_slide(6, Path("output/work/slide5-draft-native-chart-20261127.png"))
    audit = audit_presentation(slide_numbers=[6])
    print(json.dumps({"checkpoint": checkpoint, "rendered": rendered, "audit": audit}, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
