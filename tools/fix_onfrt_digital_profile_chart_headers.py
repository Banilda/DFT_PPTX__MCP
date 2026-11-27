from __future__ import annotations

import json
from pathlib import Path

from pptx_engine.live_powerpoint import active_powerpoint_app, audit_presentation, render_slide, save_checkpoint
from rebuild_onfrt_biometrics_slide import BLUE, FONT_LIGHT, MUTED, add_rect, add_text


def add_header_legend(slide, prefix: str, card_left: float, card_top: float, card_width: float) -> None:
    legend_top = card_top + 16.0
    first_left = card_left + card_width - 126.0
    add_rect(slide, f"{prefix}.Legend.2024.Swatch", first_left, legend_top + 2, 6, 6, MUTED)
    add_text(slide, f"{prefix}.Legend.2024.Text", "2024", first_left + 9, legend_top, 31, 11, size=8.5, color=MUTED)
    second_left = first_left + 52.0
    add_rect(slide, f"{prefix}.Legend.2026.Swatch", second_left, legend_top + 2, 6, 6, BLUE)
    add_text(slide, f"{prefix}.Legend.2026.Text", "ноя. 2026", second_left + 9, legend_top, 58, 11, size=8.5, color=MUTED)


def main() -> None:
    checkpoint = save_checkpoint(Path("output/checkpoints/onfrt-before-slide6-chart-header-fix-20261127.pptx"))
    with active_powerpoint_app() as app:
        presentation = app.ActivePresentation
        slide = presentation.Slides.Item(7)
        assert int(slide.SlideID) == 289, f"Unexpected draft slide id: {slide.SlideID}"

        for index in range(slide.Shapes.Count, 0, -1):
            name = str(slide.Shapes.Item(index).Name)
            if ".Legend." in name and name.startswith("DS.Profile."):
                slide.Shapes.Item(index).Delete()

        for prefix, short_title in (
            ("DS.Profile.FL", "Физические лица"),
            ("DS.Profile.UL", "Юридические лица"),
        ):
            card = slide.Shapes.Item(f"{prefix}.Card")
            title = slide.Shapes.Item(f"{prefix}.Title")
            title.TextFrame2.TextRange.Text = short_title
            title.Width = 150.0

            chart_shape = slide.Shapes.Item(f"{prefix}.Native")
            chart_shape.Top = float(card.Top) + 38.0
            chart_shape.Height = float(card.Height) - 46.0
            chart = chart_shape.Chart
            chart.HasLegend = False
            chart.PlotArea.Left = 5
            chart.PlotArea.Top = 2
            chart.PlotArea.Width = float(chart_shape.Width) - 15
            chart.PlotArea.Height = float(chart_shape.Height) - 8
            chart.Refresh()

            add_header_legend(slide, prefix, float(card.Left), float(card.Top), float(card.Width))

        presentation.Save()
        app.ActiveWindow.View.GotoSlide(7)

    rendered = render_slide(7, Path("output/work/slide6-draft-chart-headers-fixed-20261127.png"))
    audit = audit_presentation(slide_numbers=[7])
    print(json.dumps({"checkpoint": checkpoint, "rendered": rendered, "audit": audit}, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
