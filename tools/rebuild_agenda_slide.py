from __future__ import annotations

import json
from pathlib import Path

from pptx_engine.live_powerpoint import (
    _checkpoint_presentation,
    active_powerpoint_app,
    start_slide_rebuild,
)


def main() -> None:
    started = start_slide_rebuild(
        2,
        1,
        3,
        Path("output/checkpoints/onfrt-before-slide2-draft-20261126.pptx"),
    )
    draft_number = started["draft_slide_number"]

    with active_powerpoint_app() as app:
        presentation = app.ActivePresentation
        slide = presentation.Slides.Item(draft_number)
        _checkpoint_presentation(
            presentation,
            Path("output/checkpoints/onfrt-before-slide2-content-20261126.pptx"),
        )

        # Retain the native title placeholder and remove unused content placeholders.
        for index in range(slide.Shapes.Count, 0, -1):
            shape = slide.Shapes.Item(index)
            if int(shape.Type) == 14 and int(shape.PlaceholderFormat.Type) != 1:
                shape.Delete()

        title = next(
            slide.Shapes.Item(index)
            for index in range(1, slide.Shapes.Count + 1)
            if int(slide.Shapes.Item(index).Type) == 14
            and int(slide.Shapes.Item(index).PlaceholderFormat.Type) == 1
        )
        title.TextFrame2.TextRange.Text = "Содержание"
        title.Name = "DS.Title"

        # All geometry is derived from the CB DFT frame and equal-fill rows.
        left, right, top = 34.02, 925.64, 145.0
        width = right - left
        accent = 0xBB8800  # PowerPoint BGR for CB DFT #0088BB.
        surface = 0xF2F2F2
        text = 0x000000

        def rectangle(name: str, x: float, y: float, w: float, h: float):
            shape = slide.Shapes.AddShape(5, x, y, w, h)
            shape.Name = name
            shape.Fill.Solid()
            shape.Fill.ForeColor.RGB = surface
            shape.Line.Visible = 0
            shape.Shadow.Visible = 0
            return shape

        def label(
            name: str,
            x: float,
            y: float,
            w: float,
            h: float,
            value: str,
            size: float = 13,
            bold: bool = False,
            color: int = text,
        ):
            shape = slide.Shapes.AddTextbox(1, x, y, w, h)
            shape.Name = name
            frame = shape.TextFrame2
            frame.MarginLeft = 0
            frame.MarginRight = 0
            frame.MarginTop = 0
            frame.MarginBottom = 0
            frame.WordWrap = -1
            frame.AutoSize = 0
            frame.TextRange.Text = value
            font = frame.TextRange.Font
            font.Name = "CB Stem Medium" if bold else "CB Stem Light"
            font.NameComplexScript = font.Name
            font.Size = size
            font.Bold = -1 if bold else 0
            font.Fill.ForeColor.RGB = color
            shape.Left, shape.Top, shape.Width, shape.Height = x, y, w, h
            return shape

        # Expanded section: fill width, with a two-column list that hugs content.
        rectangle("DS.Agenda.01.Card", left, top, width, 188)
        label("DS.Agenda.01.Number", left + 18, top + 16, 54, 32, "01", 25, True, accent)
        label(
            "DS.Agenda.01.Title",
            left + 82,
            top + 17,
            width - 100,
            30,
            "Итоги реализации ОНРФТ в 2025–2026 годах",
            17,
            True,
        )
        gap = 24
        inner_left = left + 82
        inner_width = width - 104
        column_width = (inner_width - gap) / 2
        label(
            "DS.Agenda.01.ListA",
            inner_left,
            top + 62,
            column_width,
            106,
            "• Развитие регулирования\n"
            "• Развитие платежной и цифровой инфраструктуры\n"
            "• Развитие SupTech и RegTech",
            12.5,
        )
        label(
            "DS.Agenda.01.ListB",
            inner_left + column_width + gap,
            top + 62,
            column_width,
            106,
            "• Безопасное внедрение финансовых технологий\n"
            "• Международное взаимодействие",
            12.5,
        )

        # Second row: two equal fill cards.
        row_y = top + 202
        row_gap = 14
        card_width = (width - row_gap) / 2
        card_height = 120
        rectangle("DS.Agenda.02.Card", left, row_y, card_width, card_height)
        label("DS.Agenda.02.Number", left + 18, row_y + 17, 54, 30, "02", 23, True, accent)
        label(
            "DS.Agenda.02.Title",
            left + 82,
            row_y + 17,
            card_width - 104,
            78,
            "Риски реализации ОНРФТ и меры по их снижению",
            15,
            True,
        )

        second_left = left + card_width + row_gap
        rectangle("DS.Agenda.03.Card", second_left, row_y, card_width, card_height)
        label("DS.Agenda.03.Number", second_left + 18, row_y + 17, 54, 30, "03", 23, True, accent)
        label(
            "DS.Agenda.03.Title",
            second_left + 82,
            row_y + 17,
            card_width - 104,
            82,
            "Индикаторы состояния и развития финансовых технологий",
            15,
            True,
        )

        print(
            json.dumps(
                {
                    "started": started,
                    "draft_slide_number": draft_number,
                    "shape_count": slide.Shapes.Count,
                },
                ensure_ascii=False,
                indent=2,
            )
        )


if __name__ == "__main__":
    main()
