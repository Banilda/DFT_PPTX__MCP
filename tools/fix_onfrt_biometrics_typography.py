from __future__ import annotations

import json
from pathlib import Path

from pptx_engine.live_powerpoint import active_powerpoint_app, audit_presentation, render_slide, save_checkpoint
from rebuild_onfrt_biometrics_slide import ACCENT, BLACK, WHITE, add_text, set_font


def apply_bullets(shape, count: int, *, color: int = BLACK, space_after: float = 6.0) -> None:
    set_font(shape.TextFrame2.TextRange, size=12.0, color=color)
    shape.TextFrame.Ruler.Levels(1).FirstMargin = 3.0
    shape.TextFrame.Ruler.Levels(1).LeftMargin = 13.0
    for paragraph_index in range(1, count + 1):
        paragraph = shape.TextFrame.TextRange.Paragraphs(paragraph_index, 1)
        paragraph.ParagraphFormat.Bullet.Visible = -1
        paragraph.ParagraphFormat.Bullet.Type = 1
        paragraph.ParagraphFormat.Bullet.Character = 8226
        paragraph.ParagraphFormat.SpaceAfter = space_after


def main() -> None:
    checkpoint = save_checkpoint(Path("output/checkpoints/onfrt-before-slide5-typography-fix-20261127.pptx"))
    with active_powerpoint_app() as app:
        presentation = app.ActivePresentation
        slide = presentation.Slides.Item(6)
        assert int(slide.SlideID) == 288, f"Unexpected draft slide id: {slide.SlideID}"

        # Card headings use the design-system subheading token.
        for name in (
            "DS.Bio.Bank.Title",
            "DS.Bio.Chart.Title",
            "DS.Bio.Results.Title",
            "DS.Bio.Plans.Title",
        ):
            shape = slide.Shapes.Item(name)
            set_font(
                shape.TextFrame2.TextRange,
                size=14.0,
                medium=True,
                color=WHITE if name == "DS.Bio.Plans.Title" else (ACCENT if name == "DS.Bio.Results.Title" else BLACK),
            )

        # KPI descriptive labels are body copy, not captions.
        for index in range(3):
            set_font(slide.Shapes.Item(f"DS.Bio.Bank.Label.{index}").TextFrame2.TextRange, size=12.0)

        # Give the plans card more fill width so 11.5 pt copy wraps naturally.
        results_left = 34.02
        plans_width = 330.0
        gap = 12.0
        frame_right = 34.02 + 891.62
        plans_left = frame_right - plans_width
        results_width = plans_left - gap - results_left

        results_card = slide.Shapes.Item("DS.Bio.Results.Card")
        results_card.Width = results_width
        results_title = slide.Shapes.Item("DS.Bio.Results.Title")
        results_title.Width = results_width - 36.0

        plans_card = slide.Shapes.Item("DS.Bio.Plans.Card")
        plans_card.Left = plans_left
        plans_card.Width = plans_width
        plans_title = slide.Shapes.Item("DS.Bio.Plans.Title")
        plans_title.Left = plans_left + 18.0
        plans_title.Width = plans_width - 36.0
        plans_items = slide.Shapes.Item("DS.Bio.Plans.Items")
        plans_items.Left = plans_left + 18.0
        plans_items.Width = plans_width - 36.0
        apply_bullets(plans_items, 3, color=WHITE, space_after=8.0)

        # Replace the compressed result list with two fill columns at 11.5 pt.
        slide.Shapes.Item("DS.Bio.Results.Items").Delete()
        padding = 18.0
        inner_gap = 14.0
        column_width = (results_width - 2 * padding - inner_gap) / 2
        body_top = float(results_card.Top) + 49.0
        body_height = float(results_card.Height) - 62.0
        left_items = [
            "Клиентский путь сбора биометрии сокращен до 2 минут",
            "Запущена делегированная идентификация заемщиков МФО",
            "Реализована идентификация в МФО по изображению лица",
        ]
        right_items = [
            "Запущено 15 сервисов: метро, подтверждение возраста, посадка на самолет и поезд",
            "Запущено мобильное приложение RuID",
            "Для покупки SIM-карт нерезидентам требуется биометрия",
        ]
        left_body = add_text(
            slide,
            "DS.Bio.Results.Items.Left",
            "\r".join(left_items),
            results_left + padding,
            body_top,
            column_width,
            body_height,
            size=12.0,
        )
        right_body = add_text(
            slide,
            "DS.Bio.Results.Items.Right",
            "\r".join(right_items),
            results_left + padding + column_width + inner_gap,
            body_top,
            column_width,
            body_height,
            size=12.0,
        )
        apply_bullets(left_body, 3)
        apply_bullets(right_body, 3)

        presentation.Save()
        app.ActiveWindow.View.GotoSlide(6)

    rendered = render_slide(6, Path("output/work/slide5-draft-typography-fixed-20261127.png"))
    audit = audit_presentation(slide_numbers=[6])
    print(json.dumps({"checkpoint": checkpoint, "rendered": rendered, "audit": audit}, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
