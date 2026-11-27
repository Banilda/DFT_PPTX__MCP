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
    FONT_LIGHT,
    GRAY,
    MUTED,
    WHITE,
    add_card,
    add_rect,
    add_text,
    set_font,
)


def add_bullets(shape, count: int, *, color: int = BLACK, space_after: float = 8.0) -> None:
    text_range = shape.TextFrame2.TextRange
    set_font(text_range, size=12.0, color=color)
    text_range.ParagraphFormat.SpaceWithin = 1.0
    shape.TextFrame.Ruler.Levels(1).FirstMargin = 2.0
    shape.TextFrame.Ruler.Levels(1).LeftMargin = 14.0
    for index in range(1, count + 1):
        paragraph = shape.TextFrame.TextRange.Paragraphs(index, 1)
        paragraph.ParagraphFormat.Bullet.Visible = -1
        paragraph.ParagraphFormat.Bullet.Type = 1
        paragraph.ParagraphFormat.Bullet.Character = 8226
        paragraph.ParagraphFormat.SpaceAfter = space_after


def add_kpi_banner(slide, left: float, top: float, width: float, height: float) -> None:
    add_card(slide, "DS.OpenAPI.KPI.Card", left, top, width, height, GRAY)
    padding = 18.0
    value_width = 174.0

    add_text(
        slide,
        "DS.OpenAPI.KPI.Value",
        ">20",
        left + padding,
        top + 14,
        value_width,
        34,
        size=28.0,
        medium=True,
        color=ACCENT,
    )
    add_text(
        slide,
        "DS.OpenAPI.KPI.Label",
        "организаций финансового\nи нефинансового рынков",
        left + padding,
        top + 48,
        value_width,
        31,
        size=12.0,
        color=BLACK,
    )

    divider = add_rect(
        slide,
        "DS.OpenAPI.KPI.Divider",
        left + padding + value_width + 16,
        top + 17,
        1.0,
        height - 34,
        MUTED,
    )
    divider.Fill.Transparency = 0.55

    detail_left = left + padding + value_width + 37
    add_text(
        slide,
        "DS.OpenAPI.KPI.Detail.Eyebrow",
        "ПИЛОТНЫЕ ПРОЕКТЫ",
        detail_left,
        top + 17,
        width - (detail_left - left) - padding,
        14,
        size=10.0,
        medium=True,
        color=ACCENT,
    )
    add_text(
        slide,
        "DS.OpenAPI.KPI.Detail",
        "Участники тестируют стандарты Открытых API и функционал Платформы коммерческих согласий",
        detail_left,
        top + 36,
        width - (detail_left - left) - padding,
        42,
        size=14.0,
        medium=True,
        color=BLACK,
    )


def add_results_card(slide, left: float, top: float, width: float, height: float) -> None:
    add_card(slide, "DS.OpenAPI.Results.Card", left, top, width, height, GRAY)
    padding = 18.0
    add_text(
        slide,
        "DS.OpenAPI.Results.Title",
        "Результаты за 2025–2026 годы",
        left + padding,
        top + 16,
        width - 2 * padding,
        20,
        size=14.0,
        medium=True,
        color=ACCENT,
    )
    items = [
        "Законопроект по внедрению Открытых API направлен на межведомственное согласование",
        "Опубликован обновленный комплекс стандартов Открытых API",
        "Созданы правовые условия для пилотирования ПКС",
        "Завершено пилотирование функционала ПКС на физических лицах с участием организаций рынка",
    ]
    body = add_text(
        slide,
        "DS.OpenAPI.Results.Items",
        "\r".join(items),
        left + padding,
        top + 50,
        width - 2 * padding,
        height - 64,
        size=12.0,
    )
    add_bullets(body, len(items), space_after=8.0)


def add_plans_card(slide, left: float, top: float, width: float, height: float) -> None:
    add_card(slide, "DS.OpenAPI.Plans.Card", left, top, width, height, ACCENT)
    padding = 18.0
    add_text(
        slide,
        "DS.OpenAPI.Plans.Title",
        "Планы на 2027 год",
        left + padding,
        top + 16,
        width - 2 * padding,
        20,
        size=14.0,
        medium=True,
        color=WHITE,
    )
    add_text(
        slide,
        "DS.OpenAPI.Plans.Context",
        "Выполняются в рамках ДК ОНРФР",
        left + padding,
        top + 40,
        width - 2 * padding,
        17,
        size=10.0,
        color=WHITE,
    )
    items = [
        "Правовые условия для инфообмена с использованием Открытых API на финансовом рынке",
        "Разработка и пилотирование стандартов Открытых API",
        "Обязательное использование стандартов Открытых API",
        "Промышленный запуск первого этапа ПКС",
    ]
    body = add_text(
        slide,
        "DS.OpenAPI.Plans.Items",
        "\r".join(items),
        left + padding,
        top + 60,
        width - 2 * padding,
        height - 72,
        size=12.0,
        color=WHITE,
    )
    add_bullets(body, len(items), color=WHITE, space_after=5.0)


def main() -> None:
    started = start_slide_rebuild(
        source_slide_number=8,
        design_index=1,
        layout_index=3,
        checkpoint_file=Path("output/checkpoints/onfrt-before-open-api-build-v2-20261127.pptx"),
    )
    draft_number = started["draft_slide_number"]

    with active_powerpoint_app() as app:
        presentation = app.ActivePresentation
        slide = presentation.Slides.Item(draft_number)
        title = slide.Shapes.Title
        title.TextFrame2.TextRange.Text = "Открытые API и Платформа коммерческих согласий"
        set_font(title.TextFrame2.TextRange, size=28.0, medium=True)

        for index in range(slide.Shapes.Count, 0, -1):
            shape = slide.Shapes.Item(index)
            if shape.Type == 14 and shape.Name != title.Name and not shape.TextFrame2.HasText:
                shape.Delete()

        frame_left, frame_top, frame_width, frame_height = 34.02, 169.2, 891.62, 317.18
        row_gap = 12.0
        column_gap = 12.0
        kpi_height = 96.0
        content_top = frame_top + kpi_height + row_gap
        content_height = frame_height - kpi_height - row_gap
        plans_width = 330.0
        results_width = frame_width - plans_width - column_gap

        add_kpi_banner(slide, frame_left, frame_top, frame_width, kpi_height)
        add_results_card(slide, frame_left, content_top, results_width, content_height)
        add_plans_card(
            slide,
            frame_left + results_width + column_gap,
            content_top,
            plans_width,
            content_height,
        )

        presentation.Save()
        app.ActiveWindow.View.GotoSlide(draft_number)

    rendered = render_slide(
        draft_number,
        Path("output/work/slide8-draft-open-api-20261127.png"),
    )
    audit = audit_presentation(slide_numbers=[draft_number])
    print(json.dumps({"started": started, "rendered": rendered, "audit": audit}, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
