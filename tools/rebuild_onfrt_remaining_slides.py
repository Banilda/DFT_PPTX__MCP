from __future__ import annotations

import json
from pathlib import Path

from pptx_engine.live_powerpoint import active_powerpoint_app, audit_presentation
from rebuild_onfrt_biometrics_slide import (
    ACCENT,
    BLACK,
    BLUE,
    GRAY,
    MUTED,
    ORANGE,
    WHITE,
    add_card,
    add_rect,
    add_text,
    rgb,
    set_font,
)


FRAME = (34.02, 169.2, 891.62, 317.18)
LIGHT_BLUE = rgb("#E8F6FB")
MID_BLUE = rgb("#68C9E8")
DARK_GRAY = rgb("#4C5963")


def find_slide(presentation, slide_id: int):
    for index in range(1, presentation.Slides.Count + 1):
        slide = presentation.Slides.Item(index)
        if slide.SlideID == slide_id:
            return slide
    raise KeyError(f"Slide ID not found: {slide_id}")


def clean_slide_after(presentation, source, title: str):
    layout = presentation.Designs.Item(1).SlideMaster.CustomLayouts.Item(3)
    slide = presentation.Slides.AddSlide(source.SlideIndex + 1, layout)
    title_shape = slide.Shapes.Title
    title_shape.TextFrame2.TextRange.Text = title
    title_size = 24.0 if len(title) > 55 else 28.0
    set_font(title_shape.TextFrame2.TextRange, size=title_size, medium=True)
    for index in range(slide.Shapes.Count, 0, -1):
        shape = slide.Shapes.Item(index)
        if shape.Type == 14 and shape.Name != title_shape.Name and not shape.TextFrame2.HasText:
            shape.Delete()
    return slide


def bullets(shape, count: int, *, color: int = BLACK, after: float = 8.0, size: float = 12.0):
    set_font(shape.TextFrame2.TextRange, size=size, color=color)
    shape.TextFrame.Ruler.Levels(1).FirstMargin = 2.0
    shape.TextFrame.Ruler.Levels(1).LeftMargin = 14.0
    for index in range(1, count + 1):
        paragraph = shape.TextFrame.TextRange.Paragraphs(index, 1)
        paragraph.ParagraphFormat.Bullet.Visible = -1
        paragraph.ParagraphFormat.Bullet.Type = 1
        paragraph.ParagraphFormat.Bullet.Character = 8226
        paragraph.ParagraphFormat.SpaceAfter = after


def bullet_card(slide, prefix: str, title: str, items: list[str], left: float, top: float, width: float, height: float, *, accent=False, title_color=None):
    fill = ACCENT if accent else GRAY
    text_color = WHITE if accent else BLACK
    heading_color = WHITE if accent else (title_color if title_color is not None else ACCENT)
    add_card(slide, f"{prefix}.Card", left, top, width, height, fill)
    add_text(slide, f"{prefix}.Title", title, left + 18, top + 16, width - 36, 22, size=14.0, medium=True, color=heading_color)
    body = add_text(slide, f"{prefix}.Items", "\r".join(items), left + 18, top + 51, width - 36, height - 66, size=12.0, color=text_color)
    bullets(body, len(items), color=text_color, after=7.0)
    return body


def statement_card(slide, prefix: str, eyebrow: str, text: str, left: float, top: float, width: float, height: float, *, accent=False):
    fill = ACCENT if accent else GRAY
    color = WHITE if accent else BLACK
    eyebrow_color = WHITE if accent else ACCENT
    add_card(slide, f"{prefix}.Card", left, top, width, height, fill)
    add_text(slide, f"{prefix}.Eyebrow", eyebrow.upper(), left + 18, top + 17, width - 36, 15, size=10.0, medium=True, color=eyebrow_color)
    add_text(slide, f"{prefix}.Text", text, left + 18, top + 43, width - 36, height - 50, size=14.0, medium=True, color=color)


def rebuild_ai(presentation, source):
    slide = clean_slide_after(presentation, source, "Искусственный интеллект")
    left, top, width, height = FRAME
    results_h = 210.0
    bullet_card(slide, "DS.AI.Results", "Результаты за 2025–2026 годы", [
        "Опубликован консультативный доклад по применению ИИ на финансовом рынке и получена обратная связь",
        "Сформирована Рабочая группа по этике в сфере ИИ с участниками финансового рынка",
        "Опубликован Кодекс этики в сфере разработки и применения ИИ на финансовом рынке",
        "Опубликован сборник лучших практик соблюдения Кодекса этики",
    ], left, top, width, results_h)
    status_top = top + results_h + 12
    add_text(slide, "DS.AI.Status.Title", "Текущий уровень внедрения ИИ", left, status_top, width, 16, size=12.0, medium=True)
    labels = [("21%", "используют постоянно", ACCENT), ("15%", "пилотируют", BLUE), ("29%", "тестируют", ORANGE), ("35%", "не планируют", GRAY)]
    gap = 8.0
    card_w = (width - 3 * gap) / 4
    for i, (value, label, color) in enumerate(labels):
        x = left + i * (card_w + gap)
        add_card(slide, f"DS.AI.Status.{i}.Card", x, status_top + 25, card_w, height - results_h - 37, color)
        text_color = WHITE if i < 2 else BLACK
        add_text(slide, f"DS.AI.Status.{i}.Value", value, x + 14, status_top + 38, card_w - 28, 24, size=18.0, medium=True, color=text_color)
        add_text(slide, f"DS.AI.Status.{i}.Label", label, x + 14, status_top + 66, card_w - 28, 20, size=10.0, color=text_color)
    return slide


def rebuild_results_transition(presentation, source, title, results, transition, prefix):
    slide = clean_slide_after(presentation, source, title)
    left, top, width, height = FRAME
    gap = 12.0
    right_w = 300.0
    bullet_card(slide, f"{prefix}.Results", "Результаты за 2025–2026 годы", results, left, top, width - right_w - gap, height)
    statement_card(slide, f"{prefix}.Next", "Дальнейшая работа", transition, left + width - right_w, top, right_w, height, accent=True)
    return slide


def rebuild_cloud(presentation, source):
    slide = clean_slide_after(presentation, source, "Облачные технологии")
    left, top, width, height = FRAME
    statement_card(slide, "DS.Cloud.Result", "Результат 2025–2026", "Установлены требования к поставщикам ИТ-аутсорсинга и облачных сервисов для финансовых организаций", left, top, width, 142)
    statement_card(slide, "DS.Cloud.Impact", "Эффект", "Единые требования формируют прозрачную и контролируемую среду использования облачной инфраструктуры на финансовом рынке", left, top + 154, width, height - 154, accent=True)
    return slide


def rebuild_epr(presentation, source):
    return rebuild_results_transition(presentation, source, "Экспериментальные правовые режимы и регулятивная песочница", [
        "Принят закон о возможности проведения идентификации клиента по ВКС",
        "Уточнены требования к инициативному предложению, программе ЭПР и заявке на присоединение",
        "В регулятивной песочнице принято решение по ХХ инициативам; Х из них поддержаны",
        "Утвержден регламент единой среды работы с инновациями",
    ], "Удаленная идентификация, включая видеоидентификацию, продолжит развиваться в соответствии с ДК ОНРФР", "DS.EPR")


def rebuild_payments(presentation, source):
    slide = clean_slide_after(presentation, source, "Платежные технологии и сервисы")
    left, top, width, height = FRAME
    statement_card(slide, "DS.Payments.Result", "НППУ", "Подключение банков с универсальной лицензией к платформе цифрового рубля", left, top, width * 0.58, height)
    statement_card(slide, "DS.Payments.Next", "Дальнейшая работа", "Мероприятия продолжат выполняться в рамках ОНР НПС и ОНРФР", left + width * 0.58 + 12, top, width * 0.42 - 12, height, accent=True)
    return slide


def rebuild_suptech(presentation, source):
    slide = clean_slide_after(presentation, source, "Реализация мероприятий по развитию SupTech и RegTech")
    left, top, width, height = FRAME
    top_h = 112.0
    statement_card(slide, "DS.SupTech.Model", "Новая модель управления", "Мероприятия учитываются в АСУП без параллельного сопровождения в рамках отдельной дорожной карты", left, top, width, top_h)
    gap = 12.0
    bottom_top = top + top_h + gap
    bottom_h = height - top_h - gap
    bullet_card(slide, "DS.SupTech.Actions", "Выполнено", ["Проведена инвентаризация мероприятий для переноса в АСУП", "Перечень мероприятий и статусы требуют финального заполнения"], left, bottom_top, width * 0.58, bottom_h)
    statement_card(slide, "DS.SupTech.Next", "Дальнейшая работа", "Реализация продолжится в соответствии с обновленным перечнем мероприятий", left + width * 0.58 + gap, bottom_top, width * 0.42 - gap, bottom_h, accent=True)
    return slide


def rebuild_safety(presentation, source):
    slide = clean_slide_after(presentation, source, "Создание условий для безопасного внедрения финансовых технологий")
    left, top, width, height = FRAME
    statement_card(slide, "DS.Safety.Placeholder", "Статус материалов", "Содержательная часть слайда пока не заполнена. Композиция подготовлена для результатов, ключевых мер и планов следующего периода.", left, top, width, height)
    return slide


def rebuild_international(presentation, source):
    slide = clean_slide_after(presentation, source, "Международное взаимодействие")
    left, top, width, height = FRAME
    statement_card(slide, "DS.Intl.Header", "Результат", "Утвержден план работ по направлениям сотрудничества в рамках рабочей группы по развитию национальных платежных систем на 2026 год", left, top, width, 88)
    gap = 12.0
    y = top + 100
    h = height - 100
    bullet_card(slide, "DS.Intl.Scope", "Из плана исключены", ["Трансграничная удаленная идентификация и верификация данных", "Пилотный проект в области Открытых API"], left, y, width * 0.42, h)
    bullet_card(slide, "DS.Intl.Reasons", "Основные причины", ["Отсутствие заинтересованности со стороны Беларуси", "Смена формата работы РГ ЕАЭС", "Высокие затраты и низкий интерес банков", "Изменение внешнеполитического вектора Армении"], left + width * 0.42 + gap, y, width * 0.58 - gap, h, accent=True)
    return slide


def rebuild_divider(presentation, source, number: str, title: str):
    slide = clean_slide_after(presentation, source, title)
    # Remove title placeholder: divider uses its own composition.
    slide.Shapes.Title.Delete()
    add_rect(slide, "DS.Divider.Band", 0, 0, 960, 250, ACCENT)
    add_text(slide, "DS.Divider.Brand", "Банк России", 34, 38, 180, 24, size=14.0, medium=True, color=WHITE)
    add_text(slide, "DS.Divider.Number", number, 46, 302, 150, 92, size=72.0, medium=True, color=ACCENT)
    add_text(slide, "DS.Divider.Title", title.upper(), 280, 311, 620, 82, size=24.0, medium=True, color=ACCENT)
    return slide


def copy_shape(source_shape, target_slide, name: str):
    source_shape.Copy()
    pasted = target_slide.Shapes.Paste().Item(1)
    pasted.Name = name
    return pasted


def style_table(table_shape, *, body_size=10.0):
    table = table_shape.Table
    for row in range(1, table.Rows.Count + 1):
        for col in range(1, table.Columns.Count + 1):
            cell = table.Cell(row, col).Shape
            cell.Fill.Solid()
            cell.Fill.ForeColor.RGB = ACCENT if row == 1 else (GRAY if row % 2 == 0 else WHITE)
            cell.TextFrame2.MarginLeft = cell.TextFrame2.MarginRight = 7
            cell.TextFrame2.MarginTop = cell.TextFrame2.MarginBottom = 5
            set_font(cell.TextFrame2.TextRange, size=body_size, medium=(row == 1), color=(WHITE if row == 1 else BLACK))


def rebuild_table(presentation, source, title: str, prefix: str, *, body_size=10.0):
    table_source = next(source.Shapes.Item(i) for i in range(1, source.Shapes.Count + 1) if source.Shapes.Item(i).HasTable)
    slide = clean_slide_after(presentation, source, title)
    table = copy_shape(table_source, slide, f"{prefix}.Table")
    table.Left, table.Top, table.Width = 34.02, 169.2, 891.62
    table.Height = min(300.0, table.Height * (891.62 / table_source.Width))
    style_table(table, body_size=body_size)
    return slide


def rebuild_chart_slide(presentation, source):
    charts = [source.Shapes.Item(i) for i in range(1, source.Shapes.Count + 1) if source.Shapes.Item(i).HasChart]
    slide = clean_slide_after(presentation, source, "Уровень цифровизации финансовых услуг")
    left, top, width, height = FRAME
    gap = 12.0
    card_h = (height - gap) / 2
    for i, (chart_source, label) in enumerate(zip(charts, ["Для физических лиц", "Для юридических лиц"])):
        y = top + i * (card_h + gap)
        add_card(slide, f"DS.Digitalization.{i}.Card", left, y, width, card_h, GRAY)
        add_text(slide, f"DS.Digitalization.{i}.Label", label, left + 18, y + 14, 180, 18, size=12.0, medium=True, color=ACCENT)
        chart_shape = copy_shape(chart_source, slide, f"DS.Digitalization.{i}.Chart")
        chart_shape.Left, chart_shape.Top = left + 150, y + 12
        chart_shape.Width, chart_shape.Height = width - 168, card_h - 22
        try:
            chart_shape.Chart.ChartArea.Format.Fill.Visible = 0
            chart_shape.Chart.ChartArea.Format.Line.Visible = 0
            chart_shape.Chart.HasLegend = False
        except Exception:
            pass
    return slide


def rebuild_status(presentation, source):
    slide = clean_slide_after(presentation, source, "Выполнение ДК ОНРФТ на период 2025–2027")
    left, top, width, height = FRAME
    labels = [("Выполнено", "ХХ", ACCENT, WHITE), ("В процессе реализации", "ХХ", BLUE, WHITE), ("Не начато", "ХХ", GRAY, BLACK), ("Исключено (отменено)", "ХХ", MUTED, WHITE)]
    gap = 12.0
    card_h = (height - 3 * gap) / 4
    for i, (label, value, fill, color) in enumerate(labels):
        y = top + i * (card_h + gap)
        add_card(slide, f"DS.Status.{i}.Card", left, y, width, card_h, fill)
        add_text(slide, f"DS.Status.{i}.Label", label, left + 18, y + 18, width - 130, 22, size=14.0, medium=True, color=color)
        add_text(slide, f"DS.Status.{i}.Value", value, left + width - 94, y + 14, 76, 28, size=18.0, medium=True, color=color, align=2)
    return slide


def replace_source(source, draft):
    source.Delete()
    return draft.SlideIndex


def main() -> None:
    rebuilt = []
    with active_powerpoint_app() as app:
        presentation = app.ActivePresentation

        # Previously approved clean versions replace their old source slides.
        for old_id in (274, 275):
            try:
                find_slide(presentation, old_id).Delete()
            except KeyError:
                pass

        jobs = [
            (276, rebuild_ai),
            (277, lambda p, s: rebuild_results_transition(p, s, "Цифровые права и токенизация", ["Принято комплексное регулирование цифровых валют", "Созданы условия для обращения цифровых прав на организованных торгах"], "Мероприятия выполнены; дальнейшая работа продолжится в рамках ОНРФР", "DS.Token")),
            (278, rebuild_cloud),
            (279, rebuild_epr),
            (281, rebuild_payments),
            (280, lambda p, s: rebuild_results_transition(p, s, "Цифровой рубль", ["С 01.09.2026 началось широкое использование цифрового рубля", "Опубликована концепция платформы коммерческих смарт-контрактов", "Разработан прототип платформы коммерческих смарт-контрактов", "Открыт предпроект по дополнению модели цифрового рубля новым типом счетов"], "Дальнейшая работа продолжится в рамках ОНРФР и ОНР НПС", "DS.CBDC")),
            (268, rebuild_suptech),
            (269, rebuild_safety),
            (270, rebuild_international),
            (258, lambda p, s: rebuild_divider(p, s, "3", "Риски при реализации ОНРФТ и меры по их снижению")),
            (262, lambda p, s: rebuild_table(p, s, "Риски при реализации ОНРФТ и меры по их снижению", "DS.Risks", body_size=10.0)),
            (260, lambda p, s: rebuild_divider(p, s, "4", "Индикаторы мониторинга состояния и развития финансовых технологий")),
            (261, lambda p, s: rebuild_table(p, s, "Индикаторы мониторинга состояния и развития цифровизации финансового рынка", "DS.Indicators", body_size=10.0)),
            (263, rebuild_chart_slide),
            (264, rebuild_status),
        ]

        for source_id, builder in jobs:
            try:
                source = find_slide(presentation, source_id)
            except KeyError:
                continue
            draft = builder(presentation, source)
            index = replace_source(source, draft)
            rebuilt.append({"source_id": source_id, "new_id": draft.SlideID, "slide_number": index})

        presentation.Save()
        app.ActiveWindow.View.GotoSlide(1)

    audit = audit_presentation()
    print(json.dumps({"rebuilt": rebuilt, "audit": audit}, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
