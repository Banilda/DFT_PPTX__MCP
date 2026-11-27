from __future__ import annotations

import shutil
import sys
from pathlib import Path

import win32com.client


PP_LAYOUT_BLANK = 12
MSO_SHAPE_RECTANGLE = 1
MSO_SHAPE_ROUNDED_RECTANGLE = 5
MSO_TEXT_HORIZONTAL = 1
MSO_FALSE = 0
MSO_TRUE = -1
PP_ALIGN_LEFT = 1
PP_ALIGN_CENTER = 2
PP_ALIGN_RIGHT = 3
PP_ANCHOR_MIDDLE = 3

BLUE = 0xB77800  # RGB(0, 120, 183) in Office BGR
NAVY = 0x493224  # RGB(36, 50, 73)
MID = 0x777777
LIGHT = 0xF4F1EE
LINE = 0xD8D2CC
WHITE = 0xFFFFFF
FONT = "Arial"


def rgb(r: int, g: int, b: int) -> int:
    return r + (g << 8) + (b << 16)


BLUE = rgb(0, 159, 211)
NAVY = rgb(36, 50, 73)
MID = rgb(105, 112, 122)
LIGHT = rgb(246, 248, 250)
LINE = rgb(212, 218, 224)
WHITE = rgb(255, 255, 255)


def inches(value: float) -> float:
    return value * 72


def add_text(slide, text, x, y, w, h, size=13, color=NAVY, bold=False, align=PP_ALIGN_LEFT):
    shape = slide.Shapes.AddTextbox(MSO_TEXT_HORIZONTAL, inches(x), inches(y), inches(w), inches(h))
    # Some PowerPoint COM builds create AddTextbox at zero width despite the
    # supplied dimensions. Reapply geometry explicitly after creation.
    shape.Left = inches(x)
    shape.Top = inches(y)
    shape.Width = inches(w)
    shape.Height = inches(h)
    shape.Line.Visible = MSO_FALSE
    shape.Fill.Visible = MSO_FALSE
    shape.TextFrame.MarginLeft = 0
    shape.TextFrame.MarginRight = 0
    shape.TextFrame.MarginTop = 0
    shape.TextFrame.MarginBottom = 0
    shape.TextFrame.WordWrap = MSO_TRUE
    shape.TextFrame.AutoSize = 0
    rng = shape.TextFrame.TextRange
    rng.Text = text
    rng.Font.Name = FONT
    rng.Font.Size = size
    rng.Font.Bold = MSO_TRUE if bold else MSO_FALSE
    rng.Font.Color.RGB = color
    rng.ParagraphFormat.Alignment = align
    shape.Left = inches(x)
    shape.Top = inches(y)
    shape.Width = inches(w)
    shape.Height = inches(h)
    return shape


def add_title(slide, text):
    add_text(slide, text, 0.48, 1.12, 12.35, 0.48, 26, NAVY)


def add_intro(slide, text, y=1.63, h=0.52):
    add_text(slide, text, 0.5, y, 12.1, h, 13, MID)


def add_section_label(slide, text, x, y, w):
    add_text(slide, text, x, y, w, 0.28, 13, BLUE, True)


def add_placeholder(slide, label, x, y, w=1.55, h=1.55):
    shape = slide.Shapes.AddShape(MSO_SHAPE_ROUNDED_RECTANGLE, inches(x), inches(y), inches(w), inches(h))
    shape.Fill.ForeColor.RGB = LIGHT
    shape.Line.ForeColor.RGB = BLUE
    shape.Line.DashStyle = 4
    shape.Line.Weight = 1.25
    shape.TextFrame.MarginLeft = inches(0.08)
    shape.TextFrame.MarginRight = inches(0.08)
    shape.TextFrame.VerticalAnchor = PP_ANCHOR_MIDDLE
    rng = shape.TextFrame.TextRange
    rng.Text = "МЕСТО ДЛЯ\nЗНАЧКА"
    rng.Font.Name = FONT
    rng.Font.Size = 11
    rng.Font.Bold = MSO_TRUE
    rng.Font.Color.RGB = BLUE
    rng.ParagraphFormat.Alignment = PP_ALIGN_CENTER
    return shape


def add_panel(slide, x, y, w, h):
    shape = slide.Shapes.AddShape(MSO_SHAPE_ROUNDED_RECTANGLE, inches(x), inches(y), inches(w), inches(h))
    shape.Fill.ForeColor.RGB = LIGHT
    shape.Line.ForeColor.RGB = LINE
    shape.Line.Weight = 0.75
    return shape


def pictures(slide):
    result = []
    for shape in slide.Shapes:
        if shape.Type in (6, 11, 13):
            result.append(shape)
    return sorted(result, key=lambda item: (item.Top, item.Left))


def clear_non_pictures(slide):
    for index in range(slide.Shapes.Count, 0, -1):
        shape = slide.Shapes(index)
        if shape.Type not in (6, 11, 13):
            shape.Delete()


def fit_picture(shape, x, y, size):
    shape.LockAspectRatio = MSO_TRUE
    shape.Width = inches(size)
    shape.Height = inches(size)
    shape.Left = inches(x)
    shape.Top = inches(y)
    shape.ZOrder(0)


def place_card(slide, shape, title, desc, x, y, card_w=3.95, icon=1.25):
    add_panel(slide, x, y, card_w, 1.72)
    fit_picture(shape, x + 0.16, y + 0.2, icon)
    add_text(slide, title, x + 1.55, y + 0.22, card_w - 1.72, 0.35, 13, NAVY, True)
    add_text(slide, desc, x + 1.55, y + 0.63, card_w - 1.72, 0.85, 11, MID)


def mechanism_slide(pres):
    slide = pres.Slides.Add(2, PP_LAYOUT_BLANK)
    add_title(slide, "Механика и форматы награждения")
    add_intro(slide, "Значки — инструмент нематериальной мотивации сотрудников, поощрения активности и признания их вклада.", 1.65, 0.52)
    add_panel(slide, 0.5, 2.35, 5.95, 3.65)
    add_panel(slide, 6.75, 2.35, 6.05, 3.65)
    add_text(slide, "1", 0.82, 2.66, 0.5, 0.5, 26, BLUE, True)
    add_text(slide, "Автоматическое награждение", 1.42, 2.68, 4.55, 0.4, 13, NAVY, True)
    add_text(slide, "Стаж в департаменте, день рождения, статус «Мегасотрудник квартала» и годовое признание.", 1.42, 3.2, 4.45, 0.82, 13, MID)
    add_text(slide, "Организационный отдел отслеживает стаж и передаёт директору ДФТ информацию для награждения. Мегасотрудника определяет руководящий состав ДФТ голосованием.", 1.42, 4.18, 4.45, 1.25, 11, MID)
    add_text(slide, "2", 7.08, 2.66, 0.5, 0.5, 26, BLUE, True)
    add_text(slide, "По решению директора ДФТ", 7.68, 2.68, 4.55, 0.4, 13, NAVY, True)
    add_text(slide, "За выдающиеся проектные результаты, подготовку стратегических и аналитических документов.", 7.68, 3.2, 4.5, 1.05, 13, MID)
    add_text(slide, "Периодичность и состав номинаций определяются руководством с учётом результатов подразделений и сотрудников.", 7.68, 4.45, 4.5, 0.9, 11, MID)
    return slide


def rebuild_tenure(slide):
    pics = pictures(slide)
    clear_non_pictures(slide)
    add_title(slide, "Стаж и развитие")
    add_intro(slide, "Значки за выслугу лет в Банке России вручаются сотрудникам по достижении указанного стажа работы.")
    positions = [(0.7, 2.35), (2.55, 2.35), (0.7, 4.35), (2.55, 4.35)]
    labels = ["1 год", "3 года", "5 лет", "10 лет"]
    for pic, (x, y), label in zip(pics, positions, labels):
        fit_picture(pic, x, y, 1.55)
        add_text(slide, label, x, y + 1.58, 1.55, 0.3, 11, MID, False, PP_ALIGN_CENTER)
    add_panel(slide, 5.0, 2.35, 7.8, 3.9)
    add_section_label(slide, "ПОЗДРАВИТЕЛЬНАЯ АЧИВКА", 5.35, 2.72, 3.4)
    add_placeholder(slide, "День рождения", 5.35, 3.22, 1.65, 1.65)
    add_text(slide, "День рождения", 7.35, 3.28, 4.75, 0.38, 13, NAVY, True)
    add_text(slide, "Поздравительная ачивка, которую вручают сотруднику один раз в день рождения.", 7.35, 3.82, 4.75, 1.0, 13, MID)


def rebuild_recognition(slide):
    pics = pictures(slide)
    clear_non_pictures(slide)
    add_title(slide, "Мегасотрудник и признание года")
    add_section_label(slide, "МЕГАСОТРУДНИК КВАРТАЛА", 0.55, 1.72, 4.0)
    for pic, x in zip(pics[:3], (0.55, 2.1, 3.65)):
        fit_picture(pic, x, 2.12, 1.35)
    add_text(slide, "Значок за получение статуса «Мегасотрудник квартала». Вручается при каждом получении статуса.", 5.35, 2.2, 7.1, 0.85, 13, MID)
    add_section_label(slide, "ПРИЗНАНИЕ ГОДА", 0.55, 4.05, 3.2)
    if len(pics) > 3:
        fit_picture(pics[3], 0.55, 4.42, 1.55)
    add_placeholder(slide, "Индивидуальная номинация", 2.55, 4.42, 1.55, 1.55)
    add_text(slide, "Командная номинация", 0.55, 6.02, 1.55, 0.3, 11, MID, False, PP_ALIGN_CENTER)
    add_text(slide, "Индивидуальная номинация", 2.42, 6.02, 1.85, 0.4, 11, MID, False, PP_ALIGN_CENTER)
    add_text(slide, "Специальная ачивка — главная награда года за выдающийся вклад в развитие ДФТ и финтех-отрасли в целом.", 5.35, 4.62, 7.1, 1.0, 13, MID)


def rebuild_sport(slide):
    pics = pictures(slide)
    clear_non_pictures(slide)
    add_title(slide, "Спортивные достижения")
    add_section_label(slide, "СПОРТИВНЫЕ ПОБЕДЫ", 0.55, 1.72, 3.0)
    top_x = (0.55, 2.28)
    for pic, x in zip(pics[:2], top_x):
        fit_picture(pic, x, 2.06, 1.5)
    add_placeholder(slide, "Индивидуальная победа", 4.02, 2.06, 1.5, 1.5)
    add_text(slide, "За спортивные победы и популяризацию здорового образа жизни в ДФТ.", 6.05, 2.18, 6.5, 0.95, 13, MID)
    add_section_label(slide, "РЕГАТЫ И ВОДНЫЕ ВИДЫ СПОРТА", 0.55, 4.18, 4.4)
    for pic, x in zip(pics[2:], (0.55, 2.28, 4.02)):
        fit_picture(pic, x, 4.52, 1.5)
    add_text(slide, "За победу или участие в регатах и других соревнованиях по водным видам спорта. Дизайн может корректироваться под конкретное мероприятие.", 6.05, 4.65, 6.5, 1.2, 13, MID)


def rebuild_results(slide):
    pics = pictures(slide)
    clear_non_pictures(slide)
    add_title(slide, "Результат и проектные события")
    add_intro(slide, "Ачивки вручаются на усмотрение руководства за достижения сотрудников в рабочем процессе; кандидатуры можно обсуждать ежемесячно или ежеквартально на оперативке.", 1.62, 0.66)
    titles = ["Закрыли год", "Дедлайны", "Работа без пауз", "Запуск", "Антикризис", "Релиз"]
    descs = [
        "За успешное завершение года и закрытие ключевых КПЭ.",
        "За сдачу сложных задач точно в срок, даже когда дедлайн был вчера.",
        "За сверхусилия и вовлечённость в результат в пиковые периоды нагрузки.",
        "За успешный запуск нового сервиса или пилотного проекта.",
        "За хладнокровие и решение вопросов в критический момент.",
        "За доведение сложного проекта, задачи или документа до публикации или внедрения.",
    ]
    coords = [(0.5, 2.35), (4.69, 2.35), (8.88, 2.35), (0.5, 4.35), (4.69, 4.35), (8.88, 4.35)]
    for pic, title, desc, (x, y) in zip(pics, titles, descs, coords):
        place_card(slide, pic, title, desc, x, y, 3.95, 1.25)


def rebuild_unit_slide(slide, title, intro, groups, extra_placeholders=()):
    pics = pictures(slide)
    clear_non_pictures(slide)
    add_title(slide, title)
    if intro:
        add_intro(slide, intro, 1.62, 0.66)
    y0 = 2.25 if intro else 1.82
    columns = 4
    x_positions = (0.55, 3.75, 6.95, 10.15)
    index = 0
    row = 0
    for group_name, count in groups:
        add_section_label(slide, group_name.upper(), 0.55, y0 + row * 2.22, 5.5)
        for col in range(count):
            x = x_positions[col]
            y = y0 + 0.34 + row * 2.22
            if index < len(pics):
                fit_picture(pics[index], x, y, 1.45)
                index += 1
            else:
                add_placeholder(slide, group_name, x, y, 1.45, 1.45)
        row += 1
    for label, x, y in extra_placeholders:
        add_placeholder(slide, label, x, y, 1.45, 1.45)


def rebuild_three_unit_slide(slide, title, intro, groups):
    pics = pictures(slide)
    clear_non_pictures(slide)
    add_title(slide, title)
    add_intro(slide, intro, 1.62, 0.66)
    source_indices = ((0, 1), (2, None), (3, 4))
    for (group_name, count), x, indices in zip(groups, (0.55, 4.55, 8.55), source_indices):
        add_section_label(slide, group_name.upper(), x, 2.35, 3.55)
        for col, source_index in enumerate(indices):
            px = x + col * 1.72
            if source_index is not None and source_index < len(pics):
                fit_picture(pics[source_index], px, 2.85, 1.45)
            else:
                add_placeholder(slide, group_name, px, 2.85, 1.45, 1.45)


def main() -> None:
    source = Path(sys.argv[1]).resolve()
    output = Path(sys.argv[2]).resolve()
    output.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(source, output)
    app = win32com.client.DispatchEx("PowerPoint.Application")
    app.Visible = 1
    pres = app.Presentations.Open(str(output), WithWindow=False)
    try:
        mechanism_slide(pres)
        rebuild_tenure(pres.Slides(3))
        rebuild_recognition(pres.Slides(4))
        rebuild_sport(pres.Slides(5))
        rebuild_results(pres.Slides(6))
        # Slide 7 is the existing section divider and remains in the CB template.
        rebuild_three_unit_slide(
            pres.Slides(8),
            "Управление цифрового развития финансового рынка",
            "Ачивки подразделений вручаются руководителями за существенные достижения по курируемым проектам. Повторное награждение допускается; для него готовится дополнительный дизайн.",
            [("Цифровой профиль", 2), ("Биометрия", 2), ("Открытые API", 2)],
        )
        rebuild_unit_slide(
            pres.Slides(9),
            "Центры аналитики и пилотирования",
            None,
            [("Центр аналитики цифровых сервисов и финансовых технологий", 4), ("Центр пилотирования инноваций", 4)],
        )
        rebuild_unit_slide(
            pres.Slides(10),
            "Экспертиза и сопровождение",
            None,
            [("Центр сопровождения нормативных актов", 4), ("Центр экспертизы ИИ", 3)],
        )
        rebuild_unit_slide(
            pres.Slides(11),
            "Экспертиза финансовых технологий",
            None,
            [("Центр экспертизы финансовых технологий", 2), ("Организационный отдел", 2)],
        )
        pres.Save()
    finally:
        pres.Close()
        app.Quit()


if __name__ == "__main__":
    main()
