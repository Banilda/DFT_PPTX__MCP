from __future__ import annotations

import json
import shutil
from pathlib import Path

from .adaptive_experiment import BLUE, GRAY, TEXT, _card, _clear_content, _replace_title, _set_font
from .powerpoint import powerpoint_app


TOKENS = {
    "grid": {"margin_x_pt": 36, "content_top_pt": 128, "gap_pt": 12, "columns": 12},
    "radius": {"card": "PowerPoint rounded rectangle, one primitive for every card"},
    "spacing_pt": {"xs": 4, "s": 8, "m": 12, "l": 20, "xl": 32},
    "type_pt": {
        "allowed_text": [10, 12, 14, 18, 24, 28],
        "caption": 10,
        "body": 12,
        "emphasis": 14,
        "card_title": 18,
        "section_title": 24,
        "slide_title": 28,
        "kpi_m": 28,
        "kpi_l": 40,
        "kpi_xl": 56,
    },
    "colors": {"text": "#242424", "accent": "#008FC5", "surface": "#F0F2F3", "canvas": "#FFFFFF"},
    "effects": {"shadow": False, "outline": False},
}


COMPONENTS = [
    {"id": "kpi", "behavior": "fill width; hug height", "overflow": "move supporting text or split KPI group"},
    {"id": "thesis", "behavior": "fill width; hug height", "overflow": "split paragraph into thesis and evidence"},
    {"id": "list", "behavior": "fill width; hug height", "overflow": "continue on next slide after 6 items"},
    {"id": "image", "behavior": "fill container; fixed aspect ratio", "overflow": "crop, never stretch; caption hugs content"},
    {"id": "chart", "behavior": "fill width and available height", "overflow": "reduce categories or continue chart"},
    {"id": "country_set", "behavior": "chips wrap; container hugs rows", "overflow": "group by region or continue"},
    {"id": "process", "behavior": "steps fill row equally", "overflow": "wrap to second row or split process"},
    {"id": "hierarchy", "behavior": "parent fills width; children share row", "overflow": "collapse a level or use separate slide"},
    {"id": "comparison", "behavior": "columns equal height", "overflow": "split dimensions, never shrink type"},
    {"id": "conclusion", "behavior": "fill width; hug height", "overflow": "one conclusion per slide"},
    {"id": "table", "behavior": "columns fill width; rows hug content", "overflow": "continue rows on next slide"},
    {"id": "timeline", "behavior": "milestones distribute evenly", "overflow": "continue as a second segment"},
    {"id": "matrix", "behavior": "four quadrants fill available area", "overflow": "move details to notes or a drill-down slide"},
    {"id": "flow", "behavior": "nodes fill row; connectors remain attached", "overflow": "wrap into lanes or split the flow"},
    {"id": "quote", "behavior": "fill width; hug quote and attribution", "overflow": "shorten quote or use a dedicated slide"},
    {"id": "risk", "behavior": "fill width; hug height", "overflow": "one risk per card"},
    {"id": "recommendation", "behavior": "fill width; hug height", "overflow": "one action per card"},
    {"id": "status", "behavior": "chips wrap; progress fills width", "overflow": "group statuses by section"},
    {"id": "map", "behavior": "fixed aspect ratio; labels avoid overlap", "overflow": "use numbered markers and a legend"},
    {"id": "logo_set", "behavior": "logos fit contain in equal cells", "overflow": "continue the logo grid"},
]


def _rect(slide, x, y, w, h, color=GRAY, radius=True):
    shape = slide.Shapes.AddShape(5 if radius else 1, x, y, w, h)
    shape.LockAspectRatio = 0
    shape.Fill.Solid(); shape.Fill.ForeColor.RGB = color
    shape.Line.Visible = 0; shape.Shadow.Visible = 0
    return shape


def _label(slide, x, y, w, h, text, size=13, bold=False, color=TEXT, align=1):
    shape = slide.Shapes.AddTextbox(1, x, y, w, h)
    shape.LockAspectRatio = 0
    shape.TextFrame2.MarginLeft = shape.TextFrame2.MarginRight = 0
    shape.TextFrame2.MarginTop = shape.TextFrame2.MarginBottom = 0
    shape.TextFrame2.WordWrap = -1
    shape.TextFrame2.AutoSize = 0
    shape.TextFrame2.TextRange.Text = text
    shape.TextFrame2.TextRange.ParagraphFormat.Alignment = align
    _set_font(shape.TextFrame2.TextRange.Font, size=size, bold=bold, color=color)
    # PowerPoint may autosize a fresh text box on first assignment despite the
    # TextFrame2 flag. Restore the requested fill geometry afterwards.
    shape.Left, shape.Top, shape.Width, shape.Height = x, y, w, h
    return shape


def _kpi(slide, x, y, w, number, label, size):
    card = _rect(slide, x, y, w, 112)
    _label(slide, x + 14, y + 14, w - 28, 58, number, size=size, bold=True, color=BLUE)
    _label(slide, x + 14, y + 74, w - 28, 28, label, size=12)
    return card


def _image(slide, x, y, w, h):
    _rect(slide, x, y, w, h, color=GRAY)
    _rect(slide, x + 18, y + 18, w - 36, h - 70, color=0xE3E1DF)
    _label(slide, x + 18, y + h / 2 - 18, w - 36, 36, "ИЗОБРАЖЕНИЕ · 16:9", 14, True, color=0x777777, align=2)
    _label(slide, x + 18, y + h - 42, w - 36, 24, "Подпись изображения · источник", 10)


def _chart(slide, x, y, w, h):
    _rect(slide, x, y, w, h)
    _label(slide, x + 16, y + 14, w - 32, 28, "График", 18, True)
    values = [0.42, 0.68, 0.53, 0.84]
    base = y + h - 38
    bar_w = (w - 72) / 4
    for i, value in enumerate(values):
        bar_h = (h - 92) * value
        _rect(slide, x + 22 + i * (bar_w + 8), base - bar_h, bar_w, bar_h, color=BLUE, radius=False)
        _label(slide, x + 22 + i * (bar_w + 8), base + 6, bar_w, 16, chr(65 + i), 9, align=2)


def _chips(slide, x, y, w, title, items):
    _rect(slide, x, y, w, 205)
    _label(slide, x + 16, y + 14, w - 32, 28, title, 18, True)
    cx, cy = x + 16, y + 56
    for item in items:
        chip_w = 52 + len(item) * 3
        if cx + chip_w > x + w - 16:
            cx, cy = x + 16, cy + 42
        _rect(slide, cx, cy, chip_w, 30, color=0xFFFFFF)
        _label(slide, cx, cy + 7, chip_w, 18, item, 10, align=2)
        cx += chip_w + 8


def _process(slide, x, y, w, steps):
    width = (w - 12 * (len(steps) - 1)) / len(steps)
    for i, (number, title) in enumerate(steps):
        xx = x + i * (width + 12)
        _rect(slide, xx, y, width, 116)
        _label(slide, xx + 14, y + 14, width - 28, 30, number, 24, True, BLUE)
        _label(slide, xx + 14, y + 54, width - 28, 44, title, 13, True)


def _hierarchy(slide, x, y, w):
    _card(slide, x, y, w, ["Родительский уровень", "Общая цель или система"])
    child_w = (w - 24) / 3
    for i, title in enumerate(("Направление 1", "Направление 2", "Направление 3")):
        _card(slide, x + i * (child_w + 12), y + 104, child_w, [title, "Дочерний элемент"])


def _table(slide, x, y, w, rows):
    col = [0.34, 0.22, 0.22, 0.22]
    heights = [40] + [38] * (len(rows) - 1)
    yy = y
    for r, row in enumerate(rows):
        xx = x
        for c, value in enumerate(row):
            cell_w = w * col[c]
            _rect(slide, xx, yy, cell_w - 2, heights[r] - 2, color=0xE9E7E5 if r == 0 else GRAY, radius=False)
            _label(slide, xx + 8, yy + 10, cell_w - 16, 22, value, 11, bold=r == 0)
            xx += cell_w
        yy += heights[r]


def _timeline(slide, x, y, w, items):
    line = slide.Shapes.AddLine(x + 40, y + 54, x + w - 40, y + 54)
    line.Line.ForeColor.RGB = BLUE; line.Line.Weight = 2
    step = (w - 80) / (len(items) - 1)
    for i, (date, title) in enumerate(items):
        cx = x + 40 + i * step
        marker = slide.Shapes.AddShape(9, cx - 8, y + 46, 16, 16)
        marker.Fill.Solid(); marker.Fill.ForeColor.RGB = BLUE; marker.Line.Visible = 0
        _label(slide, cx - 58, y, 116, 24, date, 12, True, BLUE, 2)
        _label(slide, cx - 72, y + 76, 144, 42, title, 11, align=2)


def _matrix(slide, x, y, w, h):
    gap = 10; cell_w = (w - gap) / 2; cell_h = (h - gap) / 2
    labels = [("Поддерживать", "Высокий эффект · низкая сложность"), ("Инвестировать", "Высокий эффект · высокая сложность"), ("Автоматизировать", "Низкий эффект · низкая сложность"), ("Отложить", "Низкий эффект · высокая сложность")]
    for i, value in enumerate(labels):
        _card(slide, x + (i % 2) * (cell_w + gap), y + (i // 2) * (cell_h + gap), cell_w, list(value))


def _flow(slide, x, y, w, items):
    node_w = (w - 3 * 42) / 4
    for i, item in enumerate(items):
        xx = x + i * (node_w + 42)
        _card(slide, xx, y, node_w, [f"0{i + 1}", item])
        if i < 3:
            arrow = slide.Shapes.AddLine(xx + node_w + 8, y + 48, xx + node_w + 34, y + 48)
            arrow.Line.ForeColor.RGB = BLUE; arrow.Line.Weight = 2; arrow.Line.EndArrowheadStyle = 3


def _progress(slide, x, y, w, value, label):
    _label(slide, x, y, w, 24, label, 12, True)
    _rect(slide, x, y + 30, w, 14, color=0xE3E1DF)
    _rect(slide, x, y + 30, w * value, 14, color=BLUE)
    _label(slide, x, y + 52, w, 22, f"{round(value * 100)}%", 11, color=BLUE)


def build_component_catalog(seed: Path, output_dir: Path) -> dict:
    seed, output_dir = seed.resolve(), output_dir.resolve()
    output_dir.mkdir(parents=True, exist_ok=True)
    previews = output_dir / "previews"; previews.mkdir(exist_ok=True)
    output = output_dir / "component-catalog.pptx"
    shutil.copy2(seed, output)
    titles = ["Акцентные числа и KPI", "Медиа и данные", "Списки и география", "Связи и вложенные структуры", "Сравнение и вывод", "Варианты графиков", "Таблица", "Таймлайн", "Матрица 2×2", "Поток и стрелки", "Риск, рекомендация и статус", "Карта и партнёры", "Изображения и источники"]
    with powerpoint_app() as app:
        presentation = app.Presentations.Open(str(output), ReadOnly=False, Untitled=False, WithWindow=False)
        try:
            for _ in range(len(titles) - 1): presentation.Slides.InsertFromFile(str(seed), presentation.Slides.Count)
            for index, title in enumerate(titles, 1):
                slide = presentation.Slides(index); _clear_content(slide); _replace_title(slide.Shapes(1), title)
            slide = presentation.Slides(1)
            widths = [178, 214, 214, 246]; sizes = [28, 40, 40, 56]; x = 36
            for w, size, number, label in zip(widths, sizes, ("12%", "124", "7,2 млн", "> 90"), ("динамика", "банка", "образцов", "юрисдикций")):
                _kpi(slide, x, 176, w, number, label, size); x += w + 12
            _card(slide, 36, 312, 888, ["Правило акцента", "Размер числа зависит от роли, а не от длины строки: M для вторичного KPI, L для основного, XL для единственного ключевого числа."])

            slide = presentation.Slides(2); _image(slide, 36, 150, 490, 310); _chart(slide, 538, 150, 386, 310)
            slide = presentation.Slides(3)
            _card(slide, 36, 150, 490, ["Нумерованный список", "01  Первый тезис", "02  Второй тезис", "03  Третий тезис", "04  Четвёртый тезис"])
            _chips(slide, 538, 150, 386, "Страны и юрисдикции", ["EU", "UK", "AE", "KZ", "BY", "HK", "BR", "IN", "AU"])
            slide = presentation.Slides(4); _hierarchy(slide, 36, 150, 430); _process(slide, 490, 150, 434, [("01", "Сбор"), ("02", "Проверка"), ("03", "Результат")])
            slide = presentation.Slides(5)
            _card(slide, 36, 150, 430, ["Подход A", "Преимущество", "Ограничение", "Когда применять"])
            _card(slide, 478, 150, 446, ["Подход B", "Преимущество", "Ограничение", "Когда применять"])
            _card(slide, 36, 330, 888, ["Вывод", "Одна формулировка, которая завершает сравнение и отвечает на вопрос заголовка."], accent=True)
            slide = presentation.Slides(6)
            _chart(slide, 36, 150, 280, 300); _chart(slide, 328, 150, 280, 300); _chart(slide, 620, 150, 304, 300)
            _label(slide, 52, 420, 248, 22, "Столбцы", 11, True, align=2); _label(slide, 344, 420, 248, 22, "Динамика", 11, True, align=2); _label(slide, 636, 420, 272, 22, "Сравнение", 11, True, align=2)
            slide = presentation.Slides(7)
            _table(slide, 36, 150, 888, [["Показатель", "2024", "2025", "Изменение"], ["Пользователи", "4,8 млн", "7,2 млн", "+50%"], ["Банки", "96", "124", "+29%"], ["Сервисы", "5", "9", "+80%"], ["Юрисдикции", "72", "> 90", "+25%"]])
            slide = presentation.Slides(8); _timeline(slide, 36, 190, 888, [("2024", "Исследование"), ("2025", "Пилот"), ("2026", "Запуск"), ("2027", "Масштабирование")])
            slide = presentation.Slides(9); _matrix(slide, 36, 150, 888, 300)
            slide = presentation.Slides(10); _flow(slide, 36, 190, 888, ["Источник", "Проверка", "Обработка", "Результат"])
            slide = presentation.Slides(11)
            _card(slide, 36, 150, 280, ["Риск", "Недостаточная готовность данных"])
            _card(slide, 328, 150, 280, ["Рекомендация", "Начать с ограниченного пилота"], accent=True)
            _card(slide, 620, 150, 304, ["Статус", "В работе · высокий приоритет"])
            _progress(slide, 36, 300, 430, 0.68, "Готовность решения"); _progress(slide, 494, 300, 430, 0.42, "Охват участников")
            slide = presentation.Slides(12)
            _rect(slide, 36, 150, 560, 300); _label(slide, 54, 174, 524, 30, "КАРТА / ГЕОГРАФИЯ", 16, True, color=0x777777, align=2)
            for i, tag in enumerate(("EU", "UK", "AE", "KZ", "HK")): _label(slide, 90 + i * 92, 280 - (i % 2) * 52, 54, 30, tag, 11, True, BLUE, 2)
            _chips(slide, 608, 150, 316, "Партнёры", ["LOGO 1", "LOGO 2", "LOGO 3", "LOGO 4", "LOGO 5", "LOGO 6"])
            slide = presentation.Slides(13)
            _image(slide, 36, 150, 430, 280); _image(slide, 478, 150, 446, 190)
            _card(slide, 478, 352, 446, ["Источник", "Название исследования · организация · год · ссылка"])
            presentation.Save()
            for index in range(1, len(titles) + 1): presentation.Slides(index).Export(str(previews / f"slide-{index:02d}.png"), "PNG")
        finally:
            presentation.Close()
    manifest = {"tokens": TOKENS, "components": COMPONENTS, "catalog": str(output)}
    (output_dir / "components.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    return manifest
