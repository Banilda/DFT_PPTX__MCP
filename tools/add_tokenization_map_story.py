from __future__ import annotations

import shutil
from pathlib import Path

import pythoncom
import win32com.client


ROOT = Path(__file__).resolve().parents[1]
SOURCE = Path(r"C:\Users\Данила\Downloads\Дайджест_токенизация_blue_fusion.pptx")
MAP_IMAGE = ROOT / "output" / "tokenization-blue" / "assets" / "world-map-blue.png"
OUTPUT = ROOT / "output" / "tokenization-blue" / "Дайджест_токенизация_blue_fusion_map_story_v2.pptx"

UNBOUNDED = "Unbounded"
ARIAL = "Arial"

NAVY = (0x06, 0x14, 0x2B)
COBALT = (0x15, 0x5E, 0xEF)
BLUE = (0x0B, 0x4D, 0xBB)
SKY = (0x38, 0xBD, 0xF8)
PALE = (0xE8, 0xF1, 0xFF)
WHITE = (0xFF, 0xFF, 0xFF)
INK = (0x28, 0x31, 0x42)
MUTED = (0x65, 0x72, 0x86)


def bgr(rgb: tuple[int, int, int]) -> int:
    r, g, b = rgb
    return r | (g << 8) | (b << 16)


def set_corner_radius(shape, value: float) -> None:
    # Adjustments.Item is an indexed read/write COM property; pywin32 exposes
    # its getter but not the setter through normal Python assignment.
    shape.Adjustments._oleobj_.Invoke(
        0, 0, pythoncom.DISPATCH_PROPERTYPUT, 0, 1, value
    )


def set_text(shape, text: str, size: float, color=INK, *, font=ARIAL, bold=False, margin=5.0):
    shape.TextFrame2.TextRange.Text = text
    shape.TextFrame2.TextRange.Font.Name = font
    shape.TextFrame2.TextRange.Font.NameComplexScript = font
    shape.TextFrame2.TextRange.Font.NameFarEast = font
    shape.TextFrame2.TextRange.Font.Size = size
    shape.TextFrame2.TextRange.Font.Bold = -1 if bold else 0
    shape.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = bgr(color)
    shape.TextFrame2.MarginLeft = margin
    shape.TextFrame2.MarginRight = margin
    shape.TextFrame2.MarginTop = margin
    shape.TextFrame2.MarginBottom = margin
    shape.TextFrame2.WordWrap = -1
    return shape


def add_text(slide, text, left, top, width, height, size, color=INK, *, font=ARIAL, bold=False, name=None):
    shape = slide.Shapes.AddTextbox(1, left, top, width, height)
    if name:
        shape.Name = name
    shape.Line.Visible = 0
    shape.Fill.Visible = 0
    return set_text(shape, text, size, color, font=font, bold=bold, margin=0)


def add_header(slide, region_label: str | None = None):
    add_text(slide, "Расширяются проекты по токенизации", 38, 22, 820, 47, 27, font=UNBOUNDED, bold=True, name="!!MAP_TITLE")
    subtitle = "Ключевые изменения за июль — ноябрь 2026 г."
    if region_label:
        subtitle += f"  /  {region_label}"
    add_text(slide, subtitle, 40, 72, 760, 23, 11, MUTED, name="!!MAP_SUBTITLE")
    marker = slide.Shapes.AddShape(5, 885, 28, 42, 5)
    marker.Name = "!!MAP_MARKER"
    marker.Fill.Solid()
    marker.Fill.ForeColor.RGB = bgr(COBALT)
    marker.Line.Visible = 0
    dot = slide.Shapes.AddShape(9, 936, 26, 9, 9)
    dot.Name = "!!MAP_MARKER_DOT"
    dot.Fill.Solid()
    dot.Fill.ForeColor.RGB = bgr(SKY)
    dot.Line.Visible = 0


def add_map(slide, left: float, top: float, width: float, height: float):
    picture = slide.Shapes.AddPicture(str(MAP_IMAGE), 0, -1, left, top, width, height)
    picture.Name = "!!WORLD_MAP"
    picture.ZOrder(1)
    return picture


POINTS = {
    "EURO": (487, 252, "Евросистема"),
    "UK": (470, 236, "Великобритания"),
    "INTL": (530, 270, "SWIFT + Agoria"),
    "HK": (754, 313, "Гонконг"),
    "INDIA": (681, 330, "Индия"),
    "AUS": (795, 398, "Австралия"),
}


def transformed_point(base_x, base_y, map_geometry):
    left, top, width, height = map_geometry
    # Point coordinates are authored against the overview map at (28, 105, 904, 424).
    return left + (base_x - 28) * width / 904, top + (base_y - 105) * height / 424


def add_pin(slide, key: str, map_geometry, *, active=False, show_label=False):
    base_x, base_y, label = POINTS[key]
    x, y = transformed_point(base_x, base_y, map_geometry)
    halo = slide.Shapes.AddShape(9, x - 11, y - 11, 22, 22)
    halo.Name = f"!!PIN_{key}_HALO"
    halo.Fill.Solid()
    halo.Fill.ForeColor.RGB = bgr(SKY if active else PALE)
    halo.Fill.Transparency = 0.32 if active else 0.45
    halo.Line.Visible = 0
    pin = slide.Shapes.AddShape(9, x - 5, y - 5, 10, 10)
    pin.Name = f"!!PIN_{key}"
    pin.Fill.Solid()
    pin.Fill.ForeColor.RGB = bgr(COBALT if active else BLUE)
    pin.Line.ForeColor.RGB = bgr(WHITE)
    pin.Line.Weight = 1.4
    if show_label:
        label_shape = slide.Shapes.AddShape(5, x + 10, y - 12, 104, 24)
        label_shape.Name = f"!!PIN_{key}_LABEL"
        label_shape.Fill.Solid()
        label_shape.Fill.ForeColor.RGB = bgr(NAVY if active else WHITE)
        label_shape.Line.ForeColor.RGB = bgr(COBALT)
        label_shape.Line.Weight = 0.8
        set_text(label_shape, label, 8.5, WHITE if active else BLUE, bold=True, margin=5)
        return halo, pin, label_shape
    return halo, pin, None


def add_card(slide, left, top, width, height, title, partner, body, status, index):
    shadow = slide.Shapes.AddShape(5, left + 3, top + 4, width, height)
    shadow.Name = f"CARD_{index}_SHADOW"
    set_corner_radius(shadow, 0.08)
    shadow.Fill.Solid()
    shadow.Fill.ForeColor.RGB = bgr(NAVY)
    shadow.Fill.Transparency = 0.84
    shadow.Line.Visible = 0
    card = slide.Shapes.AddShape(5, left, top, width, height)
    card.Name = f"CARD_{index}_BASE"
    set_corner_radius(card, 0.08)
    card.Fill.Solid()
    card.Fill.ForeColor.RGB = bgr(WHITE)
    card.Line.ForeColor.RGB = bgr(COBALT)
    card.Line.Weight = 1.1
    title_shape = add_text(slide, title.upper(), left + 12, top + 9, width * .52, 19, 9.5, BLUE, bold=True, name=f"CARD_{index}_TITLE")
    partner_shape = add_text(slide, partner, left + width * .49, top + 9, width * .47 - 12, 19, 8.5, MUTED, bold=True, name=f"CARD_{index}_PARTNER")
    partner_shape.TextFrame2.TextRange.ParagraphFormat.Alignment = 3
    body_shape = add_text(slide, body, left + 12, top + 31, width - 24, height - 58, 8.1, INK, name=f"CARD_{index}_BODY")
    status_bar = slide.Shapes.AddShape(5, left + 9, top + height - 22, width - 18, 14)
    status_bar.Name = f"CARD_{index}_STATUS"
    status_bar.Fill.Solid()
    set_corner_radius(status_bar, 0.08)
    status_bar.Fill.ForeColor.RGB = bgr(PALE)
    status_bar.Line.Visible = 0
    set_text(status_bar, status.upper(), 7.3, BLUE, bold=True, margin=1.5)
    status_bar.TextFrame2.TextRange.ParagraphFormat.Alignment = 2
    names = [
        shadow.Name, card.Name, title_shape.Name, partner_shape.Name,
        body_shape.Name, status_bar.Name,
    ]
    group = slide.Shapes.Range(names).Group()
    group.Name = f"CARD_{index}"
    return group


CARDS = {
    "EURO": (
        "Евросистема", "Pontes",
        "ЕЦБ запустил блокчейн-платформу для расчётов в деньгах центрального банка; подключено 15+ организаций.",
        "Запущен",
    ),
    "UK": (
        "Великобритания", "Digital Gilt + LSE",
        "Готовится пилот по выпуску токенизированных гособлигаций. LSE и Payward планируют листинг токенов xStocks, обеспеченных публичными акциями.",
        "План запуска",
    ),
    "INTL": (
        "Международные расчёты", "SWIFT + Agoria",
        "SWIFT: HSBC и Standard Chartered провели трансграничные операции с токенизированными депозитами. Agoria: 30 транзакций, 17 сценариев, 5 регуляторов и 20+ банков.",
        "Реальные операции / тестирование",
    ),
    "HK": (
        "Гонконг", "Ensemble / BlackRock",
        "Ensemble продолжает эксперименты в песочнице. BlackRock запустил токенизированный фонд денежного рынка; профессиональные инвесторы используют HKD.",
        "Эксперименты / запуск",
    ),
    "INDIA": (
        "Индия", "Demat 2.0",
        "Начат пилот платформы для токенизации корпоративных облигаций Demat 2.0.",
        "Пилотирование",
    ),
    "AUS": (
        "Австралия", "Резервный банк",
        "Запущены консультации по расчётам токенизированными активами, стейблкоинами и банковскими депозитами. РБА пока не видит оснований для розничной CBDC.",
        "Консультации",
    ),
}


def animate_cards(slide, card_indices, constants, *, automatic=False):
    sequence = slide.TimeLine.MainSequence
    for ordinal, index in enumerate(card_indices):
        shape = slide.Shapes(f"CARD_{index}")
        trigger = constants.msoAnimTriggerAfterPrevious if automatic else constants.msoAnimTriggerOnPageClick
        effect = sequence.AddEffect(shape, constants.msoAnimEffectFade, 0, trigger)
        effect.Timing.Duration = 0.32
        if automatic:
            effect.Timing.TriggerDelayTime = 0.18 if ordinal else 0.12


def transition_morph(slide):
    # Morph by object. Constant is absent in some generated pywin32 caches.
    slide.SlideShowTransition.EntryEffect = 3954
    slide.SlideShowTransition.Duration = 1.25
    slide.SlideShowTransition.AdvanceOnClick = -1


def overview(slide, constants):
    add_header(slide)
    geometry = (28, 105, 904, 424)
    add_map(slide, *geometry)
    sequence = slide.TimeLine.MainSequence
    for key in POINTS:
        halo, pin, label = add_pin(slide, key, geometry, show_label=True)
        first = sequence.AddEffect(halo, constants.msoAnimEffectFade, 0, constants.msoAnimTriggerAfterPrevious)
        first.Timing.Duration = 0.20
        for shape in (pin, label):
            effect = sequence.AddEffect(shape, constants.msoAnimEffectFade, 0, constants.msoAnimTriggerWithPrevious)
            effect.Timing.Duration = 0.20


def europe(slide, constants):
    add_header(slide, "Европа и международная инфраструктура")
    geometry = (-290, 80, 1440, 675)
    add_map(slide, *geometry)
    for key in POINTS:
        add_pin(slide, key, geometry, active=key in {"EURO", "UK", "INTL"}, show_label=key in {"EURO", "UK", "INTL"})
    add_card(slide, 40, 365, 282, 142, *CARDS["EURO"], 1)
    add_card(slide, 339, 365, 282, 142, *CARDS["UK"], 2)
    add_card(slide, 638, 365, 282, 142, *CARDS["INTL"], 3)
    animate_cards(slide, [1, 2, 3], constants, automatic=True)
    transition_morph(slide)


def asia(slide, constants):
    add_header(slide, "Азия")
    geometry = (-1150, 45, 1810, 848)
    add_map(slide, *geometry)
    for key in POINTS:
        add_pin(slide, key, geometry, active=key in {"HK", "INDIA"}, show_label=key in {"HK", "INDIA"})
    add_card(slide, 520, 188, 400, 142, *CARDS["HK"], 4)
    add_card(slide, 520, 352, 400, 134, *CARDS["INDIA"], 5)
    animate_cards(slide, [4, 5], constants)
    transition_morph(slide)


def australia(slide, constants):
    add_header(slide, "Австралия")
    geometry = (-1040, -400, 2100, 984)
    add_map(slide, *geometry)
    for key in POINTS:
        add_pin(slide, key, geometry, active=key == "AUS", show_label=key == "AUS")
    add_card(slide, 40, 300, 480, 157, *CARDS["AUS"], 6)
    animate_cards(slide, [6], constants)
    transition_morph(slide)


def main():
    OUTPUT.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(SOURCE, OUTPUT)
    pythoncom.CoInitialize()
    app = None
    presentation = None
    try:
        app = win32com.client.gencache.EnsureDispatch("PowerPoint.Application")
        app.Visible = True
        app.DisplayAlerts = 1
        constants = win32com.client.constants
        presentation = app.Presentations.Open(str(OUTPUT), ReadOnly=False, Untitled=False, WithWindow=False)
        builders = [overview, europe, asia, australia]
        for offset, builder in enumerate(builders):
            slide = presentation.Slides.Add(6 + offset, 12)  # ppLayoutBlank, before Questions
            slide.FollowMasterBackground = 0
            slide.Background.Fill.Solid()
            slide.Background.Fill.ForeColor.RGB = bgr((0xF7, 0xF9, 0xFC))
            builder(slide, constants)
        presentation.Save()
        print(OUTPUT)
    finally:
        if presentation is not None:
            presentation.Close()
        if app is not None:
            app.Quit()
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    main()
