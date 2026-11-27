from __future__ import annotations

import hashlib
import json
import math
import re
import zipfile
from collections import Counter
from copy import deepcopy
from pathlib import Path

import win32com.client
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Emu, Mm, Pt


ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "output" / "asros-transfer" / "source" / "ПКСК_презентация_без_изменения_содержания.pptx"
GUIDE = ROOT / "input" / "Гайдлайны ДФТ презентация 1.5.1.pptx"
OUT_DIR = ROOT / "output" / "pksk-dft-style"
STAGE = OUT_DIR / "stage-with-dft-master.pptx"
OUTPUT = OUT_DIR / "ПКСК_презентация_в_стиле_ДФТ_ЦБ.pptx"
REPORT = OUT_DIR / "validation-report.json"

MEDIUM = "CB_Stem Medium"
LIGHT = "CB_Stem Light"
INK = RGBColor(0x20, 0x20, 0x20)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
CB_BLUE = RGBColor(0x00, 0x88, 0xBB)
CB_CYAN = RGBColor(0x00, 0xBB, 0xEE)
NAVY = RGBColor(0x20, 0x43, 0x63)
CARD = RGBColor(0xF3, 0xF3, 0xF7)
WARM = RGBColor(0xFF, 0xF6, 0xE7)
LINE = RGBColor(0xD9, 0xD9, 0xD9)
MUTED_TEXT = RGBColor(0x67, 0x72, 0x80)
EMU_PER_MM = 36000
ALLOWED = {10, 12, 14, 18, 28}


def iter_shapes(shapes):
    for shape in shapes:
        yield shape
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from iter_shapes(shape.shapes)


def round_mm(value: int, step: float = 0.1) -> Emu:
    return Emu(round((value / EMU_PER_MM) / step) * step * EMU_PER_MM)


def inventory(prs: Presentation) -> Counter[str]:
    return Counter(
        shape.text for slide in prs.slides for shape in iter_shapes(slide.shapes)
        if getattr(shape, "has_text_frame", False) and shape.text.strip()
    )


def content_inventory(prs: Presentation) -> Counter[str]:
    result: Counter[str] = Counter()
    for slide_number, slide in enumerate(prs.slides, 1):
        for shape in iter_shapes(slide.shapes):
            if not getattr(shape, "has_text_frame", False) or not shape.text.strip():
                continue
            text = shape.text
            rubric = slide_number > 1 and shape.top < Mm(14) and len(text.strip()) < 90
            footer = shape.top > Mm(178)
            if not rubric and not footer:
                result[text] += 1
    return result


def media(path: Path) -> Counter[str]:
    with zipfile.ZipFile(path) as archive:
        return Counter(
            hashlib.sha256(archive.read(name)).hexdigest()
            for name in archive.namelist()
            if name.startswith("ppt/media/") and not name.endswith("/")
        )


def apply_real_master() -> None:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    app = win32com.client.DispatchEx("PowerPoint.Application")
    deck = app.Presentations.Open(str(SOURCE.resolve()), WithWindow=False)
    try:
        deck.ApplyTemplate(str(GUIDE.resolve()))
        for index in range(1, deck.Slides.Count + 1):
            slide = deck.Slides(index)
            # Real DFT masters: 1 is cyan title, 4 is a clean white content
            # layout with logo/page chrome but without an editable title prompt.
            slide.CustomLayout = deck.SlideMaster.CustomLayouts(1 if index == 1 else 4)
            slide.FollowMasterBackground = True
            slide.DisplayMasterShapes = True
        deck.SaveAs(str(STAGE.resolve()))
    finally:
        deck.Close()
        app.Quit()


def remove_source_chrome(slide, slide_number: int) -> None:
    for shape in list(slide.shapes):
        text = shape.text.strip() if getattr(shape, "has_text_frame", False) else ""
        rubric = slide_number > 1 and shape.top < Mm(14) and len(text) < 90
        footer = shape.top > Mm(178)
        old_accent = shape.left < Mm(8) and shape.width < Mm(5)
        if rubric or footer or old_accent:
            slide.shapes._spTree.remove(shape._element)


def title_id(slide, slide_number: int) -> int | None:
    candidates = [
        shape for shape in slide.shapes
        if getattr(shape, "has_text_frame", False) and shape.text.strip()
        and shape.top < (Mm(80) if slide_number == 1 else Mm(36))
    ]
    if not candidates:
        return None
    return max(candidates, key=lambda s: (s.height, len(s.text))).shape_id


def component_subtitle_ids(slide) -> set[int]:
    text_shapes = [
        s for s in iter_shapes(slide.shapes)
        if getattr(s, "has_text_frame", False) and s.text.strip()
    ]
    badges = [s for s in text_shapes if re.fullmatch(r"\d{1,2}", s.text.strip())]
    result: set[int] = set()
    for badge in badges:
        candidates = [
            s for s in text_shapes
            if s.shape_id != badge.shape_id and s.left >= badge.left + badge.width
            and abs((s.top + s.height / 2) - (badge.top + badge.height / 2)) < Mm(12)
            and s.left - (badge.left + badge.width) < Mm(16)
        ]
        if candidates:
            result.add(min(candidates, key=lambda s: (s.left, abs(s.top - badge.top))).shape_id)
    return result


def role(shape, title_shape_id: int | None, slide_number: int, subtitle_ids: set[int]) -> str:
    text = shape.text.strip()
    if shape.shape_id == title_shape_id:
        return "title"
    if shape.shape_id in subtitle_ids:
        return "subtitle"
    if slide_number == 1:
        return "subtitle" if shape.top < Mm(150) else "body"
    if text.isdigit():
        return "badge"
    if re.search(r"https?://|www\.|@", text.lower()):
        return "link"
    width = shape.width / EMU_PER_MM
    height = shape.height / EMU_PER_MM
    if height <= 5.5:
        return "link"
    bold = any(run.font.bold is True for p in shape.text_frame.paragraphs for run in p.runs)
    capacity_18 = max(1, int(width / 3.0)) * max(1, int(height / 7.4))
    if bold and len(text) <= min(90, capacity_18):
        return "subtitle"
    density = len(text) / max(1.0, width * height)
    return "dense" if len(text) > 210 or density > 0.24 or height < 8 else "body"


def style_text(shape, text_role: str, on_blue: bool = False) -> None:
    size = {"title": 28, "subtitle": 18, "body": 14, "dense": 12, "link": 10, "badge": 14}[text_role]
    tf = shape.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    px = 0.5 if text_role == "link" else 1.0
    py = 0.2 if text_role == "link" else 0.5
    tf.margin_left = tf.margin_right = Mm(px)
    tf.margin_top = tf.margin_bottom = Mm(py)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE if text_role in {"title", "subtitle", "badge"} else MSO_ANCHOR.TOP
    for paragraph in tf.paragraphs:
        paragraph.space_before = Pt(0)
        paragraph.space_after = Pt(0 if text_role in {"title", "subtitle", "link"} else 2)
        paragraph.line_spacing = 1.0
        for run in paragraph.runs:
            run.font.name = MEDIUM if text_role in {"title", "subtitle", "badge"} else LIGHT
            run.font.size = Pt(size)
            run.font.bold = False
            if on_blue or text_role == "badge":
                run.font.color.rgb = WHITE
            elif text_role == "title":
                run.font.color.rgb = CB_BLUE
            else:
                run.font.color.rgb = INK


def style_table(shape) -> None:
    table = shape.table
    dense = len(table.rows) > 7 or len(table.columns) > 4
    for row_index, row in enumerate(table.rows):
        for cell in row.cells:
            cell.margin_left = cell.margin_right = Mm(1.4)
            cell.margin_top = cell.margin_bottom = Mm(0.6)
            cell.fill.solid()
            cell.fill.fore_color.rgb = CB_BLUE if row_index == 0 else (WHITE if row_index % 2 else CARD)
            for paragraph in cell.text_frame.paragraphs:
                paragraph.space_after = Pt(0)
                paragraph.line_spacing = 1.0
                for run in paragraph.runs:
                    run.font.name = MEDIUM if row_index == 0 else LIGHT
                    run.font.size = Pt(10 if dense else 12)
                    run.font.bold = False
                    run.font.color.rgb = WHITE if row_index == 0 else INK


def style_geometry(shape, slide_number: int) -> None:
    if shape.shape_type != MSO_SHAPE_TYPE.AUTO_SHAPE:
        return
    try:
        if shape.auto_shape_type in {MSO_SHAPE.RECTANGLE, MSO_SHAPE.ROUNDED_RECTANGLE}:
            if shape.width > Mm(32) and shape.height > Mm(10) and shape.top > Mm(30):
                shape.auto_shape_type = MSO_SHAPE.ROUNDED_RECTANGLE
                shape.fill.solid()
                shape.fill.fore_color.rgb = CARD
                shape.line.color.rgb = LINE
                shape.line.width = Pt(0.5)
                try:
                    shape.adjustments[0] = 0.04
                except (IndexError, ValueError):
                    pass
            elif shape.width < Mm(20) and shape.height < Mm(14):
                shape.auto_shape_type = MSO_SHAPE.ROUNDED_RECTANGLE
                shape.fill.solid()
                shape.fill.fore_color.rgb = CB_BLUE
                shape.line.fill.background()
    except (AttributeError, ValueError):
        pass

    # Existing component dividers become the same neutral 0.5 pt rule used
    # in the guideline card examples.
    try:
        if shape.width > Mm(20) and shape.height < Mm(1.2):
            shape.fill.solid()
            shape.fill.fore_color.rgb = LINE
            shape.line.fill.background()
    except (AttributeError, ValueError):
        pass


def layout_card_components(slide) -> None:
    """Rebuild three/two-column source cards as deterministic Auto Layout."""
    cards = [
        s for s in slide.shapes
        if s.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE
        and not (getattr(s, "has_text_frame", False) and s.text.strip())
        and Mm(88) <= s.width <= Mm(160) and s.height >= Mm(80)
    ]
    for card in sorted(cards, key=lambda s: s.left):
        inside = [
            s for s in slide.shapes
            if s.shape_id != card.shape_id
            and card.left <= s.left + s.width / 2 <= card.left + card.width
            and card.top <= s.top + s.height / 2 <= card.top + card.height
        ]
        text_shapes = [s for s in inside if getattr(s, "has_text_frame", False) and s.text.strip()]
        badge_text = next((s for s in text_shapes if re.fullmatch(r"\d{1,2}", s.text.strip())), None)
        if badge_text is None:
            continue
        header_candidates = [
            s for s in text_shapes if s.shape_id != badge_text.shape_id
            and s.left > badge_text.left and s.top < card.top + Mm(28)
        ]
        if not header_candidates:
            continue
        header = min(header_candidates, key=lambda s: (s.top, s.left))
        divider = next((s for s in inside if s.width > Mm(50) and s.height < Mm(1)), None)
        badge_bg = next((
            s for s in inside if not (getattr(s, "has_text_frame", False) and s.text.strip())
            and s.width < Mm(20) and s.height < Mm(15)
        ), None)
        callout_bg = next((
            s for s in inside if not (getattr(s, "has_text_frame", False) and s.text.strip())
            and s.width > Mm(65) and Mm(10) < s.height < Mm(32) and s.top > card.top + card.height * 0.65
        ), None)
        callout_text = None
        if callout_bg is not None:
            callout_text = next((
                s for s in text_shapes if s.shape_id not in {badge_text.shape_id, header.shape_id}
                and s.top >= callout_bg.top - Mm(3)
            ), None)

        card.fill.solid(); card.fill.fore_color.rgb = CARD
        card.line.color.rgb = LINE; card.line.width = Pt(0.5)
        try:
            card.adjustments[0] = 0.035
        except (IndexError, ValueError):
            pass

        bx, by = card.left + Mm(4.8), card.top + Mm(5)
        if badge_bg is not None:
            badge_bg.left, badge_bg.top, badge_bg.width, badge_bg.height = bx, by, Mm(12.5), Mm(10)
            badge_bg.fill.solid(); badge_bg.fill.fore_color.rgb = CB_BLUE
            badge_bg.line.fill.background()
            try:
                badge_bg.adjustments[0] = 0.18
            except (IndexError, ValueError):
                pass
        badge_text.left, badge_text.top, badge_text.width, badge_text.height = bx, by, Mm(12.5), Mm(10)
        badge_text.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        for paragraph in badge_text.text_frame.paragraphs:
            paragraph.alignment = PP_ALIGN.CENTER
        style_text(badge_text, "badge")

        header.left, header.top = card.left + Mm(21), card.top + Mm(4.5)
        header.width, header.height = card.width - Mm(26), Mm(31)
        style_text(header, "subtitle")
        if divider is not None:
            divider.left, divider.top = card.left + Mm(4.8), card.top + Mm(38)
            divider.width, divider.height = card.width - Mm(9.6), Pt(0.8)
            divider.fill.solid(); divider.fill.fore_color.rgb = RGBColor(0xC8, 0xCD, 0xD3); divider.line.fill.background()
        rule = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE,
            card.left + Mm(4.8), card.top + Mm(38), card.width - Mm(9.6), Pt(0.8),
        )
        rule.fill.solid(); rule.fill.fore_color.rgb = RGBColor(0xC8, 0xCD, 0xD3)
        rule.line.fill.background()

        callout_top = card.top + card.height - Mm(28) if callout_bg is not None else card.top + card.height - Mm(5)
        if callout_bg is not None:
            callout_bg.left, callout_bg.top = card.left + Mm(4.8), callout_top
            callout_bg.width, callout_bg.height = card.width - Mm(9.6), Mm(23)
            callout_bg.fill.solid(); callout_bg.fill.fore_color.rgb = WHITE
            callout_bg.line.color.rgb = LINE; callout_bg.line.width = Pt(0.5)
            try:
                callout_bg.adjustments[0] = 0.06
            except (IndexError, ValueError):
                pass
        if callout_text is not None and callout_bg is not None:
            callout_text.left, callout_text.top = callout_bg.left + Mm(3), callout_bg.top + Mm(2.5)
            callout_text.width, callout_text.height = callout_bg.width - Mm(6), callout_bg.height - Mm(5)
            style_text(callout_text, "dense")

        body = [
            s for s in text_shapes
            if s.shape_id not in {badge_text.shape_id, header.shape_id}
            and (callout_text is None or s.shape_id != callout_text.shape_id)
        ]
        cursor = card.top + Mm(42)
        body_width = card.width - Mm(11)
        for item in sorted(body, key=lambda s: (s.top, s.left)):
            chars_per_line = max(14, int((body_width / EMU_PER_MM) / 3.2))
            lines = max(1, math.ceil(len(item.text.strip()) / chars_per_line))
            height_mm = max(8.0, lines * 6.4)
            remaining = (callout_top - Mm(4) - cursor) / EMU_PER_MM
            use_dense = height_mm > remaining or len(item.text) > 90
            if use_dense:
                chars_per_line = max(16, int((body_width / EMU_PER_MM) / 2.6))
                lines = max(1, math.ceil(len(item.text.strip()) / chars_per_line))
                height_mm = max(7.0, lines * 5.3)
            item.left, item.top, item.width, item.height = card.left + Mm(5.5), cursor, body_width, Mm(height_mm)
            style_text(item, "dense" if use_dense else "body")
            cursor += Mm(height_mm + 3.5)


def reorder_story(prs: Presentation) -> None:
    # Cover, introduction, four fork slides, questions and one consolidated
    # roadmap. Schedule tables and source-only annotations are intentionally
    # removed because they repeat the same material or are outside the brief.
    order = [0, 12, 1, 2, 3, 4, 5, 6]
    slide_ids = list(prs.slides._sldIdLst)
    for slide_id in slide_ids:
        prs.slides._sldIdLst.remove(slide_id)
    for index in order:
        prs.slides._sldIdLst.append(slide_ids[index])


def add_textbox(slide, text: str, x: float, y: float, w: float, h: float, *, size: int, medium: bool, color=INK):
    box = slide.shapes.add_textbox(Mm(x), Mm(y), Mm(w), Mm(h))
    box.text_frame.clear(); box.text_frame.text = text
    box.text_frame.word_wrap = True
    box.text_frame.margin_left = box.text_frame.margin_right = Mm(1)
    box.text_frame.margin_top = box.text_frame.margin_bottom = Mm(0.5)
    for paragraph in box.text_frame.paragraphs:
        paragraph.space_after = Pt(0); paragraph.line_spacing = 1.0
        for run in paragraph.runs:
            run.font.name = MEDIUM if medium else LIGHT
            run.font.size = Pt(size); run.font.bold = False; run.font.color.rgb = color
    return box


def build_roadmap_timeline(slide) -> None:
    # Remove the detailed list: its core information is consolidated below.
    for shape in list(slide.shapes):
        slide.shapes._spTree.remove(shape._element)
    title = add_textbox(slide, "Этапы разработки MVP ПКСК", 13, 25.5, 300, 13, size=28, medium=True, color=CB_BLUE)
    title.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE

    stages = [
        ("Проработка концепции MVP (3 мес)", "01.12.2026 — 01.03.2027"),
        ("Разработка клиентского пути (1 мес)", "11.01.2027 — 19.02.2027"),
        ("Рабочая группа банков — участников MVP (3 мес)", "02.03.2027 — 31.05.2027"),
        ("Бизнес-процессы и ФТ (3 мес)", "01.06.2027 — 07.09.2027"),
        ("Архитектурное решение (4 мес)", "08.09.2027 — 24.12.2027"),
        ("Оборудование для развёртывания (4 мес)", "27.12.2027 — 26.04.2028"),
        ("Разработка и внутреннее тестирование (7 мес)", "27.12.2027 — 07.07.2028"),
        ("Развёртывание в ЗПЭ (1 мес)", "10.07.2028 — 04.08.2028"),
    ]
    centers = [52, 130, 208, 286]
    for row in range(2):
        line_y = 96 if row == 0 else 161
        rail = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Mm(52), Mm(line_y), Mm(234), Pt(1.5))
        rail.fill.solid(); rail.fill.fore_color.rgb = CB_CYAN; rail.line.fill.background()
        for col, center in enumerate(centers):
            index = row * 4 + col
            card_y = 47 if row == 0 else 112
            card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Mm(center - 35), Mm(card_y), Mm(70), Mm(39))
            card.fill.solid(); card.fill.fore_color.rgb = CARD
            card.line.color.rgb = LINE; card.line.width = Pt(0.5)
            try: card.adjustments[0] = 0.04
            except (IndexError, ValueError): pass
            add_textbox(slide, stages[index][0], center - 31, card_y + 3, 62, 22, size=12, medium=True)
            add_textbox(slide, stages[index][1], center - 31, card_y + 27, 62, 7, size=10, medium=False, color=MUTED_TEXT)
            node = slide.shapes.add_shape(MSO_SHAPE.OVAL, Mm(center - 5), Mm(line_y - 4.7), Mm(10), Mm(10))
            node.fill.solid(); node.fill.fore_color.rgb = CB_BLUE; node.line.fill.background()
            node.text_frame.clear(); node.text_frame.text = str(index + 1)
            node.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
            for paragraph in node.text_frame.paragraphs: paragraph.alignment = PP_ALIGN.CENTER
            style_text(node, "link", True)


def build_question_cards(slide, guide: Presentation) -> None:
    panels = [
        s for s in slide.shapes
        if s.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE
        and not (getattr(s, "has_text_frame", False) and s.text.strip())
        and s.width > Mm(250) and s.height > Mm(20)
    ]
    panels = sorted(panels, key=lambda s: s.top)[:2]
    question_texts = [
        s for s in slide.shapes
        if getattr(s, "has_text_frame", False) and " – " in s.text
    ]
    question_texts = sorted(question_texts, key=lambda s: s.top)[:2]
    # Reuse actual grouped pictograms from the guideline rather than drawing
    # new decorative symbols.
    icon_sources = [
        s for s in guide.slides[26].shapes
        if s.shape_type == MSO_SHAPE_TYPE.GROUP
        and abs(s.width - Mm(12)) < Mm(1)
        and abs(s.height - Mm(12)) < Mm(1)
    ][:2]
    # Remove the old numbered markers: the guide pictograms replace them.
    for shape in list(slide.shapes):
        text = shape.text.strip() if getattr(shape, "has_text_frame", False) else ""
        small_marker = (
            shape.width < Mm(25) and shape.height < Mm(25)
            and shape.left < Mm(50) and shape.top > Mm(35)
        )
        if (text.isdigit() or small_marker) and shape not in panels:
            slide.shapes._spTree.remove(shape._element)
    for index, (panel, source_text) in enumerate(zip(panels, question_texts)):
        y = 47 + index * 61
        panel.left, panel.top, panel.width, panel.height = Mm(15.5), Mm(y), Mm(307), Mm(52)
        panel.fill.solid(); panel.fill.fore_color.rgb = CARD
        panel.line.color.rgb = LINE; panel.line.width = Pt(0.5)
        try: panel.adjustments[0] = 0.035
        except (IndexError, ValueError): pass
        parts = source_text.text.split(" – ", 1)
        source_text.text = parts[0]
        source_text.left, source_text.top, source_text.width, source_text.height = Mm(47), Mm(y + 7), Mm(265), Mm(10)
        style_text(source_text, "subtitle")
        body_h = 21 if index == 0 else 13
        add_textbox(slide, parts[1], 47, y + 21, 265, body_h, size=14, medium=False)
        badge = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Mm(22), Mm(y + 7), Mm(16), Mm(16))
        badge.fill.solid(); badge.fill.fore_color.rgb = NAVY
        badge.line.fill.background()
        try: badge.adjustments[0] = 0.12
        except (IndexError, ValueError): pass
        icon_el = deepcopy(icon_sources[index]._element)
        slide.shapes._spTree.insert_element_before(icon_el, "p:extLst")
        icon = slide.shapes[-1]
        icon.left, icon.top, icon.width, icon.height = Mm(24), Mm(y + 9), Mm(12), Mm(12)
    notes = [
        s for s in slide.shapes
        if getattr(s, "has_text_frame", False) and "С учетом выбора" in s.text
    ]
    if notes:
        note = notes[0]
        note.left, note.top, note.width, note.height = Mm(47), Mm(143), Mm(265), Mm(15)
        style_text(note, "dense")


def constrain(shape) -> None:
    shape.left = round_mm(max(0, shape.left))
    shape.top = round_mm(max(0, shape.top))
    shape.width = round_mm(shape.width)
    shape.height = round_mm(shape.height)
    right, bottom = Mm(326), Mm(177)
    if shape.left < right and shape.left + shape.width > right:
        shape.width = round_mm(right - shape.left)
    if shape.top < bottom and shape.top + shape.height > bottom:
        shape.height = round_mm(bottom - shape.top)


def fit_and_validate(path: Path) -> list[dict]:
    app = win32com.client.DispatchEx("PowerPoint.Application")
    deck = app.Presentations.Open(str(path.resolve()), WithWindow=False)
    issues: list[dict] = []
    grid = 0.1 * 72 / 25.4
    right = 326 * 72 / 25.4
    bottom = 177 * 72 / 25.4
    try:
        try:
            deck.EmbedTrueTypeFonts = True
        except Exception:
            pass
        for si in range(1, deck.Slides.Count + 1):
            for shape in deck.Slides(si).Shapes:
                try:
                    if not (shape.HasTextFrame and shape.TextFrame2.HasText):
                        continue
                    frame = shape.TextFrame2
                    text = frame.TextRange
                    need_w = text.BoundWidth + frame.MarginLeft + frame.MarginRight + 1.5
                    need_h = text.BoundHeight + frame.MarginTop + frame.MarginBottom + 1.5
                    if shape.Left < right and need_w > shape.Width:
                        shape.Width = min(need_w, right - shape.Left)
                    if shape.Top < bottom and need_h > shape.Height:
                        if shape.Top + need_h <= bottom:
                            shape.Height = need_h
                        else:
                            shape.Top = max(0, bottom - need_h)
                            shape.Height = need_h
                    shape.Left = round(shape.Left / grid) * grid
                    shape.Top = round(shape.Top / grid) * grid
                    shape.Width = round(shape.Width / grid) * grid
                    shape.Height = round(shape.Height / grid) * grid
                    aw = shape.Width - frame.MarginLeft - frame.MarginRight
                    ah = shape.Height - frame.MarginTop - frame.MarginBottom
                    if text.BoundWidth > aw + 1 or text.BoundHeight > ah + 1:
                        issues.append({"slide": si, "shape": shape.Name, "text": text.Text[:100]})
                except Exception:
                    continue
        deck.Save()
    finally:
        deck.Close()
        app.Quit()
    return issues


def main() -> None:
    source_prs = Presentation(SOURCE)
    source_text = content_inventory(source_prs)
    source_media = media(SOURCE)
    apply_real_master()
    prs = Presentation(STAGE)
    reorder_story(prs)
    guide = Presentation(GUIDE)
    prs.core_properties.title = "Архитектурные развилки ПКСК — стиль ДФТ Банка России"
    for slide_number, slide in enumerate(prs.slides, 1):
        remove_source_chrome(slide, slide_number)
        if slide_number == 8:
            build_roadmap_timeline(slide)
            continue
        for shape in list(slide.shapes):
            if shape.is_placeholder and (not getattr(shape, "has_text_frame", False) or not shape.text.strip()):
                slide.shapes._spTree.remove(shape._element)
        tid = title_id(slide, slide_number)
        subtitle_ids = component_subtitle_ids(slide)
        text_shapes = [s for s in iter_shapes(slide.shapes) if getattr(s, "has_text_frame", False) and s.text.strip()]
        if slide_number == 1:
            for shape in list(slide.shapes):
                if shape.width > Mm(250) and shape.height < Mm(1.5):
                    slide.shapes._spTree.remove(shape._element)
            # Match the real title master composition from the guideline.
            ordered = sorted(text_shapes, key=lambda s: (s.top, s.left))
            positions = [(174, 102, 145, 22), (174, 132, 145, 14), (174, 158, 145, 10)]
            for shape, (x, y, w, h) in zip(ordered, positions):
                shape.left, shape.top, shape.width, shape.height = Mm(x), Mm(y), Mm(w), Mm(h)
                style_text(shape, "title" if shape.shape_id == tid else ("subtitle" if y < 150 else "body"), False)
                constrain(shape)
            continue
        for shape in list(iter_shapes(slide.shapes)):
            if shape.shape_type == MSO_SHAPE_TYPE.TABLE:
                style_table(shape)
                constrain(shape)
                continue
            style_geometry(shape, slide_number)
            if getattr(shape, "has_text_frame", False) and shape.text.strip():
                r = role(shape, tid, slide_number, subtitle_ids)
                style_text(shape, r)
                if r == "title":
                    shape.left, shape.top, shape.width, shape.height = Mm(13), Mm(25.5), Mm(300), Mm(13)
            constrain(shape)
        layout_card_components(slide)
        if slide_number == 7:
            build_question_cards(slide, guide)
    prs.save(OUTPUT)
    overflow = fit_and_validate(OUTPUT)
    result = Presentation(OUTPUT)
    result_text = inventory(result)
    result_media = media(OUTPUT)
    # Master logo media is allowed; all source media must remain.
    sizes, fonts = Counter(), Counter()
    for slide in result.slides:
        for shape in iter_shapes(slide.shapes):
            frames = []
            if shape.shape_type == MSO_SHAPE_TYPE.TABLE:
                frames = [c.text_frame for row in shape.table.rows for c in row.cells]
            elif getattr(shape, "has_text_frame", False):
                frames = [shape.text_frame]
            for frame in frames:
                for paragraph in frame.paragraphs:
                    for run in paragraph.runs:
                        if run.font.size:
                            sizes[round(run.font.size.pt)] += 1
                        if run.font.name:
                            fonts[run.font.name] += 1
    report = {
        "source": str(SOURCE), "guide": str(GUIDE), "output": str(OUTPUT),
        "slides": len(result.slides),
        "missing_text": list((source_text - result_text).elements()),
        "missing_source_media": list((source_media - result_media).elements()),
        "fonts": dict(fonts), "sizes": dict(sorted(sizes.items())),
        "allowed_sizes_only": set(sizes).issubset(ALLOWED),
        "overflow": overflow,
        "content_preserved": not (source_text - result_text) and not (source_media - result_media),
    }
    REPORT.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(report, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
