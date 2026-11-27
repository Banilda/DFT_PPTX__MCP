from __future__ import annotations

import hashlib
import json
import re
import zipfile
from collections import Counter
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Emu, Mm, Pt


ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "output" / "asros-transfer" / "source" / "ПКСК_презентация_без_изменения_содержания.pptx"
OUT_DIR = ROOT / "output" / "pksk-cb-style"
OUTPUT = OUT_DIR / "ПКСК_презентация_в_стиле_ЦБ.pptx"
REPORT = OUT_DIR / "content-preservation-report.json"

INK = RGBColor(0x20, 0x23, 0x2A)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
CANVAS = RGBColor(0xF5, 0xF6, 0xF8)
MUTED = RGBColor(0xEA, 0xEB, 0xF0)
BLUE = RGBColor(0x32, 0x48, 0x8E)
PERIWINKLE = RGBColor(0x85, 0x9E, 0xDB)
PURPLE = RGBColor(0x81, 0x55, 0xFF)
ORANGE = RGBColor(0xFE, 0x60, 0x1F)
CYAN = RGBColor(0x00, 0xD7, 0xE2)
LINE = RGBColor(0xD7, 0xD9, 0xE1)

MEDIUM = "CB Stem Medium"
LIGHT = "CB Stem Light"
ALLOWED_SIZES = {10, 12, 14, 18, 28}
EMU_PER_MM = 36000


def iter_shapes(shapes):
    for shape in shapes:
        yield shape
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from iter_shapes(shape.shapes)


def round_mm(value: int, step: float = 0.1) -> Emu:
    mm = value / EMU_PER_MM
    return Emu(round(mm / step) * step * EMU_PER_MM)


def set_fill(shape, color: RGBColor) -> None:
    shape.fill.solid()
    shape.fill.fore_color.rgb = color


def no_line(shape) -> None:
    try:
        shape.line.fill.background()
    except (AttributeError, ValueError):
        pass


def send_to_back(slide, shape) -> None:
    tree = slide.shapes._spTree
    tree.remove(shape._element)
    tree.insert(2, shape._element)


def add_full_background(slide, color: RGBColor) -> None:
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Mm(338.67), Mm(190.5))
    set_fill(bg, color)
    no_line(bg)
    send_to_back(slide, bg)


def text_inventory(prs: Presentation) -> Counter[str]:
    return Counter(
        shape.text
        for slide in prs.slides
        for shape in iter_shapes(slide.shapes)
        if getattr(shape, "has_text_frame", False) and shape.text.strip()
    )


def media_hashes(path: Path) -> Counter[str]:
    with zipfile.ZipFile(path) as archive:
        return Counter(
            hashlib.sha256(archive.read(name)).hexdigest()
            for name in archive.namelist()
            if name.startswith("ppt/media/") and not name.endswith("/")
        )


def is_link(text: str) -> bool:
    lower = text.lower()
    return "http://" in lower or "https://" in lower or "www." in lower or "@" in lower


def find_slide_title_id(slide, slide_number: int) -> int | None:
    candidates = [
        shape for shape in slide.shapes
        if getattr(shape, "has_text_frame", False) and shape.text.strip()
        and shape.left < Mm(180)
        and shape.top < (Mm(75) if slide_number == 1 else Mm(30))
    ]
    if not candidates:
        return None
    if slide_number == 1:
        return max(candidates, key=lambda s: (s.height, len(s.text))).shape_id
    # The small rubric sits above the actual slide headline.
    return max(candidates, key=lambda s: (s.top, s.height, len(s.text))).shape_id


def role_for(shape, slide_number: int, title_shape_id: int | None) -> str:
    text = shape.text.strip() if getattr(shape, "has_text_frame", False) else ""
    if title_shape_id is not None and shape.shape_id == title_shape_id:
        return "title"
    if is_link(text):
        return "link"
    if text.isdigit() or re.fullmatch(r"\d+\s*/\s*\d+", text):
        return "link"
    if slide_number == 1 and shape.top > Mm(75):
        return "subtitle"
    if shape.top < Mm(12) and len(text) < 80:
        return "link"
    width_mm = shape.width / EMU_PER_MM
    height_mm = shape.height / EMU_PER_MM
    if height_mm <= 5.5:
        return "link"
    # Short bold labels and card headings are subheads when their numeric
    # container can actually hold 18 pt copy without PowerPoint auto-shrink.
    bold_runs = [run.font.bold for p in shape.text_frame.paragraphs for run in p.runs]
    subtitle_capacity = max(1, int(width_mm / 3.0)) * max(1, int(height_mm / 7.4))
    if len(text) <= min(95, subtitle_capacity) and any(v is True for v in bold_runs):
        return "subtitle"
    # Dense blocks, tables and long notes use the permitted compact size.
    density = len(text) / max(1.0, (shape.width / EMU_PER_MM) * (shape.height / EMU_PER_MM))
    if len(text) > 210 or density > 0.25 or shape.height < Mm(8):
        return "dense"
    return "body"


def style_paragraphs(shape, role: str, *, on_dark: bool = False) -> None:
    sizes = {"title": 28, "subtitle": 18, "body": 14, "dense": 12, "link": 10}
    size = sizes[role]
    tf = shape.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    pad_x = 0.5 if role == "link" else 1.0
    pad_y = 0.2 if role == "link" else 0.5
    tf.margin_left = tf.margin_right = Mm(pad_x)
    tf.margin_top = tf.margin_bottom = Mm(pad_y)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE if role in {"title", "subtitle"} else MSO_ANCHOR.TOP
    for paragraph in tf.paragraphs:
        paragraph.space_after = Pt(2 if role in {"body", "dense"} else 0)
        paragraph.space_before = Pt(0)
        paragraph.line_spacing = 1.0
        for run in paragraph.runs:
            run.font.name = MEDIUM if role in {"title", "subtitle"} else LIGHT
            run.font.size = Pt(size)
            run.font.bold = False
            run.font.color.rgb = WHITE if on_dark else INK


def style_table(shape) -> None:
    table = shape.table
    rows, cols = len(table.rows), len(table.columns)
    for r, row in enumerate(table.rows):
        for c, cell in enumerate(row.cells):
            cell.margin_left = cell.margin_right = Mm(1.5)
            cell.margin_top = cell.margin_bottom = Mm(0.7)
            fill = BLUE if r == 0 else (WHITE if r % 2 else MUTED)
            cell.fill.solid()
            cell.fill.fore_color.rgb = fill
            for paragraph in cell.text_frame.paragraphs:
                paragraph.space_after = Pt(0)
                paragraph.line_spacing = 1.0
                for run in paragraph.runs:
                    run.font.name = MEDIUM if r == 0 else LIGHT
                    run.font.size = Pt(10 if rows > 7 or cols > 4 else 12)
                    run.font.bold = False
                    run.font.color.rgb = WHITE if r == 0 else INK


def style_card(shape, slide_number: int) -> None:
    if shape.shape_type != MSO_SHAPE_TYPE.AUTO_SHAPE:
        return
    try:
        if shape.auto_shape_type in {MSO_SHAPE.RECTANGLE, MSO_SHAPE.ROUNDED_RECTANGLE}:
            if shape.width > Mm(35) and shape.height > Mm(12) and shape.top > Mm(25):
                shape.auto_shape_type = MSO_SHAPE.ROUNDED_RECTANGLE
                set_fill(shape, WHITE if slide_number != 1 else BLUE)
                shape.line.color.rgb = LINE
                shape.line.width = Pt(0.5)
    except (AttributeError, ValueError):
        return


def style_cover(slide) -> None:
    add_full_background(slide, BLUE)
    # Template-like accent bars aligned to the 15.3 mm grid.
    for x, y, w, color in ((15.3, 16.0, 29.0, ORANGE), (40.0, 20.2, 21.0, CYAN)):
        bar = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Mm(x), Mm(y), Mm(w), Mm(4.8))
        set_fill(bar, color)
        no_line(bar)


def style_chrome(slide, number: int) -> None:
    # Header accent is deliberately small; content starts below 38.5 mm.
    accent = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Mm(15.3), Mm(7.0), Mm(1.2), Mm(7.5))
    set_fill(accent, ORANGE)
    no_line(accent)
    line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Mm(15.3), Mm(184.15), Mm(288.0), Pt(0.5))
    set_fill(line, PERIWINKLE)
    no_line(line)
    pill = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Mm(303.5), Mm(180.0), Mm(19.9), Mm(7.1))
    set_fill(pill, MUTED)
    no_line(pill)
    pill.text_frame.clear()
    pill.text_frame.text = f"{number:02d}"
    pill.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    for paragraph in pill.text_frame.paragraphs:
        paragraph.alignment = PP_ALIGN.CENTER
        for run in paragraph.runs:
            run.font.name = LIGHT
            run.font.size = Pt(10)
            run.font.color.rgb = INK


def remove_old_chrome(slide) -> None:
    for shape in list(slide.shapes):
        text = shape.text.strip() if getattr(shape, "has_text_frame", False) else ""
        is_old_number = re.fullmatch(r"\d+\s*/\s*13", text) is not None
        is_old_footer = shape.top > Mm(179) and (shape.height < Mm(5) or is_old_number)
        is_old_accent = shape.left < Mm(19) and shape.top < Mm(16) and shape.width < Mm(3)
        if is_old_footer or is_old_accent:
            slide.shapes._spTree.remove(shape._element)


def constrain(shape) -> None:
    # Numeric Figma-like geometry: 0.1 mm grid and strict slide bounds.
    shape.left = round_mm(max(0, shape.left))
    shape.top = round_mm(max(0, shape.top))
    shape.width = round_mm(shape.width)
    shape.height = round_mm(shape.height)
    max_right, max_bottom = Mm(323.37), Mm(176.0)
    if shape.left + shape.width > max_right and shape.left < max_right:
        shape.width = round_mm(max_right - shape.left)
    if shape.top + shape.height > max_bottom and shape.top < max_bottom:
        shape.height = round_mm(max_bottom - shape.top)


def fit_text_with_powerpoint(path: Path) -> list[dict]:
    """Grow text containers to their measured PowerPoint bounds, never fonts."""
    import win32com.client

    pt_per_mm = 72 / 25.4
    right_limit = 323.37 * pt_per_mm
    bottom_limit = 176.0 * pt_per_mm
    grid = 0.1 * pt_per_mm
    app = win32com.client.DispatchEx("PowerPoint.Application")
    deck = app.Presentations.Open(str(path.resolve()), WithWindow=False)
    remaining: list[dict] = []
    try:
        try:
            deck.EmbedTrueTypeFonts = True
        except Exception:
            pass
        for slide_number in range(1, deck.Slides.Count + 1):
            slide = deck.Slides(slide_number)
            for shape in slide.Shapes:
                try:
                    if not (shape.HasTextFrame and shape.TextFrame2.HasText):
                        continue
                    frame = shape.TextFrame2
                    text_range = frame.TextRange
                    if shape.Top >= bottom_limit:
                        # Footer chrome intentionally occupies the master zone.
                        continue
                    required_h = text_range.BoundHeight + frame.MarginTop + frame.MarginBottom + 1.5
                    required_w = text_range.BoundWidth + frame.MarginLeft + frame.MarginRight + 1.5
                    if required_w > shape.Width:
                        shape.Width = min(required_w, right_limit - shape.Left)
                    if required_h > shape.Height:
                        shape.Height = min(required_h, bottom_limit - shape.Top)
                    # Preserve the explicit Figma-like 0.1 mm geometry grid.
                    shape.Left = round(shape.Left / grid) * grid
                    shape.Top = round(shape.Top / grid) * grid
                    shape.Width = round(shape.Width / grid) * grid
                    shape.Height = round(shape.Height / grid) * grid
                    available_h = shape.Height - frame.MarginTop - frame.MarginBottom
                    available_w = shape.Width - frame.MarginLeft - frame.MarginRight
                    if text_range.BoundHeight > available_h + 1 or text_range.BoundWidth > available_w + 1:
                        remaining.append({
                            "slide": slide_number,
                            "shape": shape.Name,
                            "text": text_range.Text[:100],
                        })
                except Exception:
                    continue
        deck.Save()
    finally:
        deck.Close()
        app.Quit()
    return remaining


def main() -> None:
    source = Presentation(SOURCE)
    source_text = Counter(
        {text: count for text, count in text_inventory(source).items()
         if not re.fullmatch(r"\d+\s*/\s*13", text.strip())}
    )
    source_media = media_hashes(SOURCE)
    prs = Presentation(SOURCE)
    prs.core_properties.title = "Архитектурные развилки ПКСК — стиль ЦБ"

    for slide_number, slide in enumerate(prs.slides, 1):
        remove_old_chrome(slide)
        title_shape_id = find_slide_title_id(slide, slide_number)
        if slide_number == 1:
            style_cover(slide)
        else:
            add_full_background(slide, CANVAS)

        for shape in list(iter_shapes(slide.shapes)):
            if shape.shape_type == MSO_SHAPE_TYPE.TABLE:
                style_table(shape)
                constrain(shape)
                continue
            style_card(shape, slide_number)
            if getattr(shape, "has_text_frame", False) and shape.text.strip():
                role = role_for(shape, slide_number, title_shape_id)
                style_paragraphs(shape, role, on_dark=slide_number == 1)
                if role == "title" and slide_number > 1:
                    shape.left = Mm(15.3)
                    shape.top = Mm(16.5)
                    shape.width = Mm(285)
                    shape.height = Mm(15)
            constrain(shape)

        if slide_number > 1:
            style_chrome(slide, slide_number)

    OUT_DIR.mkdir(parents=True, exist_ok=True)
    prs.save(OUTPUT)
    overflow_after_fit = fit_text_with_powerpoint(OUTPUT)

    result = Presentation(OUTPUT)
    result_text = text_inventory(result)
    result_text -= Counter(f"{index:02d}" for index in range(2, len(result.slides) + 1))
    result_media = media_hashes(OUTPUT)
    missing_text = list((source_text - result_text).elements())
    extra_text = [x for x in (result_text - source_text).elements() if not re.fullmatch(r"\d{2}", x)]
    sizes = Counter()
    fonts = Counter()
    for slide in result.slides:
        for shape in iter_shapes(slide.shapes):
            if shape.shape_type == MSO_SHAPE_TYPE.TABLE:
                frames = [cell.text_frame for row in shape.table.rows for cell in row.cells]
            elif getattr(shape, "has_text_frame", False):
                frames = [shape.text_frame]
            else:
                frames = []
            for frame in frames:
                for paragraph in frame.paragraphs:
                    for run in paragraph.runs:
                        if run.font.size:
                            sizes[round(run.font.size.pt)] += 1
                        if run.font.name:
                            fonts[run.font.name] += 1
    report = {
        "source": str(SOURCE),
        "output": str(OUTPUT),
        "slide_count_source": len(source.slides),
        "slide_count_output": len(result.slides),
        "missing_text": missing_text,
        "unexpected_text": extra_text,
        "missing_media_hashes": list((source_media - result_media).elements()),
        "font_sizes": dict(sorted(sizes.items())),
        "fonts": dict(fonts),
        "allowed_sizes_only": set(sizes).issubset(ALLOWED_SIZES),
        "content_preserved": not missing_text and not (source_media - result_media),
        "overflow_after_fit": overflow_after_fit,
    }
    REPORT.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(report, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
