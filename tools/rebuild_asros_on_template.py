from __future__ import annotations

import hashlib
import json
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

import win32com.client
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Mm, Pt


ROOT = Path(__file__).resolve().parents[1]
WORK = ROOT / "output" / "asros-transfer"
TEMPLATE = WORK / "source" / "payment-landscape-template.pptx"
SOURCE = WORK / "source" / "pksk-asros-source.pptx"
BASE = WORK / "build" / "asros-template-archetypes.pptx"
OUTPUT = WORK / "ПКСК_АСРОС_на_реальном_шаблоне.pptx"
REPORT = WORK / "template-rebuild-report.json"

# Real slide archetypes from the payment-landscape deck, one per source slide.
ARCHETYPES = [5, 16, 14, 17, 14, 19, 14, 13, 18, 12, 18, 8, 11, 16]

INK = RGBColor(32, 35, 42)
WHITE = RGBColor(255, 255, 255)
PURPLE = RGBColor(129, 85, 255)
MUTED = RGBColor(110, 116, 137)


def make_template_base() -> None:
    BASE.parent.mkdir(parents=True, exist_ok=True)
    app = win32com.client.DispatchEx("PowerPoint.Application")
    src = app.Presentations.Open(str(TEMPLATE), WithWindow=False)
    out = app.Presentations.Add(WithWindow=False)
    try:
        for slide_no in ARCHETYPES:
            out.Slides.InsertFromFile(str(TEMPLATE), out.Slides.Count, slide_no, slide_no)
        out.SaveAs(str(BASE))
    finally:
        out.Close()
        src.Close()
        app.Quit()


def iter_shapes(shapes):
    for shape in shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from iter_shapes(shape.shapes)
        else:
            yield shape


def text_items(slide):
    result = []
    for shape in iter_shapes(slide.shapes):
        if getattr(shape, "has_text_frame", False) and shape.text:
            result.append(shape)
    return sorted(result, key=lambda s: (s.top, s.left))


def clear_template_copy(slide) -> None:
    # Keep the original template geometry, cards, waves and iconography, but
    # remove its sample copy so no foreign presentation content remains.
    for shape in iter_shapes(slide.shapes):
        if getattr(shape, "has_text_frame", False) and shape.text_frame:
            shape.text_frame.clear()


def source_bounds(items, title_id):
    body = [s for s in items if s.shape_id != title_id]
    if not body:
        return 0, 0, 1, 1
    left = min(s.left for s in body)
    top = min(s.top for s in body)
    right = max(s.left + s.width for s in body)
    bottom = max(s.top + s.height for s in body)
    return left, top, max(1, right - left), max(1, bottom - top)


def add_text(
    slide, src_shape, left, top, width, height, *, title=False, cover=False,
    divider=False, size_override=None, color_override=None, bold_override=None
):
    box = slide.shapes.add_textbox(left, top, width, height)
    box.name = f"SOURCE_{src_shape.shape_id}"
    tf = box.text_frame
    tf.clear()
    tf.margin_left = tf.margin_right = Mm(1.2)
    tf.margin_top = tf.margin_bottom = Mm(0.6)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE if title or cover or divider else MSO_ANCHOR.TOP
    tf.word_wrap = True
    tf.text = src_shape.text

    src_runs = [r for p in src_shape.text_frame.paragraphs for r in p.runs]
    src_sizes = [r.font.size.pt for r in src_runs if r.font.size]
    estimated = max(src_sizes) if src_sizes else 14
    if title:
        size = 22 if len(src_shape.text) > 55 else 24
    elif cover:
        size = 30 if len(src_shape.text) > 80 else 34
    elif divider:
        size = 38
    else:
        size = max(9, min(15, estimated * 0.82))

    if size_override is not None:
        size = size_override
    color = color_override or (WHITE if cover or divider else INK)
    bold = bool(title or cover or divider) if bold_override is None else bold_override
    for p in tf.paragraphs:
        p.alignment = PP_ALIGN.LEFT
        p.space_after = Pt(2)
        for r in p.runs:
            r.font.name = "Actay Wide Bd" if title or cover or divider else "Inter"
            r.font.size = Pt(size)
            r.font.bold = bold
            r.font.color.rgb = color
    return box


def copy_picture(target_slide, picture, x, y, w, h):
    target_slide.shapes.add_picture(BytesIO(picture.image.blob), x, y, w, h)


def transfer_slide(src_slide, dst_slide, index):
    clear_template_copy(dst_slide)
    items = text_items(src_slide)
    if not items:
        return

    # Title is the top-most non-numeric source text object.
    title = min((s for s in items if not s.text.strip().isdigit()), key=lambda s: (s.top, s.left))

    if index == 1:
        # Use the template's genuine title-slide composition.
        for n, shape in enumerate(items):
            if n == 0:
                add_text(dst_slide, shape, Mm(42), Mm(48), Mm(245), Mm(72), cover=True)
            else:
                add_text(
                    dst_slide, shape, Mm(42 + (n - 1) * 80), Mm(142), Mm(76), Mm(17),
                    size_override=14, color_override=WHITE, bold_override=False
                )
        return

    if index == 12:
        add_text(dst_slide, title, Mm(17), Mm(77), Mm(255), Mm(48), divider=True)
        return

    add_text(dst_slide, title, Mm(77), Mm(4.2), Mm(205), Mm(18), title=True)

    body = [s for s in items if s.shape_id != title.shape_id]
    old_x, old_y, old_w, old_h = source_bounds(items, title.shape_id)
    # The template's recurring content grid: 15.3–323.4 mm, 33–169 mm.
    nx, ny, nw, nh = Mm(15.3), Mm(34), Mm(308.1), Mm(134)
    for shape in body:
        rel_x = (shape.left - old_x) / old_w
        rel_y = (shape.top - old_y) / old_h
        rel_w = shape.width / old_w
        rel_h = shape.height / old_h
        left = int(nx + rel_x * nw)
        top = int(ny + rel_y * nh)
        width = max(Mm(18), int(rel_w * nw))
        height = max(Mm(8), int(rel_h * nh))
        # Give dense source blocks enough breathing room without changing copy.
        if len(shape.text) > 250:
            height = max(height, Mm(32))
        body_color = INK
        if index == 6:
            # Intro copy sits directly on the dark field; subsequent copy is
            # placed over the template's white vertical process cards.
            body_color = WHITE if shape.top < Mm(90) else INK
        elif index == 8 and left < Mm(169):
            body_color = WHITE
        add_text(dst_slide, shape, left, top, width, height, color_override=body_color)

    # Carry every actual source picture to the corresponding new slide.
    for picture in (s for s in src_slide.shapes if s.shape_type == MSO_SHAPE_TYPE.PICTURE):
        rel_x = (picture.left - old_x) / old_w
        rel_y = (picture.top - old_y) / old_h
        rel_w = picture.width / old_w
        rel_h = picture.height / old_h
        copy_picture(
            dst_slide,
            picture,
            int(nx + rel_x * nw),
            int(ny + rel_y * nh),
            max(Mm(20), int(rel_w * nw)),
            max(Mm(15), int(rel_h * nh)),
        )

    # Template-style navigation token.
    pill = dst_slide.shapes.add_textbox(Mm(304), Mm(179.4), Mm(18), Mm(7.3))
    pill.text_frame.clear()
    pill.text_frame.text = f"{index:02d}"
    pill.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    for p in pill.text_frame.paragraphs:
        p.alignment = PP_ALIGN.CENTER
        for r in p.runs:
            r.font.name = "JetBrains Mono"
            r.font.size = Pt(9)
            r.font.color.rgb = MUTED


def media_hashes(path: Path):
    with ZipFile(path) as zf:
        return sorted(
            hashlib.sha256(zf.read(name)).hexdigest()
            for name in zf.namelist()
            if name.startswith("ppt/media/") and not name.endswith("/")
        )


def normalize(text: str) -> str:
    return text.replace("\v", "\n").replace("\r\n", "\n").strip()


def main() -> None:
    make_template_base()
    source = Presentation(SOURCE)
    result = Presentation(BASE)
    for i, (src_slide, dst_slide) in enumerate(zip(source.slides, result.slides), 1):
        transfer_slide(src_slide, dst_slide, i)
    result.core_properties.title = "Концепция платформы коммерческих смарт-контрактов"
    result.core_properties.subject = "ПКСК для АСРОС на реальных слайдах шаблона Платёжный ландшафт"
    result.save(OUTPUT)

    out = Presentation(OUTPUT)
    src_text = [normalize(s.text) for slide in source.slides for s in text_items(slide)]
    out_text = [normalize(s.text) for slide in out.slides for s in text_items(slide)]
    missing = [text for text in src_text if text and text not in out_text]
    src_media = media_hashes(SOURCE)
    out_media = media_hashes(OUTPUT)
    report = {
        "output": str(OUTPUT),
        "archetype_slides": ARCHETYPES,
        "slide_count_source": len(source.slides),
        "slide_count_output": len(out.slides),
        "source_text_items": len(src_text),
        "source_text_items_found": len(src_text) - len(missing),
        "missing_text": missing,
        "source_media_count": len(src_media),
        "source_media_found": sum(h in out_media for h in src_media),
        "content_preserved": not missing and all(h in out_media for h in src_media),
    }
    REPORT.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(report, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
