from __future__ import annotations

import hashlib
import json
import zipfile
from collections import Counter
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Mm, Pt


ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "output" / "asros-transfer" / "source" / "pksk-asros-source.pptx"
OUTPUT = ROOT / "output" / "asros-transfer" / "PKSK-ASROS-content-preserved.pptx"
REPORT = ROOT / "output" / "asros-transfer" / "content-preservation-report.json"

INK = RGBColor(0x20, 0x23, 0x2A)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
MUTED = RGBColor(0xEA, 0xEB, 0xF0)
BLUE = RGBColor(0x32, 0x48, 0x8E)
PERIWINKLE = RGBColor(0x85, 0x9E, 0xDB)
PURPLE = RGBColor(0x81, 0x55, 0xFF)
ORANGE = RGBColor(0xFE, 0x60, 0x1F)
CYAN = RGBColor(0x00, 0xF5, 0xFF)
TEAL = RGBColor(0x13, 0xB5, 0xB8)
LINE = RGBColor(0xBF, 0xBF, 0xBF)


def iter_shapes(shapes):
    for shape in shapes:
        yield shape
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from iter_shapes(shape.shapes)


def text_inventory(prs: Presentation) -> list[dict]:
    result = []
    for slide_number, slide in enumerate(prs.slides, 1):
        for shape in iter_shapes(slide.shapes):
            if getattr(shape, "has_text_frame", False) and shape.text:
                result.append(
                    {
                        "slide": slide_number,
                        "shape_id": shape.shape_id,
                        "text": shape.text,
                    }
                )
    return result


def media_hashes(path: Path) -> Counter[str]:
    hashes: Counter[str] = Counter()
    with zipfile.ZipFile(path) as archive:
        for name in archive.namelist():
            if name.startswith("ppt/media/"):
                hashes[hashlib.sha256(archive.read(name)).hexdigest()] += 1
    return hashes


def send_to_back(slide, shape) -> None:
    tree = slide.shapes._spTree
    tree.remove(shape._element)
    tree.insert(2, shape._element)


def add_background(slide, color: RGBColor, top_mm: float = 22.1) -> None:
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Mm(0),
        Mm(top_mm),
        Mm(338.67),
        Mm(190.5 - top_mm),
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    send_to_back(slide, shape)


def set_shape_text_color(shape, color: RGBColor) -> None:
    if not getattr(shape, "has_text_frame", False):
        return
    for paragraph in shape.text_frame.paragraphs:
        for run in paragraph.runs:
            run.font.color.rgb = color


def style_text(shape, slide_number: int, title_shape_id: int | None) -> None:
    if not getattr(shape, "has_text_frame", False) or not shape.text:
        return

    is_title = title_shape_id is not None and shape.shape_id == title_shape_id
    for paragraph in shape.text_frame.paragraphs:
        for run in paragraph.runs:
            original_bold = run.font.bold
            if is_title or original_bold:
                run.font.name = "Actay Wide Bd"
            else:
                run.font.name = "Inter"
            try:
                if run.font.color.rgb == RGBColor(0x00, 0x88, 0xBB):
                    run.font.color.rgb = TEAL
            except AttributeError:
                pass

    if is_title and slide_number not in (1, 12):
        shape.left = Mm(76.0)
        shape.top = Mm(4.7)
        shape.width = Mm(200.0)
        shape.height = Mm(16.5)
        shape.text_frame.word_wrap = True
        shape.text_frame.auto_size = None
        shape.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        for paragraph in shape.text_frame.paragraphs:
            paragraph.alignment = PP_ALIGN.LEFT
            for run in paragraph.runs:
                run.font.name = "Actay Wide Bd"
                run.font.size = Pt(22 if len(shape.text) > 45 else 24)
                run.font.bold = True
                run.font.color.rgb = INK


def find_title(slide, slide_number: int):
    candidates = []
    for shape in slide.shapes:
        if not getattr(shape, "has_text_frame", False) or not shape.text.strip():
            continue
        if shape.text.strip().isdigit():
            continue
        candidates.append((shape.top, shape.left, shape))
    if not candidates:
        return None
    return min(candidates, key=lambda item: (item[0], item[1]))[2]


def map_old_accent(shape, slide_number: int, ordinal: int) -> None:
    try:
        if shape.fill.type and shape.fill.fore_color.rgb == RGBColor(0x00, 0x88, 0xBB):
            palette = {
                2: [PURPLE, INK, ORANGE],
                8: [PURPLE, ORANGE],
                9: [PURPLE, TEAL, ORANGE, BLUE],
                14: [PURPLE, INK, ORANGE],
            }.get(slide_number, [TEAL])
            shape.fill.fore_color.rgb = palette[ordinal % len(palette)]
    except (AttributeError, TypeError, ValueError):
        pass


def clean_inherited_outline(shape) -> None:
    if not getattr(shape, "has_text_frame", False) or not shape.text:
        return
    if shape.shape_type in (MSO_SHAPE_TYPE.TEXT_BOX, MSO_SHAPE_TYPE.PLACEHOLDER):
        shape.line.fill.background()
        return
    try:
        if shape.auto_shape_type != MSO_SHAPE.ROUNDED_RECTANGLE:
            shape.line.fill.background()
    except (AttributeError, ValueError):
        pass


def remove_legacy_slide_numbers(slide) -> None:
    for shape in list(slide.shapes):
        if getattr(shape, "has_text_frame", False) and shape.text.strip().isdigit():
            slide.shapes._spTree.remove(shape._element)
    try:
        if shape.line.color.type is not None and shape.line.color.rgb == RGBColor(0x00, 0x88, 0xBB):
            shape.line.color.rgb = PERIWINKLE
    except (AttributeError, TypeError, ValueError):
        pass


def add_template_chrome(slide, number: int) -> None:
    orange = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Mm(276), Mm(7.0), Mm(28), Mm(4.8))
    orange.fill.solid()
    orange.fill.fore_color.rgb = ORANGE
    orange.line.fill.background()

    cyan = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Mm(302), Mm(11.1), Mm(21), Mm(4.8))
    cyan.fill.solid()
    cyan.fill.fore_color.rgb = CYAN
    cyan.line.fill.background()

    line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Mm(15.3), Mm(184.15), Mm(288), Pt(0.5))
    line.fill.solid()
    line.fill.fore_color.rgb = PERIWINKLE
    line.line.fill.background()

    pill = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Mm(303.5), Mm(180.1), Mm(19.9), Mm(7.1))
    pill.fill.solid()
    pill.fill.fore_color.rgb = MUTED
    pill.line.fill.background()
    pill.text_frame.clear()
    paragraph = pill.text_frame.paragraphs[0]
    paragraph.alignment = PP_ALIGN.CENTER
    run = paragraph.add_run()
    run.text = f"{number:02d}"
    run.font.name = "JetBrains Mono"
    run.font.size = Pt(11)
    run.font.color.rgb = INK
    pill.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE


def style_cover(slide, slide_number: int) -> None:
    add_background(slide, BLUE, 0)
    title = find_title(slide, slide_number)
    for shape in iter_shapes(slide.shapes):
        if getattr(shape, "has_text_frame", False) and shape.text:
            set_shape_text_color(shape, WHITE)
            for paragraph in shape.text_frame.paragraphs:
                for run in paragraph.runs:
                    run.font.name = "Actay Wide Bd" if shape is title else "JetBrains Mono"
    if title is not None:
        title.left = Mm(41.4)
        title.top = Mm(58.0)
        title.width = Mm(235)
        title.height = Mm(55)
        for paragraph in title.text_frame.paragraphs:
            for run in paragraph.runs:
                run.font.size = Pt(36)
                run.font.bold = True


def style_section(slide) -> None:
    add_background(slide, TEAL, 0)
    for shape in iter_shapes(slide.shapes):
        if getattr(shape, "has_text_frame", False) and shape.text:
            set_shape_text_color(shape, WHITE)
            for paragraph in shape.text_frame.paragraphs:
                for run in paragraph.runs:
                    run.font.name = "Actay Wide Bd"
                    run.font.bold = True
                    run.font.size = Pt(40)


def main() -> None:
    source_prs = Presentation(SOURCE)
    source_text = text_inventory(source_prs)
    source_media = media_hashes(SOURCE)

    prs = Presentation(SOURCE)
    muted_slides = {2, 3, 6, 10, 13, 14}
    for slide_number, slide in enumerate(prs.slides, 1):
        if slide_number == 1:
            style_cover(slide, slide_number)
            continue
        if slide_number == 12:
            style_section(slide)
            continue

        if slide_number in muted_slides:
            add_background(slide, MUTED)

        remove_legacy_slide_numbers(slide)
        title = find_title(slide, slide_number)
        title_shape_id = title.shape_id if title is not None else None
        accent_ordinal = 0
        for shape in iter_shapes(slide.shapes):
            style_text(shape, slide_number, title_shape_id)
            map_old_accent(shape, slide_number, accent_ordinal)
            clean_inherited_outline(shape)
            try:
                if shape.fill.type and shape.fill.fore_color.rgb in (PURPLE, INK, ORANGE, TEAL):
                    accent_ordinal += 1
            except (AttributeError, TypeError, ValueError):
                pass
        add_template_chrome(slide, slide_number)

    OUTPUT.parent.mkdir(parents=True, exist_ok=True)
    prs.save(OUTPUT)

    result_prs = Presentation(OUTPUT)
    result_text = [item for item in text_inventory(result_prs) if not item["text"].strip().isdigit()]
    source_text_compare = [item for item in source_text if not item["text"].strip().isdigit()]
    result_media = media_hashes(OUTPUT)

    source_strings = Counter(item["text"] for item in source_text_compare)
    result_strings = Counter(item["text"] for item in result_text)
    report = {
        "source": str(SOURCE),
        "output": str(OUTPUT),
        "slide_count_source": len(source_prs.slides),
        "slide_count_output": len(result_prs.slides),
        "source_text_items": sum(source_strings.values()),
        "output_original_text_items": sum((result_strings & source_strings).values()),
        "missing_text": list((source_strings - result_strings).elements()),
        "changed_text": list((result_strings - source_strings).elements()),
        "source_media_count": sum(source_media.values()),
        "output_media_count": sum(result_media.values()),
        "missing_media_hashes": list((source_media - result_media).elements()),
        "text_preserved": source_strings == (result_strings & source_strings),
        "media_preserved": not (source_media - result_media),
    }
    REPORT.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    if report["missing_text"] or report["missing_media_hashes"]:
        raise RuntimeError(json.dumps(report, ensure_ascii=False, indent=2))
    print(json.dumps(report, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
