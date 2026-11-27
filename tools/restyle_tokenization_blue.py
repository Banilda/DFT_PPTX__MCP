from __future__ import annotations

import shutil
import tempfile
import zipfile
import re
from colorsys import rgb_to_hsv
from pathlib import Path

import pythoncom
import win32com.client


ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "input" / "Дайджест_токенизация_доработанный.pptx"
HERO = ROOT / "output" / "tokenization-blue" / "assets" / "tokenization-hero-blue.png"
OUTPUT = ROOT / "output" / "tokenization-blue" / "Дайджест_токенизация_blue_fusion.pptx"

TITLE_FONT = "Unbounded"
BODY_FONT = "Arial"

# PowerPoint exposes RGB colors as BGR integers through COM.
NAVY = (0x06, 0x14, 0x2B)
COBALT = (0x15, 0x5E, 0xEF)
BLUE = (0x0B, 0x4D, 0xBB)
SKY = (0x38, 0xBD, 0xF8)
PALE = (0xE8, 0xF1, 0xFF)
PALE_2 = (0xD8, 0xE8, 0xFF)
INK = (0x28, 0x31, 0x42)


def rgb_to_bgr_int(rgb: tuple[int, int, int]) -> int:
    r, g, b = rgb
    return r | (g << 8) | (b << 16)


def bgr_int_to_rgb(value: int) -> tuple[int, int, int]:
    return value & 255, (value >> 8) & 255, (value >> 16) & 255


def remap_color(value: int) -> int | None:
    r, g, b = bgr_int_to_rgb(int(value))
    h, s, v = rgb_to_hsv(r / 255, g / 255, b / 255)

    # Green/teal source accents become a tonal blue system.
    if 0.28 <= h <= 0.55 and s >= 0.18:
        if v < 0.35:
            target = NAVY
        elif v < 0.70:
            target = BLUE
        elif s < 0.35:
            target = PALE_2
        else:
            target = COBALT
        return rgb_to_bgr_int(target)

    # Lavender dots on slide 5 become the brighter fusion accent.
    if 0.65 <= h <= 0.86 and s >= 0.25 and v >= 0.55:
        return rgb_to_bgr_int(SKY)
    return None


def remap_hex_color(match: re.Match[str]) -> str:
    value = match.group(1)
    r, g, b = int(value[0:2], 16), int(value[2:4], 16), int(value[4:6], 16)
    h, s, v = rgb_to_hsv(r / 255, g / 255, b / 255)
    target: tuple[int, int, int] | None = None
    if 0.28 <= h <= 0.55:
        if s >= 0.18:
            if v < 0.35:
                target = NAVY
            elif v < 0.70:
                target = BLUE
            elif s < 0.35:
                target = PALE_2
            else:
                target = COBALT
        elif v >= 0.75 and s >= 0.04:
            target = PALE
    elif 0.65 <= h <= 0.86 and s >= 0.25 and v >= 0.55:
        target = SKY
    if target is None:
        return match.group(0)
    replacement = "".join(f"{channel:02X}" for channel in target)
    return match.group(0).replace(value, replacement)


def finalize_ooxml_colors(path: Path) -> None:
    """Replace explicit green OOXML colors that PowerPoint exposes as mixed runs."""
    with tempfile.TemporaryDirectory(prefix="tokenization-colors-") as temp_name:
        temp = Path(temp_name)
        with zipfile.ZipFile(path) as archive:
            archive.extractall(temp)
        pattern = re.compile(r"(?<=srgbClr val=\")([0-9A-Fa-f]{6})(?=\")")
        for xml_path in (temp / "ppt").rglob("*.xml"):
            text = xml_path.read_text(encoding="utf-8")
            updated = pattern.sub(remap_hex_color, text)
            if updated != text:
                xml_path.write_text(updated, encoding="utf-8")
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
            for member in temp.rglob("*"):
                if member.is_file():
                    archive.write(member, member.relative_to(temp).as_posix())


def replace_hero_image(source: Path, destination: Path) -> None:
    destination.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="tokenization-blue-") as temp_name:
        temp = Path(temp_name)
        with zipfile.ZipFile(source) as archive:
            archive.extractall(temp)
        shutil.copy2(HERO, temp / "ppt" / "media" / "image3.png")
        with zipfile.ZipFile(destination, "w", zipfile.ZIP_DEFLATED) as archive:
            for path in temp.rglob("*"):
                if path.is_file():
                    archive.write(path, path.relative_to(temp).as_posix())


def recolor_color_format(color_format) -> None:
    try:
        mapped = remap_color(int(color_format.RGB))
        if mapped is not None:
            color_format.RGB = mapped
    except Exception:
        pass


def recolor_shape(shape) -> None:
    try:
        if shape.Fill.Visible:
            recolor_color_format(shape.Fill.ForeColor)
            recolor_color_format(shape.Fill.BackColor)
    except Exception:
        pass
    try:
        if shape.Line.Visible:
            recolor_color_format(shape.Line.ForeColor)
            recolor_color_format(shape.Line.BackColor)
    except Exception:
        pass
    try:
        if shape.Shadow.Visible:
            recolor_color_format(shape.Shadow.ForeColor)
    except Exception:
        pass
    try:
        if shape.HasTextFrame and shape.TextFrame2.HasText:
            text_range = shape.TextFrame2.TextRange
            for index in range(1, text_range.Runs().Count + 1):
                run = text_range.Runs(index)
                recolor_color_format(run.Font.Fill.ForeColor)
    except Exception:
        pass
    try:
        if shape.Type == 6:  # msoGroup
            for index in range(1, shape.GroupItems.Count + 1):
                recolor_shape(shape.GroupItems(index))
    except Exception:
        pass


def text_shapes(slide):
    for index in range(1, slide.Shapes.Count + 1):
        shape = slide.Shapes(index)
        try:
            if shape.HasTextFrame and shape.TextFrame2.HasText:
                yield shape
        except Exception:
            continue


def font_size(shape) -> float:
    try:
        value = float(shape.TextFrame2.TextRange.Font.Size)
        return value if value > 0 else 0.0
    except Exception:
        return 0.0


def normalize_typography(slide, slide_number: int) -> None:
    candidates = list(text_shapes(slide))
    if not candidates:
        return

    # The slide heading is the largest text object in the upper third.
    upper = [shape for shape in candidates if float(shape.Top) < 145 and font_size(shape) >= 24]
    title = max(upper, key=lambda shape: (font_size(shape), -float(shape.Top)), default=None)

    for shape in candidates:
        try:
            text_range = shape.TextFrame2.TextRange
            if shape is title:
                text_range.Font.Name = TITLE_FONT
                text_range.Font.NameComplexScript = TITLE_FONT
                text_range.Font.NameFarEast = TITLE_FONT
                text_range.Font.Bold = -1
                # Unbounded is visually wider than the source font.
                if slide_number not in (1, 6):
                    text_range.Font.Size = max(25, min(font_size(shape), 31))
            else:
                # Keep the existing hierarchy while stabilizing Cyrillic rendering.
                for index in range(1, text_range.Runs().Count + 1):
                    run = text_range.Runs(index)
                    run.Font.Name = BODY_FONT
                    run.Font.NameComplexScript = BODY_FONT
                    run.Font.NameFarEast = BODY_FONT
        except Exception:
            pass


def add_fusion_detail(slide, slide_number: int, slide_width: float) -> None:
    if slide_number in (1, 6):
        return
    # A compact cobalt/sky marker ties the white slides to the neon cover.
    bar = slide.Shapes.AddShape(5, slide_width - 75.0, 26.0, 42.0, 5.0)  # rounded rectangle
    bar.Fill.Solid()
    bar.Fill.ForeColor.RGB = rgb_to_bgr_int(COBALT)
    bar.Line.Visible = 0
    dot = slide.Shapes.AddShape(9, slide_width - 25.0, 24.0, 9.0, 9.0)  # oval
    dot.Fill.Solid()
    dot.Fill.ForeColor.RGB = rgb_to_bgr_int(SKY)
    dot.Line.Visible = 0


def restyle_with_powerpoint(path: Path) -> None:
    pythoncom.CoInitialize()
    app = None
    presentation = None
    try:
        app = win32com.client.gencache.EnsureDispatch("PowerPoint.Application")
        app.Visible = True
        app.DisplayAlerts = 1
        presentation = app.Presentations.Open(str(path), ReadOnly=False, Untitled=False, WithWindow=False)
        slide_width = float(presentation.PageSetup.SlideWidth)
        for slide_number in range(1, presentation.Slides.Count + 1):
            slide = presentation.Slides(slide_number)
            for index in range(1, slide.Shapes.Count + 1):
                recolor_shape(slide.Shapes(index))
            normalize_typography(slide, slide_number)
            add_fusion_detail(slide, slide_number, slide_width)
        presentation.Save()
    finally:
        if presentation is not None:
            presentation.Close()
        if app is not None:
            app.Quit()
        pythoncom.CoUninitialize()


def main() -> None:
    replace_hero_image(SOURCE, OUTPUT)
    restyle_with_powerpoint(OUTPUT)
    finalize_ooxml_colors(OUTPUT)
    print(OUTPUT)


if __name__ == "__main__":
    main()
