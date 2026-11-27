from __future__ import annotations

import shutil
from pathlib import Path

import pythoncom
import win32com.client


ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "input" / "Вебинар_НПС_09.11_3.pptx"
DESTINATION = ROOT / "output" / "Вебинар_НПС_09.11_3_выровнено_анимация.pptx"

FONT = "Arial"
PURPLE = 0xC34B6F  # PowerPoint RGB is stored as BGR.
NAVY = 0x6B2D14


def shape_by_id(slide, shape_id: int):
    for index in range(1, slide.Shapes.Count + 1):
        shape = slide.Shapes(index)
        if int(shape.Id) == shape_id:
            return shape
    raise KeyError(f"Slide {slide.SlideIndex}: missing shape id {shape_id}")


def set_geometry(slide, shape_id: int, *, left=None, top=None, width=None, height=None):
    shape = shape_by_id(slide, shape_id)
    if left is not None:
        shape.Left = float(left)
    if top is not None:
        shape.Top = float(top)
    if width is not None:
        shape.Width = float(width)
    if height is not None:
        shape.Height = float(height)


def normalize_text(shape):
    try:
        if not shape.HasTextFrame or not shape.TextFrame2.HasText:
            return
        text = shape.TextFrame2.TextRange
        text.Font.Name = FONT
        text.Font.NameComplexScript = FONT
        text.Font.NameFarEast = FONT
    except Exception:
        return


def normalize_all_text(presentation):
    for slide_index in range(1, presentation.Slides.Count + 1):
        slide = presentation.Slides(slide_index)
        for index in range(1, slide.Shapes.Count + 1):
            shape = slide.Shapes(index)
            normalize_text(shape)


def normalize_titles(presentation):
    # Keep the established hierarchy, but put all slide titles on one guide.
    for slide_index in range(2, presentation.Slides.Count + 1):
        slide = presentation.Slides(slide_index)
        candidates = []
        for index in range(1, slide.Shapes.Count + 1):
            shape = slide.Shapes(index)
            try:
                if shape.HasTextFrame and shape.TextFrame2.HasText and shape.Top < 85:
                    size = float(shape.TextFrame2.TextRange.Font.Size)
                    if size >= 28:
                        candidates.append(shape)
            except Exception:
                pass
        if candidates:
            title = min(candidates, key=lambda item: item.Top)
            title.Left = 34.0
            title.Top = 34.0
            title.TextFrame2.TextRange.Font.Name = FONT
            title.TextFrame2.TextRange.Font.Bold = -1


def align_slide_1(slide):
    # Title and speaker block share the same left guide.
    set_geometry(slide, 2, left=32.0)
    set_geometry(slide, 3, left=32.0)


def align_slide_2(slide):
    # Three equal card columns and aligned internal rows.
    for shape_id, left in [(9, 43.2), (17, 338.4), (25, 633.6)]:
        set_geometry(slide, shape_id, left=left, top=118.8, width=284.4, height=262.8)
    for shape_id in (11, 19, 27):
        set_geometry(slide, shape_id, top=127.935)
    for shape_id in (12, 20, 28):
        set_geometry(slide, shape_id, top=182.935)
    for shape_id in (13, 21, 29):
        set_geometry(slide, shape_id, top=299.37, height=79.2)
    for shape_id in (14, 22, 30):
        set_geometry(slide, shape_id, top=311.3)
    for shape_id in (15, 23, 31):
        set_geometry(slide, shape_id, top=305.35)
    for shape_id in (34, 38, 39):
        set_geometry(slide, shape_id, top=354.8)
    # Bottom icon/text rows.
    for shape_id, top in [(43, 423.3), (46, 443.9), (40, 468.2)]:
        set_geometry(slide, shape_id, top=top)


def align_slide_4(slide):
    # Process rows: equal heights and arrows centered between steps.
    for shape_id in (11, 13, 15):
        set_geometry(slide, shape_id, top=101.0, height=44.75)
    for shape_id in (12, 14):
        set_geometry(slide, shape_id, top=113.3)
    for shape_id in (16, 18, 20, 22):
        set_geometry(slide, shape_id, top=175.9, height=57.6)
    for shape_id in (17, 19, 21):
        set_geometry(slide, shape_id, top=188.14)
    for shape_id in (23, 33):
        set_geometry(slide, shape_id, top=290.8, height=165.6)
    for shape_id in (27, 37):
        set_geometry(slide, shape_id, top=376.48)
    for shape_id in (29, 39):
        set_geometry(slide, shape_id, top=403.12)
    for shape_id in (31, 41):
        set_geometry(slide, shape_id, top=429.76)


def align_repeated_cards(presentation):
    # Snap card rows/columns on the dense grid slides without changing content.
    rules = {
        5: [(197.0, 3.0), (406.0, 3.0)],
        7: [(333.0, 4.0)],
        11: [(225.0, 4.0)],
    }
    for slide_no, rows in rules.items():
        slide = presentation.Slides(slide_no)
        for target_top, tolerance in rows:
            row = []
            for index in range(1, slide.Shapes.Count + 1):
                shape = slide.Shapes(index)
                if abs(float(shape.Top) - target_top) <= tolerance and shape.Width > 200:
                    row.append(shape)
            for shape in row:
                shape.Top = target_top


def align_slide_6(slide):
    # Preserve the collage, but remove accidental labels that sit behind images.
    for shape_id in (16, 18):
        shape_by_id(slide, shape_id).Visible = 0


def align_slide_10(slide):
    # Pair labels and captions on common baselines inside the trust oval.
    for shape_id in (87, 88):
        set_geometry(slide, shape_id, top=292.9)
    for shape_id in (89, 90):
        set_geometry(slide, shape_id, top=369.0)
    for shape_id in (129, 130):
        set_geometry(slide, shape_id, top=316.0)
    for shape_id in (131, 132):
        set_geometry(slide, shape_id, top=390.0)
    for shape_id in (67, 77, 80):
        set_geometry(slide, shape_id, top=213.53)
    for shape_id in (71, 134, 139):
        set_geometry(slide, shape_id, top=331.99)


def clear_animation(slide):
    sequence = slide.TimeLine.MainSequence
    for index in range(sequence.Count, 0, -1):
        sequence.Item(index).Delete()


def add_effect(sequence, shape, effect_id, trigger, duration=0.4):
    # COM signature is AddEffect(shape, effect, level, trigger, index).
    effect = sequence.AddEffect(shape, effect_id, 0, trigger)
    effect.Timing.Duration = duration
    return effect


def animate_slide_2(slide, constants):
    clear_animation(slide)
    sequence = slide.TimeLine.MainSequence
    for card_id, bar_id, value_id, label_id, source_id in [
        (9, 13, 14, 15, 34),
        (17, 21, 22, 23, 38),
        (25, 29, 30, 31, 39),
    ]:
        add_effect(sequence, shape_by_id(slide, card_id), constants.msoAnimEffectFade,
                   constants.msoAnimTriggerOnPageClick, 0.25)
        wipe = add_effect(sequence, shape_by_id(slide, bar_id), constants.msoAnimEffectWipe,
                          constants.msoAnimTriggerAfterPrevious, 0.65)
        wipe.EffectParameters.Direction = constants.msoAnimDirectionRight
        for shape_id in (value_id, label_id, source_id):
            add_effect(sequence, shape_by_id(slide, shape_id), constants.msoAnimEffectFade,
                       constants.msoAnimTriggerWithPrevious, 0.3)


def animate_slide_4(slide, constants):
    clear_animation(slide)
    sequence = slide.TimeLine.MainSequence
    for group in [(11, 12, 13, 14, 15), (16, 17, 18, 19, 20, 21, 22), (23, 33)]:
        first = True
        for shape_id in group:
            trigger = constants.msoAnimTriggerOnPageClick if first else constants.msoAnimTriggerWithPrevious
            add_effect(sequence, shape_by_id(slide, shape_id), constants.msoAnimEffectFade, trigger, 0.35)
            first = False


def animate_slide_6(slide, constants):
    clear_animation(slide)
    sequence = slide.TimeLine.MainSequence
    # Dolly-zoom simulation: each clipping enters, then pushes toward the viewer.
    for shape_id in (2, 4, 3, 5, 6, 7):
        picture = shape_by_id(slide, shape_id)
        add_effect(sequence, picture, constants.msoAnimEffectFade,
                   constants.msoAnimTriggerOnPageClick, 0.2)
        zoom = add_effect(sequence, picture, constants.msoAnimEffectGrowShrink,
                          constants.msoAnimTriggerAfterPrevious, 0.55)
        zoom.Timing.AutoReverse = -1
        try:
            zoom.EffectParameters.Amount = 125
        except Exception:
            pass


def animate_slide_10(slide, constants):
    clear_animation(slide)
    sequence = slide.TimeLine.MainSequence
    for first, group in [
        (True, (76, 83)),
        (True, (67, 77, 80, 66)),
        (True, (64, 65, 144)),
        (True, (71, 134, 139, 147)),
    ]:
        for index, shape_id in enumerate(group):
            trigger = constants.msoAnimTriggerOnPageClick if index == 0 else constants.msoAnimTriggerWithPrevious
            add_effect(sequence, shape_by_id(slide, shape_id), constants.msoAnimEffectFade, trigger, 0.35)


def main():
    DESTINATION.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(SOURCE, DESTINATION)
    pythoncom.CoInitialize()
    app = None
    presentation = None
    try:
        app = win32com.client.gencache.EnsureDispatch("PowerPoint.Application")
        app.Visible = True
        app.DisplayAlerts = 1
        constants = win32com.client.constants
        presentation = app.Presentations.Open(str(DESTINATION), ReadOnly=False, Untitled=False, WithWindow=False)
        normalize_all_text(presentation)
        normalize_titles(presentation)
        align_slide_1(presentation.Slides(1))
        align_slide_2(presentation.Slides(2))
        align_slide_4(presentation.Slides(4))
        align_repeated_cards(presentation)
        align_slide_6(presentation.Slides(6))
        align_slide_10(presentation.Slides(10))
        animate_slide_2(presentation.Slides(2), constants)
        animate_slide_4(presentation.Slides(4), constants)
        animate_slide_6(presentation.Slides(6), constants)
        animate_slide_10(presentation.Slides(10), constants)
        presentation.Save()
        print(DESTINATION)
    finally:
        if presentation is not None:
            presentation.Close()
        if app is not None:
            app.Quit()
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    main()
