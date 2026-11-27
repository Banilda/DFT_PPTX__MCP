from __future__ import annotations

import argparse
import json
from pathlib import Path

from pptx import Presentation
from pptx.oxml.ns import qn


EMU_ATTRIBUTES = {"x", "y", "cx", "cy", "w", "lIns", "rIns", "tIns", "bIns"}
TEXT_SIZE_ELEMENTS = {qn("a:rPr"), qn("a:defRPr"), qn("a:endParaRPr")}


def _scale_integer_attribute(element, name: str, factor: float) -> None:
    value = element.get(name)
    if value is not None:
        element.set(name, str(max(1, round(int(value) * factor))))


def _scale_shape_xml(shape, factor: float) -> None:
    root = shape.element

    # Geometry and text-box insets are stored as EMU integer attributes.
    for element in root.iter():
        for name in EMU_ATTRIBUTES:
            _scale_integer_attribute(element, name, factor)

        # Text sizes use hundredths of a point and only belong to text properties.
        if element.tag in TEXT_SIZE_ELEMENTS:
            _scale_integer_attribute(element, "sz", factor)

        # Paragraph spacing in points uses hundredths of a point.
        if element.tag == qn("a:spcPts"):
            _scale_integer_attribute(element, "val", factor)


def repair(source: Path, destination: Path) -> dict:
    presentation = Presentation(str(source))
    slide_width = int(presentation.slide_width)
    slide_height = int(presentation.slide_height)
    factor = 0.75
    repaired: list[dict] = []

    for slide_number, slide in enumerate(presentation.slides, 1):
        if not slide.shapes:
            continue
        max_right = max(shape.left + shape.width for shape in slide.shapes)
        max_bottom = max(shape.top + shape.height for shape in slide.shapes)

        # Mixed-format source: oversized slides were authored on a 960 x 540 pt
        # canvas, while the presentation itself is 720 x 405 pt. Requiring a
        # large overflow avoids touching intentional edge bleed or decoration.
        if max_right <= slide_width * 1.15 and max_bottom <= slide_height * 1.15:
            continue

        before = {
            "right_pt": round(max_right / 12700, 2),
            "bottom_pt": round(max_bottom / 12700, 2),
        }
        for shape in slide.shapes:
            _scale_shape_xml(shape, factor)

        after_right = max(shape.left + shape.width for shape in slide.shapes)
        after_bottom = max(shape.top + shape.height for shape in slide.shapes)
        repaired.append(
            {
                "slide": slide_number,
                "scale": factor,
                "before": before,
                "after": {
                    "right_pt": round(after_right / 12700, 2),
                    "bottom_pt": round(after_bottom / 12700, 2),
                },
            }
        )

    destination.parent.mkdir(parents=True, exist_ok=True)
    presentation.save(str(destination))
    return {
        "source": str(source.resolve()),
        "destination": str(destination.resolve()),
        "slide_size_pt": [round(slide_width / 12700, 2), round(slide_height / 12700, 2)],
        "repaired": repaired,
    }


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("source", type=Path)
    parser.add_argument("destination", type=Path)
    args = parser.parse_args()
    print(json.dumps(repair(args.source, args.destination), ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
