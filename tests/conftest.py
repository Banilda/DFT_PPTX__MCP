from __future__ import annotations

from pathlib import Path

import pytest
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt


@pytest.fixture
def sample_pptx(tmp_path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    shape = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(5), Inches(1.5))
    shape.name = "Editable body"
    shape.text_frame.margin_left = Inches(0.1)
    paragraph = shape.text_frame.paragraphs[0]
    paragraph.alignment = PP_ALIGN.CENTER
    run1 = paragraph.add_run()
    run1.text = "Hello "
    run1.font.name = "Aptos"
    run1.font.size = Pt(22)
    run1.font.bold = True
    run1.font.color.rgb = RGBColor(12, 34, 56)
    run2 = paragraph.add_run()
    run2.text = "world"
    run2.font.name = "Arial"
    run2.font.size = Pt(18)
    path = tmp_path / "sample.pptx"
    prs.save(path)
    return path
