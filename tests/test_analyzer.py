from __future__ import annotations

from pathlib import Path

from pptx.util import Inches

from pptx_engine.analyzer import analyze_presentation
from pptx_engine.models import PresentationData


def test_analyzes_geometry_and_mixed_runs(sample_pptx: Path) -> None:
    data = analyze_presentation(sample_pptx)
    assert data.slide_count == 1
    assert data.width.emu == Inches(13.333333)
    shape = data.slides[0].shapes[0]
    assert shape.name == "Editable body"
    assert shape.geometry.left.emu == Inches(1)
    assert shape.z_order == 0
    assert shape.text is not None
    assert [run.text for run in shape.text.paragraphs[0].runs] == ["Hello ", "world"]
    assert shape.text.paragraphs[0].runs[0].font.bold.value is True
    assert shape.text.paragraphs[0].runs[1].font.name.value == "Arial"
    PresentationData.model_validate_json(data.model_dump_json())


def test_unknown_is_not_replaced_by_default(sample_pptx: Path) -> None:
    data = analyze_presentation(sample_pptx)
    run = data.slides[0].shapes[0].text.paragraphs[0].runs[1]
    assert run.font.bold.value is None
    assert run.font.bold.source == "unknown"
