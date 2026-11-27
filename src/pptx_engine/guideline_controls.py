from __future__ import annotations

import json
import shutil
from pathlib import Path

from .adaptive_experiment import BLUE, GRAY, TEXT, _card, _clear_content, _set_font
from .component_catalog import _chart, _label, _rect
from .component_registry import ComponentRegistry, write_llm_catalog
from .draft import extract_slide_content
from .powerpoint import powerpoint_app


ARCHETYPES = [
    {"id": "cover", "guideline_slide": 1, "purpose": "presentation opening", "preserve": ["theme", "blue hero field", "logo placement", "title axis"]},
    {"id": "contents", "guideline_slide": 2, "purpose": "navigation", "preserve": ["single left axis", "row rhythm"]},
    {"id": "inverse_columns", "guideline_slide": 6, "purpose": "three parallel arguments on blue", "preserve": ["inverse palette", "column rhythm"]},
    {"id": "editorial_argument", "guideline_slide": 8, "purpose": "arguments plus conclusion", "preserve": ["asymmetric conclusion", "left alignment"]},
    {"id": "kpi_comment", "guideline_slide": 17, "purpose": "large number with commentary", "preserve": ["large KPI", "comment column"]},
    {"id": "chart_narrative", "guideline_slide": 18, "purpose": "chart plus narrative", "preserve": ["text/chart asymmetry", "source position"]},
    {"id": "masonry", "guideline_slide": 21, "purpose": "unequal editorial blocks", "preserve": ["variable block sizes", "reading order"]},
    {"id": "detailed_example", "guideline_slide": 28, "purpose": "main story plus side notes", "preserve": ["lead/secondary hierarchy", "tags", "navigation"]},
    {"id": "divider", "guideline_slide": 29, "purpose": "numbered section divider", "preserve": ["blue brand field", "large section number", "title axis"]},
    {"id": "section_cover", "guideline_slide": 30, "purpose": "minimal section pause", "preserve": ["blue brand field", "large white space"]},
    {"id": "map", "guideline_slide": 31, "purpose": "geographic evidence", "preserve": ["approved map styling", "highlight color"]},
]


def _text(shape, value: str, size: float, medium: bool = False, color: int = TEXT, align: int = 1):
    frame = shape.TextFrame2; frame.TextRange.Text = value
    frame.TextRange.ParagraphFormat.Alignment = align
    _set_font(frame.TextRange.Font, size=size, bold=medium, color=color)


def _seed_slide(presentation, seed: Path):
    presentation.Slides.InsertFromFile(str(seed), presentation.Slides.Count)
    slide = presentation.Slides(presentation.Slides.Count); _clear_content(slide)
    return slide


def build_guideline_controls(source: Path, layout_dir: Path, output_dir: Path) -> dict:
    source, layout_dir, output_dir = source.resolve(), layout_dir.resolve(), output_dir.resolve()
    output_dir.mkdir(parents=True, exist_ok=True); previews = output_dir / "previews"; previews.mkdir(exist_ok=True)
    output = output_dir / "five-control-slides.pptx"
    contents = {item.number: item for item in extract_slide_content(source)}
    shutil.copy2(layout_dir / "cover.pptx", output)
    with powerpoint_app() as app:
        presentation = app.Presentations.Open(str(output), ReadOnly=False, Untitled=False, WithWindow=False)
        try:
            # 1. Real guideline cover: preserve its theme and composition.
            cover = presentation.Slides(1)
            _text(cover.Shapes(1), "ПУЛЬС ФИНТЕХА\rДайджест ключевых событий", 28, medium=True, color=BLUE)
            _text(cover.Shapes(2), "III квартал 2026 года", 13, medium=False)

            # 2. Real guideline divider, not a newly drawn imitation.
            presentation.Slides.InsertFromFile(str(layout_dir / "section_divider.pptx"), presentation.Slides.Count)
            divider = presentation.Slides(2)
            _text(divider.Shapes(1), "Цифровые валюты центральных банков", 28, medium=True, color=BLUE)
            _text(divider.Shapes(2), "Пульс финтеха · III квартал 2026", 11, color=0xFFFFFF)
            _text(divider.Shapes(3), "1", 56, medium=False, color=BLUE)

            # 3. Editorial news: one lead article and two secondary notes, no equal-card grid.
            slide = _seed_slide(presentation, layout_dir / "kpi_mixed.pptx")
            _text(slide.Shapes(1), "ЦВЦБ: ключевые события квартала", 28, medium=False)
            main_title, main_body = contents[6].items[1], contents[6].items[0]
            _label(slide, 48, 158, 526, 68, main_title, 20, True, BLUE)
            _label(slide, 48, 236, 526, 224, main_body, 12, False, TEXT)
            _rect(slide, 600, 158, 312, 136)
            _label(slide, 620, 174, 272, 58, contents[6].items[5], 14, True)
            _label(slide, 620, 240, 272, 38, contents[6].items[4][:190], 8.5)
            _rect(slide, 600, 306, 312, 154)
            _label(slide, 620, 322, 272, 62, contents[6].items[8], 14, True)
            _label(slide, 620, 392, 272, 48, contents[6].items[7][:210], 8.5)

            # 4. Analytics: chart area plus left-aligned KPI strip, inspired by guideline slide 18.
            slide = _seed_slide(presentation, layout_dir / "kpi_mixed.pptx")
            _text(slide.Shapes(1), "Динамика рынка криптоактивов", 28)
            _label(slide, 48, 158, 280, 36, "Структура рынка", 18, True)
            for i, (value, label) in enumerate((("57,4%", "BTC"), ("9,3%", "ETH"), ("17,8%", "стейблкоины"))):
                y = 214 + i * 82
                _label(slide, 48, y, 150, 42, value, 32, True, BLUE)
                _label(slide, 202, y + 10, 126, 24, label, 12)
            _chart(slide, 356, 158, 556, 302)

            # 5. Expert/editorial comment with avatar circle and supporting source block.
            slide = _seed_slide(presentation, layout_dir / "kpi_mixed.pptx")
            _text(slide.Shapes(1), "Комментарий к изменениям регулирования", 28)
            avatar = slide.Shapes.AddShape(9, 48, 170, 86, 86)
            avatar.Fill.Solid(); avatar.Fill.ForeColor.RGB = BLUE; avatar.Line.Visible = 0
            _label(slide, 48, 194, 86, 32, "ЦБ", 20, True, 0xFFFFFF, 2)
            _label(slide, 158, 174, 260, 28, "Редакционный комментарий", 16, True)
            _label(slide, 158, 208, 260, 24, "Пульс финтеха", 11, False, 0x777777)
            _label(slide, 48, 286, 610, 154, contents[9].items[2], 12.5, False)
            _rect(slide, 686, 170, 226, 270)
            _label(slide, 706, 192, 186, 28, "Контекст", 16, True, BLUE)
            _label(slide, 706, 232, 186, 142, contents[9].items[0], 11)
            _label(slide, 706, 392, 186, 22, "Источник", 10, True)

            presentation.Save()
            for index in range(1, 6): presentation.Slides(index).Export(str(previews / f"slide-{index:02d}.png"), "PNG")
        finally:
            presentation.Close()

    write_llm_catalog(output_dir / "registry")
    (output_dir / "archetypes.json").write_text(json.dumps({"version": 1, "archetypes": ARCHETYPES}, ensure_ascii=False, indent=2), encoding="utf-8")
    report = {"output": str(output), "slides": 5, "source": str(source), "guideline_reuse": {"cover": "guideline slide 1", "divider": "guideline slide 29"}, "rules": ["CB Stem Medium instead of synthetic bold", "left alignment by default", "variable component proportions", "approved cover/divider archetypes reused"]}
    (output_dir / "report.json").write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    return report
