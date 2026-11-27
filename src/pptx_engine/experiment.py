from __future__ import annotations

import json
import shutil
from pathlib import Path

from .draft import _replace_semantic_card, _replace_title, extract_slide_content
from .powerpoint import powerpoint_app


def _shape_at(slide, path: str):
    """Return a shape or group child addressed by a stable 1-based index path."""
    parts = [int(part) for part in path.split(".")]
    shape = slide.Shapes.Item(parts[0])
    for part in parts[1:]:
        shape = shape.GroupItems.Item(part)
    return shape


def _geometry_signature(slide) -> list[dict]:
    signature = []
    for index in range(1, int(slide.Shapes.Count) + 1):
        shape = slide.Shapes.Item(index)
        signature.append(
            {
                "index": index,
                "name": str(shape.Name),
                "type": int(shape.Type),
                "left": round(float(shape.Left), 3),
                "top": round(float(shape.Top), 3),
                "width": round(float(shape.Width), 3),
                "height": round(float(shape.Height), 3),
                "rotation": round(float(shape.Rotation), 3),
            }
        )
    return signature


def _replace(slide, path: str, values: list[str], title: bool = False) -> list[str]:
    shape = _shape_at(slide, path)
    if title:
        return _replace_title(shape, values[0])
    return _replace_semantic_card(shape, values)


def create_composition_experiment(
    source: Path,
    layout_dir: Path,
    output: Path,
    preview_dir: Path,
    report_path: Path,
) -> dict:
    """Build four exact-source/control slides and four content-first variants."""
    source = source.resolve()
    layout_dir = layout_dir.resolve()
    output = output.resolve()
    preview_dir = preview_dir.resolve()
    report_path = report_path.resolve()
    output.parent.mkdir(parents=True, exist_ok=True)
    preview_dir.mkdir(parents=True, exist_ok=True)

    contents = {item.number: item for item in extract_slide_content(source)}
    plans = [
        {
            "source_slide": 1,
            "layout": "kpi_mixed",
            "rationale": "Определение — главный блок; масштаб и три уровня вынесены в самостоятельные доказательства.",
            "slots": {
                "1": [contents[1].title],
                "5": [contents[1].items[0]],
                "2": contents[1].items[8:10],
                "3": contents[1].items[1:8],
                "4": contents[1].items[10:11],
            },
        },
        {
            "source_slide": 4,
            "layout": "decomposition_kpi",
            "rationale": "Система показана через определение, два KPI-блока и функциональную декомпозицию.",
            "slots": {
                "1": [contents[4].title],
                "2": [contents[4].items[0]],
                "6": ["> 180", "банков · ~12 тыс. отделений собирают биометрию"],
                "7": ["124", "банка предоставляют дистанционные услуги"],
                "3": ["7,2 млн образцов", "собрано в банках", "3,8 млн образцов", "собрано в приложении"],
                "8": [
                    "Модальности",
                    "Изображение лица · голос",
                    "Запущенные сервисы",
                    "Кредиты · счета и вклады · пенсии · бизнес · метро",
                ],
                "9.1": ["Планы"],
                "10.1": ["Новые сервисы и развитие каналов"],
            },
        },
        {
            "source_slide": 7,
            "layout": "arguments_conclusion",
            "rationale": "Два подхода сопоставлены как аргументы, а международный масштаб собран в вывод.",
            "slots": {
                "1": [contents[7].title],
                "2": [contents[7].items[0]],
                "5": [contents[7].items[1]],
                "3": contents[7].items[2:8],
            },
        },
        {
            "source_slide": 14,
            "layout": "three_cards",
            "rationale": "Три механизма становятся равноправными карточками; масштаб и география — нижним выводом.",
            "slots": {
                "1": [contents[14].title],
                "2": contents[14].items[0:3],
                "3": contents[14].items[3:6],
                "4": contents[14].items[6:9],
                "5": contents[14].items[9:11],
                "6": contents[14].items[11:24],
            },
        },
    ]

    shutil.copy2(layout_dir / f"{plans[0]['layout']}.pptx", output)
    slide_reports = []
    with powerpoint_app() as app:
        presentation = app.Presentations.Open(
            str(output), ReadOnly=False, Untitled=False, WithWindow=False
        )
        source_presentation = app.Presentations.Open(
            str(source), ReadOnly=True, Untitled=False, WithWindow=False
        )
        try:
            # The copied seed becomes the first B slide; insert its A control before it.
            presentation.Slides.InsertFromFile(str(source), 0, 1, 1)
            for plan_index, plan in enumerate(plans):
                if plan_index:
                    presentation.Slides.InsertFromFile(
                        str(source), presentation.Slides.Count, plan["source_slide"], plan["source_slide"]
                    )
                    presentation.Slides.InsertFromFile(
                        str(layout_dir / f"{plan['layout']}.pptx"), presentation.Slides.Count
                    )

                control_index = plan_index * 2 + 1
                variant_index = control_index + 1
                control = presentation.Slides(control_index)
                variant = presentation.Slides(variant_index)
                source_slide = source_presentation.Slides(plan["source_slide"])
                warnings: list[str] = []
                for path, values in plan["slots"].items():
                    warnings.extend(_replace(variant, path, values, title=path == "1"))

                source_blocks = [contents[plan["source_slide"]].title, *contents[plan["source_slide"]].items]
                assigned_blocks = [value for values in plan["slots"].values() for value in values]
                # Variants may condense source wording to expose the intended hierarchy.
                introduced = [value for value in assigned_blocks if value not in source_blocks]
                missing = [value for value in source_blocks if value not in assigned_blocks]
                geometry_equal = _geometry_signature(control) == _geometry_signature(source_slide)
                slide_reports.append(
                    {
                        "source_slide": plan["source_slide"],
                        "control_slide": control_index,
                        "variant_slide": variant_index,
                        "layout": plan["layout"],
                        "rationale": plan["rationale"],
                        "source_geometry_preserved_in_control": geometry_equal,
                        "missing_source_text_blocks": missing,
                        "introduced_labels": introduced,
                        "warnings": warnings,
                    }
                )

            presentation.Save()
            for index in range(1, int(presentation.Slides.Count) + 1):
                presentation.Slides(index).Export(
                    str(preview_dir / f"slide-{index:02d}.png"), "PNG"
                )
        finally:
            source_presentation.Close()
            presentation.Close()

    report = {
        "source": str(source),
        "output": str(output),
        "method": "A is the untouched source slide; B is a content-first composition using an editable guideline slide.",
        "slide_count": 8,
        "pairs": slide_reports,
        "limitations": [
            "Variant B reuses editable guideline geometry; it does not reproduce source charts or diagrams as pictures.",
            "No font is reduced automatically; every detected overflow is reported.",
            "PowerPoint text metrics are used for overflow checks, but final visual review is still required.",
        ],
    }
    report_path.parent.mkdir(parents=True, exist_ok=True)
    report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    return report
