from __future__ import annotations

from copy import deepcopy
from pathlib import Path
from typing import Any


_PRESETS: dict[str, dict[str, Any]] = {
    "cb-dft": {
        "id": "cb-dft",
        "name": "CB DFT presentation guidelines",
        "kind": "powerpoint_design",
        "version": 1,
        "description": "Full Bank of Russia DFT presentation system extracted from the official guideline deck.",
        "source": {
            "template": "input/Гайдлайны ДФТ презентация.pptx",
            "sha256": "6372c93bfec684cc79c609e110611b6bbb63bc04d46076e07636898b8dced1ad",
            "slide_count": 44,
            "master_count": 1,
        },
        "slide_size": {"width_pt": 960.0, "height_pt": 540.0, "aspect_ratio": "16:9"},
        "theme": {
            "color_scheme": "CB DS color tokens",
            "font_scheme": "CB Stem Text tokens",
            "major_font": "CB_Stem Medium",
            "minor_font": "CB_Stem Light",
            "colors": {
                "dark_1": "windowText",
                "light_1": "window",
                "dark_2": "#D9D9D9",
                "light_2": "#F2F2F2",
                "accent_1": "#0088BB",
                "accent_2": "#FFBB44",
                "accent_3": "#70AA70",
                "accent_4": "#EE1133",
                "accent_5": "#CC4488",
                "accent_6": "#FF5A5A",
                "hyperlink": "#3DCAFF",
                "followed_hyperlink": "#7F7F7F",
            },
        },
        "grid": {
            "canvas_pt": [960.0, 540.0],
            "left_margin_pt": 34.02,
            "right_edge_pt": 925.64,
            "content_top_pt": 85.04,
            "content_bottom_pt": 486.38,
            "footer_top_pt": 500.5,
            "two_column_gap_pt": 13.23,
        },
        "layouts": [
            {"index": 1, "name": "Титульный слайд", "purpose": "cover"},
            {"index": 2, "name": "Разделитель слайдов", "purpose": "section_divider"},
            {"index": 3, "name": "Заголовок и объект", "purpose": "title_and_content"},
            {"index": 4, "name": "Два объекта", "purpose": "two_columns"},
            {"index": 5, "name": "2 объекта (Инверсный)", "purpose": "two_columns_inverse"},
            {"index": 6, "name": "Объект с подписью", "purpose": "content_with_caption"},
            {"index": 7, "name": "Рисунок с подписью", "purpose": "picture_with_caption"},
            {"index": 8, "name": "Заключительный слайд", "purpose": "closing"},
            {"index": 9, "name": "Инверсный слайд ", "purpose": "inverse"},
            {"index": 10, "name": "Пустой слайд", "purpose": "blank"},
        ],
        "component_examples": {
            "chart": [{"slide": 26, "role": "canonical_chart"}],
            "table": [
                {"slide": 30, "role": "canonical_table"},
                {"slide": 31, "role": "comparison_table"},
                {"slide": 40, "role": "real_world_table"},
                {"slide": 43, "role": "real_world_table"},
            ],
            "information_blocks": [{"slides": [9, 10, 11, 12, 13, 14, 15, 16, 17, 18]}],
            "timelines": [{"slides": [21, 22, 23, 24]}],
            "schemes": [{"slides": [27, 28]}],
        },
        "application_rules": {
            "import_with_powerpoint": True,
            "preserve_native_master": True,
            "do_not_rebuild_with_python": True,
            "do_not_apply_layouts_implicitly": True,
            "checkpoint_before_import": True,
        },
        "limitations": [
            "Importing the design adds the native master and layouts but does not automatically re-layout existing slides.",
            "The guideline deck includes examples and icon-library slides; only explicitly listed component examples are canonical.",
        ],
    },
    "cb-stem": {
        "id": "cb-stem",
        "name": "CB Stem",
        "kind": "typography",
        "version": 1,
        "description": "Typography system based on the supplied CB Stem font family.",
        "source": {
            "archive": "input/CB_Stem.rar",
            "note": "The source archive contains fonts only; colors, geometry, and layouts are intentionally unspecified.",
        },
        "font_families": {
            "regular": "CB_Stem",
            "italic": "CB_Stem",
            "medium": "CB_Stem Medium",
            "light": "CB_Stem Light",
            "extra_light": "CB_Stem Extra Light",
        },
        "roles": {
            "title": {"font_name": "CB_Stem Medium", "size_pt": 28.0, "bold": False, "italic": False},
            "subtitle": {"font_name": "CB_Stem Light", "size_pt": 18.0, "bold": False, "italic": False},
            "section_title": {"font_name": "CB_Stem Medium", "size_pt": 24.0, "bold": False, "italic": False},
            "body": {"font_name": "CB_Stem Light", "size_pt": 12.0, "bold": False, "italic": False},
            "emphasis": {"font_name": "CB_Stem Medium", "size_pt": 14.0, "bold": False, "italic": False},
            "caption": {"font_name": "CB_Stem Light", "size_pt": 10.0, "bold": False, "italic": False},
            "table_header": {"font_name": "CB_Stem Medium", "size_pt": 14.0, "bold": False, "italic": False},
            "table_body": {"font_name": "CB_Stem Light", "size_pt": 12.0, "bold": False, "italic": False},
        },
        "application_rules": {
            "preserve_geometry": True,
            "preserve_colors": True,
            "preserve_text": True,
            "preserve_paragraph_formatting": True,
            "change_font_size": False,
            "role_detection": "placeholder type first, then shape name; other text uses body",
        },
        "limitations": [
            "Font files must be installed in Windows before PowerPoint can render them.",
            "This preset does not define a color palette, slide master, or custom layouts.",
        ],
    }
}


def preset_template_path(preset_id: str) -> Path:
    preset = get_preset(preset_id)
    relative = preset.get("source", {}).get("template")
    if not relative:
        raise ValueError(f"Preset {preset_id!r} has no PowerPoint template.")
    path = Path(__file__).resolve().parents[2] / relative
    if not path.is_file():
        raise FileNotFoundError(f"Preset template is missing: {path}")
    return path


def list_presets() -> list[dict[str, Any]]:
    return [
        {
            "id": preset["id"],
            "name": preset["name"],
            "kind": preset["kind"],
            "version": preset["version"],
            "description": preset["description"],
        }
        for preset in _PRESETS.values()
    ]


def get_preset(preset_id: str) -> dict[str, Any]:
    normalized = preset_id.strip().casefold()
    try:
        return deepcopy(_PRESETS[normalized])
    except KeyError as exc:
        available = ", ".join(sorted(_PRESETS))
        raise ValueError(f"Unknown preset {preset_id!r}. Available presets: {available}.") from exc

