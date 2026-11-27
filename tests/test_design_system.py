from pathlib import Path

from pptx_engine.design_system import (
    get_composition_preset,
    list_composition_presets,
    resolve_equal_columns,
    resolve_grid_row,
    write_design_system_catalog,
)


def test_composition_presets_have_stable_links() -> None:
    presets = list_composition_presets()
    assert {item["id"] for item in presets} >= {"bento", "status-bento", "three-columns", "four-columns", "pros-cons"}
    assert get_composition_preset("three-columns")["href"] == "#composition-three-columns"
    assert get_composition_preset("status-bento")["href"] == "#composition-status-bento"


def test_equal_columns_adapt_from_three_to_four() -> None:
    assert resolve_equal_columns(3) == [4, 4, 4]
    assert resolve_equal_columns(4) == [3, 3, 3, 3]


def test_grid_row_resolves_spans_inside_frame() -> None:
    boxes = resolve_grid_row([4, 4, 4], frame_left=34, frame_width=892, gap=12)
    assert boxes[0]["left"] == 34
    assert round(boxes[-1]["left"] + boxes[-1]["width"], 4) == 926
    assert all(box["width"] > 0 for box in boxes)


def test_catalog_contains_component_and_composition_anchors(tmp_path: Path) -> None:
    page = write_design_system_catalog(tmp_path)
    text = page.read_text(encoding="utf-8")
    assert 'id="component-kpi"' in text
    assert 'id="composition-bento"' in text
    assert (tmp_path / "design-system.json").is_file()

