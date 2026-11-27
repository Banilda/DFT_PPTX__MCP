import pytest

from pptx_engine.composition_renderer import CB_DFT_FONT_LIGHT, CB_DFT_FONT_MEDIUM, plan_composition


def test_cb_dft_uses_theme_font_family_names() -> None:
    assert CB_DFT_FONT_LIGHT == "CB_Stem Light"
    assert CB_DFT_FONT_MEDIUM == "CB_Stem Medium"


def test_plan_three_columns_uses_grid_and_validates_payloads() -> None:
    plan = plan_composition(
        {
            "composition": "three-columns",
            "title": "Три приоритета",
            "bindings": [
                {"slot": f"item-{index}", "component": "kpi", "data": {"value": str(index), "label": f"Показатель {index}", "size": "m"}}
                for index in range(1, 4)
            ],
        }
    )
    assert [block["width"] for block in plan["blocks"]] == pytest.approx([287.8733] * 3, abs=0.001)
    assert plan["blocks"][-1]["left"] + plan["blocks"][-1]["width"] == pytest.approx(925.64, abs=0.001)


def test_plan_rejects_duplicate_slot_bindings() -> None:
    with pytest.raises(ValueError, match="only once"):
        plan_composition(
            {
                "composition": "two-columns",
                "title": "Дубли",
                "bindings": [
                    {"slot": "left", "component": "thesis", "data": {"title": "A", "body": "B"}},
                    {"slot": "left", "component": "thesis", "data": {"title": "C", "body": "D"}},
                ],
            }
        )


def test_plan_rejects_component_in_incompatible_slot() -> None:
    with pytest.raises(ValueError, match="accepts only"):
        plan_composition(
            {
                "composition": "hero-exhibit",
                "title": "Несовместимость",
                "bindings": [
                    {"slot": "exhibit", "component": "kpi", "data": {"value": "1", "label": "KPI"}},
                ],
            }
        )


def test_plan_rejects_unified_renderer_not_yet_supported() -> None:
    with pytest.raises(ValueError, match="no unified renderer yet"):
        plan_composition(
            {
                "composition": "hero-exhibit",
                "title": "График",
                "bindings": [
                    {
                        "slot": "exhibit",
                        "component": "chart",
                        "data": {"chart_type": "bar", "title": "A", "categories": ["x"], "series": [{"name": "s", "values": [1]}]},
                    }
                ],
            }
        )


def test_plan_supports_portrait_image_adapter() -> None:
    plan = plan_composition(
        {
            "composition": "three-columns",
            "title": "Документ",
            "bindings": [
                {
                    "slot": "item-1",
                    "component": "image",
                    "data": {"path": "cover.png", "alt": "Обложка", "fit": "contain", "aspect_ratio": "portrait"},
                }
            ],
        }
    )
    assert plan["blocks"][0]["height"] == 280


def test_fixed_media_column_leaves_equal_fill_columns() -> None:
    plan = plan_composition(
        {
            "composition": "media-two-fill",
            "title": "Документ",
            "bindings": [
                {"slot": "media", "component": "image", "data": {"path": "cover.png", "alt": "Обложка", "aspect_ratio": "portrait"}},
                {"slot": "detail-1", "component": "list", "data": {"title": "Этапы", "items": ["A"]}},
                {"slot": "detail-2", "component": "callout", "data": {"text": "Решение"}},
            ],
        }
    )
    widths = [block["width"] for block in plan["blocks"]]
    assert widths[0] == 220
    assert widths[1] == pytest.approx(widths[2])
    assert sum(widths) + 28 == pytest.approx(891.62)
