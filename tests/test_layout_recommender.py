from pptx_engine.layout_recommender import recommend_layouts_for_slide
from pptx_engine.presets import get_preset


LAYOUTS = get_preset("cb-dft")["layouts"]


def shape(name, *, text="", left=0, width=100, type_code=17, placeholder_type=None, table=None, chart=None):
    return {
        "name": name,
        "text": text,
        "left": left,
        "width": width,
        "type": type_code,
        "placeholder": {"type": placeholder_type} if placeholder_type else None,
        "table": table,
        "chart": chart,
    }


def test_first_sparse_slide_recommends_cover() -> None:
    slide = {
        "number": 1,
        "width": 960,
        "shapes": [shape("Title", text="Доклад", placeholder_type=1)],
    }
    candidates = recommend_layouts_for_slide(slide, LAYOUTS)
    assert candidates[0]["purpose"] == "cover"


def test_chart_slide_recommends_wide_content_layout() -> None:
    slide = {
        "number": 5,
        "width": 960,
        "shapes": [
            shape("Заголовок 1", text="Динамика", placeholder_type=1),
            shape("Chart", left=40, width=880, type_code=3, chart={"series": []}),
        ],
    }
    candidates = recommend_layouts_for_slide(slide, LAYOUTS)
    assert candidates[0]["purpose"] == "title_and_content"


def test_two_sided_content_recommends_two_columns() -> None:
    slide = {
        "number": 7,
        "width": 960,
        "shapes": [
            shape("Left", text="Аргументы за", left=40, width=400),
            shape("Right", text="Аргументы против", left=520, width=400),
        ],
    }
    candidates = recommend_layouts_for_slide(slide, LAYOUTS)
    assert candidates[0]["purpose"] == "two_columns"


def test_picture_and_text_recommends_picture_caption_layout() -> None:
    slide = {
        "number": 8,
        "width": 960,
        "shapes": [
            shape("Text", text="Описание", left=40, width=360),
            shape("Picture", left=430, width=490, type_code=13),
        ],
    }
    candidates = recommend_layouts_for_slide(slide, LAYOUTS)
    assert candidates[0]["purpose"] == "picture_with_caption"


def test_existing_canonical_layout_is_preserved() -> None:
    slide = {
        "number": 4,
        "width": 960,
        "current_layout": "Разделитель слайдов",
        "shapes": [
            shape("Section title", text="Результаты", left=490, width=430),
            {
                **shape("Section number", text="2", left=34, width=212),
                "font": {"size_pt": 150},
            },
        ],
    }
    candidates = recommend_layouts_for_slide(slide, LAYOUTS)
    assert candidates[0]["purpose"] == "section_divider"
    assert "каноническим CB DFT" in candidates[0]["reasons"][0]

