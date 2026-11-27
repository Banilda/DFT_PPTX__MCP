from pptx_engine.presentation_audit import audit_presentation_summary
from pptx_engine.presets import get_preset


def shape(name, **overrides):
    value = {
        "name": name, "type": 17, "left": 34.02, "top": 100,
        "width": 200, "height": 50, "text": "Text", "placeholder": None,
        "font": {"name": "CB Stem Light", "size_pt": 14, "rgb": "#20262C", "theme_color": 0, "visible": -1},
        "fill": {"rgb": "#FFFFFF", "theme_color": 0, "visible": 0},
        "line": {"rgb": "#FFFFFF", "theme_color": 0, "visible": 0},
        "text_overflow": False,
    }
    value.update(overrides)
    return value


def audit(*shapes):
    return audit_presentation_summary({
        "name": "deck.pptx", "width": 960, "height": 540,
        "slides": [{"number": 1, "name": "Slide1", "layout": "Заголовок и объект", "shapes": list(shapes)}],
    }, get_preset("cb-dft"))


def test_clean_cb_shape_has_no_issues() -> None:
    assert audit(shape("Body"))["summary"]["warnings"] == 0


def test_audit_detects_bounds_overflow_font_and_color() -> None:
    result = audit(shape(
        "Broken", left=900, width=100, text_overflow=True,
        bound_height=80, frame_height=50,
        font={"name": "Comic Sans MS", "size_pt": 14, "rgb": "#123456", "theme_color": 0, "visible": -1},
    ))
    codes = {issue["code"] for issue in result["slides"][0]["issues"]}
    assert {"out_of_bounds", "text_overflow", "font_family", "color_palette"} <= codes


def test_audit_ignores_contained_text_but_flags_partial_overlap() -> None:
    contained = audit(
        shape("Outer", left=10, top=10, width=300, height=200),
        shape("Inner", left=20, top=20, width=100, height=30),
    )
    assert not any(issue["code"] == "text_overlap" for issue in contained["slides"][0]["issues"])
    partial = audit(
        shape("One", left=10, top=10, width=200, height=50),
        shape("Two", left=150, top=10, width=200, height=50),
    )
    assert any(issue["code"] == "text_overlap" for issue in partial["slides"][0]["issues"])

