from __future__ import annotations

from collections import Counter
from typing import Any


ALLOWED_FONT_FAMILIES = {
    "cb stem",
    "cb stem medium",
    "cb stem light",
    "cb stem extra light",
}

ALLOWED_COLORS = {
    "#000000", "#FFFFFF", "#20262C", "#68737C", "#7F7F7F",
    "#D9D9D9", "#E8F3F6", "#F1F3F4", "#F2F2F2",
    "#007EA6", "#0088BB", "#3DCAFF", "#70AA70", "#CC4488",
    "#EE1133", "#FF5A5A", "#FFBB44",
}


def _font_key(value: str | None) -> str:
    return " ".join((value or "").replace("_", " ").casefold().split())


def _issue(code: str, severity: str, message: str, shape: str | None = None, **details) -> dict[str, Any]:
    result = {"code": code, "severity": severity, "message": message}
    if shape is not None:
        result["shape"] = shape
    if details:
        result["details"] = details
    return result


def _intersection_ratio(first: dict[str, Any], second: dict[str, Any]) -> float:
    left = max(float(first["left"]), float(second["left"]))
    top = max(float(first["top"]), float(second["top"]))
    right = min(float(first["left"]) + float(first["width"]), float(second["left"]) + float(second["width"]))
    bottom = min(float(first["top"]) + float(first["height"]), float(second["top"]) + float(second["height"]))
    if right <= left or bottom <= top:
        return 0.0
    overlap = (right - left) * (bottom - top)
    smaller = min(float(first["width"]) * float(first["height"]), float(second["width"]) * float(second["height"]))
    return overlap / smaller if smaller else 0.0


def _contains(first: dict[str, Any], second: dict[str, Any], tolerance: float = 1.0) -> bool:
    return (
        float(first["left"]) <= float(second["left"]) + tolerance
        and float(first["top"]) <= float(second["top"]) + tolerance
        and float(first["left"]) + float(first["width"]) >= float(second["left"]) + float(second["width"]) - tolerance
        and float(first["top"]) + float(first["height"]) >= float(second["top"]) + float(second["height"]) - tolerance
    )


def audit_presentation_summary(
    presentation: dict[str, Any],
    preset: dict[str, Any],
) -> dict[str, Any]:
    width = float(presentation["width"])
    height = float(presentation["height"])
    slide_results = []
    title_sizes: list[float] = []

    for slide in presentation["slides"]:
        issues: list[dict[str, Any]] = []
        shapes = slide["shapes"]
        for shape in shapes:
            name = str(shape["name"])
            left, top = float(shape["left"]), float(shape["top"])
            shape_width, shape_height = float(shape["width"]), float(shape["height"])
            if left < -0.5 or top < -0.5 or left + shape_width > width + 0.5 or top + shape_height > height + 0.5:
                issues.append(_issue("out_of_bounds", "error", "Объект выходит за границы слайда.", name))
            if shape.get("text_overflow"):
                issues.append(_issue(
                    "text_overflow", "error", "Текст не помещается в текстовую рамку.", name,
                    bound_height=shape.get("bound_height"), frame_height=shape.get("frame_height"),
                ))
            font = shape.get("font") or {}
            font_name = font.get("name")
            if font_name and _font_key(font_name) not in ALLOWED_FONT_FAMILIES:
                issues.append(_issue("font_family", "warning", f"Шрифт {font_name!r} не входит в семейство CB Stem.", name))
            for color_scope in ("font", "fill", "line"):
                color = (shape.get(color_scope) or {}).get("rgb")
                theme_color = (shape.get(color_scope) or {}).get("theme_color")
                visible = (shape.get(color_scope) or {}).get("visible", -1)
                if color and visible != 0 and not theme_color and color.upper() not in ALLOWED_COLORS:
                    issues.append(_issue("color_palette", "warning", f"Цвет {color} вне палитры CB DFT.", name, scope=color_scope))
            placeholder = shape.get("placeholder") or {}
            if placeholder.get("type") in {1, 3, 5}:
                size = font.get("size_pt")
                if size:
                    title_sizes.append(round(float(size), 1))
                if abs(left - 34.02) > 4:
                    issues.append(_issue("title_grid", "info", "Заголовок отклонён от левой оси CB DFT.", name, expected=34.02, actual=round(left, 2)))

        text_shapes = [
            shape for shape in shapes
            if str(shape.get("text") or "").strip() and shape.get("type") == 17
        ]
        for index, first in enumerate(text_shapes):
            for second in text_shapes[index + 1:]:
                if _contains(first, second) or _contains(second, first):
                    continue
                ratio = _intersection_ratio(first, second)
                if ratio >= 0.2:
                    issues.append(_issue(
                        "text_overlap", "warning", "Текстовые объекты заметно перекрываются.",
                        f"{first['name']} ↔ {second['name']}", ratio=round(ratio, 3),
                    ))
        counts = Counter(issue["severity"] for issue in issues)
        slide_results.append({
            "slide_number": slide["number"],
            "slide_name": slide["name"],
            "layout": slide.get("layout"),
            "counts": {"error": counts["error"], "warning": counts["warning"], "info": counts["info"]},
            "issues": issues,
        })

    totals = Counter(issue["severity"] for slide in slide_results for issue in slide["issues"])
    common_title_size = Counter(title_sizes).most_common(1)[0][0] if title_sizes else None
    return {
        "presentation": presentation["name"],
        "preset": preset["id"],
        "read_only": True,
        "summary": {
            "slides": len(slide_results),
            "slides_with_issues": sum(bool(slide["issues"]) for slide in slide_results),
            "errors": totals["error"],
            "warnings": totals["warning"],
            "info": totals["info"],
            "observed_common_title_size_pt": common_title_size,
        },
        "slides": slide_results,
    }

