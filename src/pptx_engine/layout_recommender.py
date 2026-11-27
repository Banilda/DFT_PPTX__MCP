from __future__ import annotations

from typing import Any


PICTURE_TYPES = {11, 13, 28}
DECORATIVE_TYPES = {1, 9, 17, 20}
TITLE_PLACEHOLDER_TYPES = {1, 3, 5}
FOOTER_PLACEHOLDER_TYPES = {13, 14, 15, 16}


def _has_text(shape: dict[str, Any]) -> bool:
    return bool((shape.get("text") or "").strip())


def _is_footer(shape: dict[str, Any]) -> bool:
    placeholder = shape.get("placeholder") or {}
    return placeholder.get("type") in FOOTER_PLACEHOLDER_TYPES


def _is_title(shape: dict[str, Any]) -> bool:
    placeholder = shape.get("placeholder") or {}
    if placeholder.get("type") in TITLE_PLACEHOLDER_TYPES:
        return True
    name = str(shape.get("name", "")).casefold()
    return any(token in name for token in ("title", "heading", "заголов"))


def recommend_layouts_for_slide(slide: dict[str, Any], layouts: list[dict[str, Any]]) -> list[dict[str, Any]]:
    shapes = [shape for shape in slide.get("shapes", []) if not _is_footer(shape)]
    text_shapes = [shape for shape in shapes if _has_text(shape)]
    title_shapes = [shape for shape in text_shapes if _is_title(shape)]
    tables = [shape for shape in shapes if shape.get("table")]
    charts = [shape for shape in shapes if shape.get("chart")]
    pictures = [shape for shape in shapes if shape.get("type") in PICTURE_TYPES]
    substantive = [
        shape for shape in shapes
        if _has_text(shape) or shape.get("table") or shape.get("chart") or shape.get("type") in PICTURE_TYPES
    ]
    content = [shape for shape in substantive if shape not in title_shapes]
    slide_width = float(slide.get("width", 960.0))
    left = [shape for shape in content if float(shape.get("left", 0)) + float(shape.get("width", 0)) / 2 < slide_width / 2]
    right = [shape for shape in content if shape not in left]
    balanced_columns = bool(left and right)

    scores: dict[str, tuple[float, list[str]]] = {
        "cover": (0.15, []),
        "section_divider": (0.1, []),
        "title_and_content": (0.45, ["универсальная структура заголовок + контент"]),
        "two_columns": (0.15, []),
        "two_columns_inverse": (0.05, []),
        "content_with_caption": (0.1, []),
        "picture_with_caption": (0.1, []),
        "closing": (0.05, []),
        "inverse": (0.05, []),
        "blank": (0.05, []),
    }

    def add(purpose: str, value: float, reason: str) -> None:
        score, reasons = scores[purpose]
        scores[purpose] = (score + value, reasons + [reason])

    current_layout = str(slide.get("current_layout") or "").strip().casefold()
    for layout in layouts:
        if str(layout["name"]).strip().casefold() == current_layout:
            add(layout["purpose"], 0.9, "текущий лейаут уже является каноническим CB DFT")
            break

    if not substantive:
        add("blank", 0.9, "на слайде нет содержательных объектов")
    if slide.get("number") == 1 and len(content) <= 2 and not tables and not charts:
        add("cover", 0.75, "первый слайд с небольшим количеством контента")
    if len(text_shapes) <= 3 and len(content) <= 2 and not tables and not charts and not pictures:
        add("section_divider", 0.45, "мало текста и нет визуализаций")
    if any(
        _has_text(shape)
        and str(shape.get("text", "")).strip().isdigit()
        and float((shape.get("font") or {}).get("size_pt") or 0) >= 72
        for shape in shapes
    ):
        add("section_divider", 0.8, "обнаружен крупный номер раздела")
    if tables or charts:
        add("title_and_content", 0.5, "таблица или диаграмма требует широкую контентную область")
    if balanced_columns:
        add("two_columns", 0.65, "содержательные объекты уже распределены по двум половинам")
    if len(left) == 1 and len(right) == 1:
        add("two_columns", 0.15, "по одному основному объекту в каждой колонке")
    if pictures and text_shapes:
        add("picture_with_caption", 0.95, "есть изображение и текстовое сопровождение")
    if not pictures and len(text_shapes) >= 2 and balanced_columns:
        add("content_with_caption", 0.45, "текст и контент разделены по горизонтали")
    if title_shapes:
        add("title_and_content", 0.15, "обнаружен объект заголовка")
    if len(substantive) > 6:
        add("blank", 0.25, "сложная композиция лучше сохраняется на пустом лейауте")

    by_purpose = {layout["purpose"]: layout for layout in layouts}
    ranked = sorted(
        ((purpose, score, reasons) for purpose, (score, reasons) in scores.items() if purpose in by_purpose),
        key=lambda item: item[1],
        reverse=True,
    )[:3]
    total = sum(item[1] for item in ranked) or 1.0
    return [
        {
            "layout_index": by_purpose[purpose]["index"],
            "layout_name": by_purpose[purpose]["name"],
            "purpose": purpose,
            "confidence": round(score / total, 3),
            "reasons": reasons or ["запасной вариант"],
        }
        for purpose, score, reasons in ranked
    ]

