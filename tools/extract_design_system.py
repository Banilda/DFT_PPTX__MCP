from __future__ import annotations

import argparse
import json
from collections import Counter, defaultdict
from pathlib import Path
from typing import Any, Iterable


PT_TO_MM = 25.4 / 72.0


def office_rgb_to_hex(value: int | None) -> str | None:
    if value is None or value < 0:
        return None
    red = value & 0xFF
    green = (value >> 8) & 0xFF
    blue = (value >> 16) & 0xFF
    return f"#{red:02X}{green:02X}{blue:02X}"


def rounded(value: float | int | None, digits: int = 2) -> float | None:
    if value is None:
        return None
    return round(float(value), digits)


def frequent(counter: Counter, minimum: int = 2, limit: int = 30) -> list[dict[str, Any]]:
    return [
        {"value": value, "count": count}
        for value, count in counter.most_common(limit)
        if count >= minimum
    ]


def iter_shapes(shapes: Iterable[dict[str, Any]]) -> Iterable[dict[str, Any]]:
    for shape in shapes:
        yield shape
        yield from iter_shapes(shape.get("children") or [])


def extract(report: dict[str, Any]) -> dict[str, Any]:
    colors: Counter[str] = Counter()
    fonts: Counter[str] = Counter()
    font_sizes: Counter[float] = Counter()
    font_styles: Counter[str] = Counter()
    positions_x: Counter[float] = Counter()
    positions_y: Counter[float] = Counter()
    widths: Counter[float] = Counter()
    heights: Counter[float] = Counter()
    margins: dict[str, Counter[float]] = defaultdict(Counter)
    paragraph_spacing: dict[str, Counter[float]] = defaultdict(Counter)
    line_weights: Counter[float] = Counter()
    geometries: Counter[str] = Counter()
    component_signatures: Counter[tuple[Any, ...]] = Counter()
    component_examples: dict[tuple[Any, ...], list[dict[str, Any]]] = defaultdict(list)

    for slide in report["slides"]:
        for shape in iter_shapes(slide["shapes"]):
            geometry = shape["geometry"]
            x = rounded(geometry["left"]["points"] * PT_TO_MM)
            y = rounded(geometry["top"]["points"] * PT_TO_MM)
            width = rounded(geometry["width"]["points"] * PT_TO_MM)
            height = rounded(geometry["height"]["points"] * PT_TO_MM)
            positions_x[x] += 1
            positions_y[y] += 1
            widths[width] += 1
            heights[height] += 1

            computed = shape.get("computed") or {}
            fill = computed.get("fill") or {}
            line = computed.get("line") or {}
            fill_hex = office_rgb_to_hex(fill.get("rgb")) if fill.get("visible") else None
            line_hex = office_rgb_to_hex(line.get("rgb")) if line.get("visible") else None
            if fill_hex:
                colors[fill_hex] += 1
            if line_hex:
                colors[line_hex] += 1
            if line.get("visible") and line.get("weight_pt", 0) > 0:
                line_weights[rounded(line["weight_pt"])] += 1

            preset = shape.get("preset_geometry") or shape.get("type")
            if preset:
                geometries[str(preset)] += 1

            signature = (preset, width, height, fill_hex, line_hex)
            component_signatures[signature] += 1
            if len(component_examples[signature]) < 5:
                component_examples[signature].append(
                    {"slide": slide["number"], "name": shape["name"], "x_mm": x, "y_mm": y}
                )

            text = computed.get("text") or {}
            for side, value in (text.get("margins_pt") or {}).items():
                margins[side][rounded(value * PT_TO_MM)] += 1
            for run in text.get("resolved_runs") or []:
                font = run.get("font") or {}
                name = font.get("name")
                size = rounded(font.get("size_pt"))
                color = office_rgb_to_hex(font.get("rgb"))
                if name:
                    fonts[name] += max(1, len(run.get("text") or ""))
                if size and size > 0:
                    font_sizes[size] += max(1, len(run.get("text") or ""))
                if color:
                    colors[color] += 1
                style = f"{name or '?'} / {size or '?'} pt / " + (
                    "bold" if font.get("bold") else "regular"
                )
                font_styles[style] += max(1, len(run.get("text") or ""))
            for paragraph in text.get("resolved_paragraphs") or []:
                paragraph_spacing["before_pt"][rounded(paragraph.get("space_before_pt"))] += 1
                paragraph_spacing["after_pt"][rounded(paragraph.get("space_after_pt"))] += 1
                paragraph_spacing["line_multiple"][rounded(paragraph.get("space_within"))] += 1

    components = []
    for signature, count in component_signatures.most_common():
        if count < 2:
            continue
        preset, width, height, fill_hex, line_hex = signature
        components.append(
            {
                "geometry": preset,
                "width_mm": width,
                "height_mm": height,
                "fill": fill_hex,
                "line": line_hex,
                "count": count,
                "examples": component_examples[signature],
            }
        )

    return {
        "source_file": report["source_file"],
        "canvas": {
            "width_mm": rounded(report["width"]["emu"] / 36000),
            "height_mm": rounded(report["height"]["emu"] / 36000),
            "aspect_ratio": "16:9"
            if report["width"]["emu"] / report["height"]["emu"] > 1.7
            else "other",
        },
        "slides": report["slide_count"],
        "tokens": {
            "colors": frequent(colors, 2, 40),
            "font_families_by_character_count": frequent(fonts, 1, 20),
            "font_sizes_pt_by_character_count": frequent(font_sizes, 1, 30),
            "font_styles_by_character_count": frequent(font_styles, 1, 30),
            "x_positions_mm": frequent(positions_x, 2, 30),
            "y_positions_mm": frequent(positions_y, 2, 30),
            "widths_mm": frequent(widths, 2, 30),
            "heights_mm": frequent(heights, 2, 30),
            "text_margins_mm": {key: frequent(value, 2, 20) for key, value in margins.items()},
            "paragraph_spacing": {
                key: frequent(value, 2, 20) for key, value in paragraph_spacing.items()
            },
            "line_weights_pt": frequent(line_weights, 2, 20),
            "shape_geometries": frequent(geometries, 2, 30),
        },
        "repeated_components": components[:80],
    }


def markdown(spec: dict[str, Any]) -> str:
    tokens = spec["tokens"]

    def values(key: str, limit: int = 12) -> str:
        return ", ".join(
            f"`{item['value']}` ({item['count']}×)" for item in tokens[key][:limit]
        )

    lines = [
        "# Измеренная дизайн-система шаблона «Платёжный ландшафт»",
        "",
        "> Черновая машинная спецификация. Частоты показывают повторяемость значений;",
        "> семантические правила и названия компонентов уточняются после визуальной сверки.",
        "",
        "## Холст",
        "",
        f"- Размер: {spec['canvas']['width_mm']} × {spec['canvas']['height_mm']} мм.",
        f"- Соотношение сторон: {spec['canvas']['aspect_ratio']}.",
        f"- Проанализировано слайдов: {spec['slides']}.",
        "",
        "## Частотные токены",
        "",
        f"- Цвета: {values('colors', 20)}.",
        f"- Семейства шрифтов: {values('font_families_by_character_count')}.",
        f"- Размеры шрифтов: {values('font_sizes_pt_by_character_count', 20)}.",
        f"- Координаты X: {values('x_positions_mm', 20)}.",
        f"- Координаты Y: {values('y_positions_mm', 20)}.",
        f"- Ширины: {values('widths_mm', 20)}.",
        f"- Высоты: {values('heights_mm', 20)}.",
        f"- Толщины линий: {values('line_weights_pt')}.",
        f"- Геометрии: {values('shape_geometries', 20)}.",
        "",
        "## Повторяемые компоненты",
        "",
        "| Геометрия | Размер, мм | Заливка | Линия | Повторы | Примеры |",
        "|---|---:|---|---|---:|---|",
    ]
    for item in spec["repeated_components"][:40]:
        examples = ", ".join(
            f"слайд {example['slide']}: {example['name']}" for example in item["examples"][:3]
        )
        lines.append(
            f"| {item['geometry']} | {item['width_mm']} × {item['height_mm']} | "
            f"{item['fill'] or '—'} | {item['line'] or '—'} | {item['count']} | {examples} |"
        )
    lines.append("")
    return "\n".join(lines)


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("analysis_json", type=Path)
    parser.add_argument("output_dir", type=Path)
    args = parser.parse_args()

    report = json.loads(args.analysis_json.read_text(encoding="utf-8"))
    spec = extract(report)
    args.output_dir.mkdir(parents=True, exist_ok=True)
    (args.output_dir / "design-system.json").write_text(
        json.dumps(spec, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    (args.output_dir / "DESIGN-SYSTEM.md").write_text(markdown(spec), encoding="utf-8")


if __name__ == "__main__":
    main()
