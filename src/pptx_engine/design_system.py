from __future__ import annotations

import html
import json
from pathlib import Path
from typing import Any, Literal

from pydantic import BaseModel, ConfigDict, Field, model_validator

from .component_registry import DEFINITIONS


class StrictModel(BaseModel):
    model_config = ConfigDict(extra="forbid")


class GridToken(StrictModel):
    columns: int = 12
    margin_columns: int = 0
    gap_units: int = 1


class CompositionSlot(StrictModel):
    id: str
    span: int = Field(ge=1, le=12)
    width: Literal["hug", "fill", "fixed"] = "fill"
    height: Literal["hug", "fill", "fixed"] = "hug"
    fixed_width_pt: float | None = Field(default=None, gt=0)
    compatible_components: list[str] = Field(default_factory=list)

    @model_validator(mode="after")
    def fixed_width_matches_behavior(self):
        if self.width == "fixed" and self.fixed_width_pt is None:
            raise ValueError("A fixed-width slot requires fixed_width_pt")
        if self.width != "fixed" and self.fixed_width_pt is not None:
            raise ValueError("fixed_width_pt is allowed only for fixed-width slots")
        return self


class CompositionRow(StrictModel):
    slots: list[CompositionSlot] = Field(min_length=1, max_length=12)
    equal_height: bool = False

    @model_validator(mode="after")
    def capacity(self):
        if sum(slot.span for slot in self.slots) > 12:
            raise ValueError("A composition row cannot exceed 12 grid columns")
        return self


class CompositionPreset(StrictModel):
    id: str
    name: str
    purpose: str
    rows: list[CompositionRow] = Field(min_length=1, max_length=4)
    adaptive_rule: str

    @property
    def href(self) -> str:
        return f"#composition-{self.id}"


def _slot(
    slot_id: str,
    span: int,
    components: list[str] | None = None,
    *,
    width: str = "fill",
    height: str = "hug",
    fixed_width_pt: float | None = None,
) -> CompositionSlot:
    return CompositionSlot(
        id=slot_id,
        span=span,
        compatible_components=components or [],
        width=width,
        height=height,
        fixed_width_pt=fixed_width_pt,
    )


COMPOSITIONS = [
    CompositionPreset(
        id="media-two-fill",
        name="Фиксированное медиа + две колонки",
        purpose="Узкое изображение фиксированной ширины и два равных текстовых блока",
        rows=[CompositionRow(slots=[
            _slot("media", 4, ["image"], width="fixed", height="fill", fixed_width_pt=220),
            _slot("detail-1", 4, height="fill"),
            _slot("detail-2", 4, height="fill"),
        ], equal_height=True)],
        adaptive_rule="Media stays 220 pt; remaining width is shared equally by the two fill slots",
    ),
    CompositionPreset(id="two-columns", name="Две колонки", purpose="Два равноправных смысловых блока", rows=[CompositionRow(slots=[_slot("left", 6), _slot("right", 6)], equal_height=True)], adaptive_rule="2 items → 6+6; one item → 12"),
    CompositionPreset(id="three-columns", name="Три колонки", purpose="Три параллельных категории или карточки", rows=[CompositionRow(slots=[_slot("item-1", 4), _slot("item-2", 4), _slot("item-3", 4)], equal_height=True)], adaptive_rule="3 items → 4+4+4; 4 items → use four-columns"),
    CompositionPreset(id="four-columns", name="Четыре колонки", purpose="Четыре коротких параллельных блока", rows=[CompositionRow(slots=[_slot(f"item-{i}", 3) for i in range(1, 5)], equal_height=True)], adaptive_rule="4 items → 3+3+3+3; longer copy → 2×2 bento"),
    CompositionPreset(id="horizontal-three", name="Три горизонтальных блока", purpose="Последовательность или три развёрнутых тезиса", rows=[CompositionRow(slots=[_slot(f"item-{i}", 12)]) for i in range(1, 4)], adaptive_rule="Rows hug content; overflow continues on the next slide"),
    CompositionPreset(id="horizontal-four", name="Четыре горизонтальных блока", purpose="Четыре коротких этапа или статуса", rows=[CompositionRow(slots=[_slot(f"item-{i}", 12)]) for i in range(1, 5)], adaptive_rule="Rows hug content; if total height exceeds frame, split 2+2"),
    CompositionPreset(id="comparison", name="Сравнение двух", purpose="Сопоставление двух альтернатив по одинаковым критериям", rows=[CompositionRow(slots=[_slot("option-a", 6, ["comparison", "list"]), _slot("option-b", 6, ["comparison", "list"])], equal_height=True)], adaptive_rule="Always equal width and height; shared conclusion spans 12 below when needed"),
    CompositionPreset(id="pros-cons", name="Плюсы и минусы", purpose="Аргументы за и против", rows=[CompositionRow(slots=[_slot("pros", 6, ["list"]), _slot("cons", 6, ["list"])], equal_height=True)], adaptive_rule="Balance visual weight, not item count; continue excess arguments"),
    CompositionPreset(id="bento", name="Bento", purpose="Один главный и несколько поддерживающих блоков", rows=[CompositionRow(slots=[_slot("hero", 8, height="fill"), _slot("support-1", 4)]), CompositionRow(slots=[_slot("hero-continuation", 8, height="fill"), _slot("support-2", 4)])], adaptive_rule="Hero owns 8 columns; support cards hug content; merge hero rows visually"),
    CompositionPreset(id="hero-exhibit", name="Главный вывод + доказательство", purpose="Answer-first заголовок, exhibit и управленческий вывод", rows=[CompositionRow(slots=[_slot("exhibit", 8, ["chart", "table", "image"], height="fill"), _slot("implication", 4, ["thesis", "callout"], height="fill")], equal_height=True)], adaptive_rule="Exhibit fills available height; implication hugs text inside the filled column"),
    CompositionPreset(id="kpi-grid", name="Сетка KPI", purpose="2–4 ключевых показателя", rows=[CompositionRow(slots=[_slot(f"kpi-{i}", 3, ["kpi"]) for i in range(1, 5)], equal_height=True)], adaptive_rule="2 → 6 columns each; 3 → 4 each; 4 → 3 each; more → next row or slide"),
    CompositionPreset(
        id="status-bento",
        name="KPI-бенто со статусами",
        purpose="Доминирующий KPI слева и три компактных статуса справа",
        rows=[
            CompositionRow(slots=[_slot("hero", 7, ["kpi"], height="fill"), _slot("status-1", 5, ["status"], height="fill")]),
            CompositionRow(slots=[_slot("hero-continuation-1", 7, ["kpi"], height="fill"), _slot("status-2", 5, ["status"], height="fill")]),
            CompositionRow(slots=[_slot("hero-continuation-2", 7, ["kpi"], height="fill"), _slot("status-3", 5, ["status"], height="fill")]),
        ],
        adaptive_rule="Hero spans all three rows; right-side status cards share equal width and height; 1–2 statuses expand, 4+ continue on another slide",
    ),
]


def list_composition_presets() -> list[dict[str, Any]]:
    return [{"id": item.id, "name": item.name, "purpose": item.purpose, "href": item.href} for item in COMPOSITIONS]


def get_composition_preset(preset_id: str) -> dict[str, Any]:
    normalized = preset_id.strip().casefold()
    for item in COMPOSITIONS:
        if item.id == normalized:
            return {**item.model_dump(mode="json"), "href": item.href}
    raise ValueError(f"Unknown composition preset {preset_id!r}.")


def resolve_equal_columns(item_count: int, total_columns: int = 12) -> list[int]:
    if not 1 <= item_count <= total_columns:
        raise ValueError(f"item_count must be between 1 and {total_columns}.")
    base, remainder = divmod(total_columns, item_count)
    return [base + (1 if index < remainder else 0) for index in range(item_count)]


def resolve_grid_row(
    spans: list[int],
    *,
    frame_left: float,
    frame_width: float,
    gap: float,
) -> list[dict[str, float]]:
    if not spans or any(span <= 0 for span in spans) or sum(spans) > 12:
        raise ValueError("spans must be positive and total no more than 12.")
    column_width = (frame_width - gap * 11) / 12
    cursor = frame_left
    result = []
    for span in spans:
        width = column_width * span + gap * (span - 1)
        result.append({"left": round(cursor, 4), "width": round(width, 4), "span": span})
        cursor += width + gap
    return result


def _composition_preview(item: CompositionPreset) -> str:
    rows = []
    for row in item.rows:
        slots = "".join(
            f'<div class="slot" style="grid-column:span {slot.span}"><b>{html.escape(slot.id)}</b><small>{slot.width} × {slot.height}</small></div>'
            for slot in row.slots
        )
        rows.append(f'<div class="composition-row">{slots}</div>')
    return "".join(rows)


def write_design_system_catalog(output_dir: Path) -> Path:
    from .catalog_page import write_catalog

    return write_catalog(output_dir, DEFINITIONS, COMPOSITIONS, GridToken().model_dump())

    # Legacy v1 generator retained below for compatibility with older snapshots.
    output_dir.mkdir(parents=True, exist_ok=True)
    data = {
        "version": 1,
        "grid": GridToken().model_dump(),
        "components": [{**item.model_dump(mode="json"), "href": f"#component-{item.id}"} for item in DEFINITIONS],
        "compositions": [{**item.model_dump(mode="json"), "href": item.href} for item in COMPOSITIONS],
    }
    (output_dir / "design-system.json").write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    component_cards = "".join(
        f'<article id="component-{item.id}"><a class="anchor" href="#component-{item.id}">#</a><h3>{html.escape(item.id)}</h3>'
        f'<p>{html.escape(item.purpose)}</p><code>{item.layout.width} × {item.layout.height}; {item.layout.min_columns}–{item.layout.max_columns} columns</code>'
        f'<p><b>Overflow:</b> {html.escape(item.overflow.action)}</p></article>'
        for item in DEFINITIONS
    )
    composition_cards = "".join(
        f'<article class="wide" id="composition-{item.id}"><a class="anchor" href="{item.href}">#</a><h3>{html.escape(item.name)}</h3>'
        f'<p>{html.escape(item.purpose)}</p><div class="preview">{_composition_preview(item)}</div>'
        f'<p><b>Adaptive:</b> {html.escape(item.adaptive_rule)}</p><code>{item.href}</code></article>'
        for item in COMPOSITIONS
    )
    page = f'''<!doctype html><html lang="ru"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width">
<title>CB DFT Design System</title><style>
:root{{--accent:#0088bb;--surface:#f1f3f4;--text:#20262c}}*{{box-sizing:border-box}}body{{margin:0;font:15px/1.45 system-ui;color:var(--text);background:#fff}}
header{{padding:36px;background:var(--accent);color:#fff}}main{{padding:28px;max-width:1440px;margin:auto}}section{{margin:36px 0}}.grid{{display:grid;grid-template-columns:repeat(auto-fill,minmax(280px,1fr));gap:16px}}
article{{position:relative;border:1px solid #d9d9d9;padding:18px;background:#fff}}article.wide{{grid-column:span 2}}.anchor{{position:absolute;right:12px;top:8px;color:var(--accent);text-decoration:none}}
.preview{{padding:12px;background:var(--surface);display:grid;gap:8px}}.composition-row{{display:grid;grid-template-columns:repeat(12,1fr);gap:6px}}.slot{{min-height:58px;padding:10px;background:#fff;border:1px solid #b8dce8;display:flex;flex-direction:column}}small,code{{color:#68737c}}
@media(max-width:760px){{article.wide{{grid-column:span 1}}}}</style></head><body><header><h1>CB DFT Design System</h1><p>Компоненты и композиции с Auto Layout: hug · fill · fixed</p></header>
<main><section><h2>Композиционные пресеты</h2><div class="grid">{composition_cards}</div></section><section><h2>Компоненты</h2><div class="grid">{component_cards}</div></section></main></body></html>'''
    destination = output_dir / "index.html"
    destination.write_text(page, encoding="utf-8")
    return destination

