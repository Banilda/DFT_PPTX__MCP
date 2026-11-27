from __future__ import annotations

import html
import json
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE


GUIDELINE_ICON_SLIDES = (35, 36, 37, 38)
ATLAS_FILES = {
    35: "infrastructure-transport-consumer-security.png",
    36: "economy-media-telecom-actions.png",
    37: "resources-energy-construction-science.png",
    38: "people-other.png",
}


def guideline_path() -> Path:
    return Path(__file__).resolve().parents[2] / "input" / "Гайдлайны ДФТ презентация.pptx"


def _category(slide: int, left_pt: float, top_pt: float) -> str:
    x, y = left_pt / 72.0, top_pt / 72.0
    if slide == 35:
        if x < 4.5:
            return "безопасность" if y >= 4.95 else "инфраструктура"
        if x < 8.8:
            return "аэропорт" if y >= 5.99 else "транспорт"
        if y < 2.92:
            return "потребительские товары"
        return "время" if y < 4.97 else "навигация"
    if slide == 36:
        if x < 4.5:
            return "экономика"
        if x < 8.8:
            return "медиа"
        return "телеком" if y < 3.44 else "действия"
    if slide == 37:
        if x < 4.5:
            return "ресурсы" if y < 4.45 else "энергетика"
        if x < 8.8:
            if y < 2.9:
                return "строительство"
            return "производство" if y < 4.45 else "наука"
        return "окружающий мир" if y < 3.41 else "сельское хозяйство"
    return "прочее" if x < 4.6 else "люди"


def list_icon_library() -> list[dict[str, Any]]:
    """Return every approved guideline icon with a stable addressable ID."""
    deck = Presentation(guideline_path())
    icons: list[dict[str, Any]] = []
    for slide_number in GUIDELINE_ICON_SLIDES:
        slide = deck.slides[slide_number - 1]
        groups = []
        for shape in slide.shapes:
            if shape.shape_type != MSO_SHAPE_TYPE.GROUP:
                continue
            width_pt, height_pt = shape.width / 12700.0, shape.height / 12700.0
            if not (20 <= width_pt <= 40 and 20 <= height_pt <= 40):
                continue
            groups.append(shape)
        groups.sort(key=lambda shape: (shape.top, shape.left))
        for ordinal, shape in enumerate(groups, 1):
            left_pt, top_pt = shape.left / 12700.0, shape.top / 12700.0
            icon_id = f"icon-cb-{slide_number}-{ordinal:03d}"
            category = _category(slide_number, left_pt, top_pt)
            icons.append(
                {
                    "id": icon_id,
                    "href": f"icons.html#{icon_id}",
                    "slide": slide_number,
                    "shape_name": shape.name,
                    "shape_id": shape.shape_id,
                    "ordinal": ordinal,
                    "category": category,
                    "keywords": [category, "цб", "дфт", "иконка", "пиктограмма"],
                    "geometry_pt": {
                        "left": round(left_pt, 2),
                        "top": round(top_pt, 2),
                        "width": round(shape.width / 12700.0, 2),
                        "height": round(shape.height / 12700.0, 2),
                    },
                    "atlas": f"assets/icon-library/{ATLAS_FILES[slide_number]}",
                }
            )
    return icons


def search_icon_library(query: str = "", category: str | None = None, limit: int = 50) -> dict[str, Any]:
    """Search approved icons by category, ID, shape name, or keywords."""
    normalized = query.strip().casefold()
    normalized_category = category.strip().casefold() if category else None
    matches = []
    for item in list_icon_library():
        haystack = " ".join(
            [item["id"], item["shape_name"], item["category"], *item["keywords"]]
        ).casefold()
        if normalized and normalized not in haystack:
            continue
        if normalized_category and item["category"].casefold() != normalized_category:
            continue
        matches.append(item)
    return {"query": query, "category": category, "total": len(matches), "items": matches[: max(1, min(limit, 200))]}


def get_icon(icon_id: str) -> dict[str, Any]:
    normalized = icon_id.strip().lstrip("#").casefold()
    for item in list_icon_library():
        if item["id"].casefold() == normalized:
            return item
    raise ValueError(f"Unknown guideline icon {icon_id!r}.")


def insert_guideline_icon(
    icon_id: str,
    slide_number: int,
    left: float,
    top: float,
    size: float,
    checkpoint_file: str | Path,
) -> dict[str, Any]:
    """Copy an approved editable icon group from the guideline into the active deck."""
    from .live_powerpoint import (
        _active_presentation,
        _active_slide,
        _checkpoint_presentation,
        _shape_summary,
        active_powerpoint_app,
    )

    if size <= 0:
        raise ValueError("Icon size must be positive.")
    item = get_icon(icon_id)
    with active_powerpoint_app() as app:
        target_deck = _active_presentation(app)
        target_slide = _active_slide(target_deck, slide_number)
        checkpoint = _checkpoint_presentation(target_deck, Path(checkpoint_file))
        source_deck = app.Presentations.Open(str(guideline_path()), True, False, False)
        try:
            source_shape = source_deck.Slides.Item(item["slide"]).Shapes.Item(item["shape_name"])
            source_shape.Copy()
            pasted = target_slide.Shapes.Paste()
            shape = pasted.Item(1)
            original_width, original_height = float(shape.Width), float(shape.Height)
            scale = size / max(original_width, original_height)
            shape.LockAspectRatio = -1
            shape.Width = original_width * scale
            shape.Height = original_height * scale
            shape.Left = left
            shape.Top = top
            shape.Name = f"CB.Icon.{item['id']}"
            return {
                "presentation": str(target_deck.Name),
                "slide_number": slide_number,
                "checkpoint": str(checkpoint),
                "icon": item,
                "shape": _shape_summary(shape),
            }
        finally:
            source_deck.Close()


def write_icon_library(output_dir: Path) -> Path:
    """Build the searchable HTML asset library and its machine-readable manifest."""
    output_dir.mkdir(parents=True, exist_ok=True)
    icons = list_icon_library()
    (output_dir / "icon-library.json").write_text(
        json.dumps({"version": 1, "source": str(guideline_path()), "icons": icons}, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    categories = sorted({item["category"] for item in icons})
    category_options = "".join(f'<option value="{html.escape(value)}">{html.escape(value)}</option>' for value in categories)
    cards = []
    for item in icons:
        geometry = item["geometry_pt"]
        # Atlases are 4 px/pt exports cropped by 120 px left and 150 px top.
        crop_x = geometry["left"] * 4 - 120
        crop_y = geometry["top"] * 4 - 150
        source_size = max(geometry["width"], geometry["height"]) * 4
        scale = 72 / source_size
        bg_width, bg_height = 3600 * scale, 1890 * scale
        bg_x, bg_y = -crop_x * scale, -crop_y * scale
        search = " ".join([item["id"], item["category"], *item["keywords"]])
        cards.append(
            f'<a class="icon-item" id="{item["id"]}" href="#{item["id"]}" '
            f'data-category="{html.escape(item["category"])}" data-search="{html.escape(search.casefold())}">'
            f'<span class="glyph" style="background-image:url(\'{item["atlas"]}\');'
            f'background-size:{bg_width:.1f}px {bg_height:.1f}px;background-position:{bg_x:.1f}px {bg_y:.1f}px"></span>'
            f'<code>#{item["id"]}</code><small>{html.escape(item["category"])}</small></a>'
        )
    page = f'''<!doctype html><html lang="ru"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width">
<title>CB DFT Icon Library</title><style>
@font-face{{font-family:CBStem;src:url('assets/CB_Stem-Light.woff2')}}@font-face{{font-family:CBStem;src:url('assets/CB_Stem-Medium.woff2');font-weight:600}}
:root{{--accent:#007ea6;--surface:#f1f3f4;--text:#20262c;--muted:#68737c}}*{{box-sizing:border-box}}body{{margin:0;font:14px/1.4 CBStem,system-ui;color:var(--text)}}header{{position:sticky;top:0;z-index:2;padding:22px 28px;background:#fff;border-bottom:1px solid #d9dfe2}}h1{{margin:0 0 8px}}header p{{margin:0 0 14px;color:var(--muted)}}.controls{{display:grid;grid-template-columns:minmax(240px,1fr) 240px auto;gap:10px}}input,select,a.back{{height:42px;border:1px solid #bdc8cd;border-radius:8px;padding:0 12px;font:inherit;background:#fff}}a.back{{display:grid;place-items:center;color:var(--accent);text-decoration:none}}main{{padding:24px 28px}}#summary{{color:var(--muted);margin-bottom:14px}}.library{{display:grid;grid-template-columns:repeat(auto-fill,minmax(150px,1fr));gap:10px}}.icon-item{{min-height:150px;padding:12px;border:1px solid #d9dfe2;border-radius:12px;color:var(--text);text-decoration:none;display:flex;flex-direction:column;gap:7px;background:#fff}}.icon-item:hover,.icon-item:target{{border-color:var(--accent);box-shadow:0 0 0 2px #007ea622}}.glyph{{width:76px;height:76px;display:block;margin:auto;background-repeat:no-repeat;border-radius:8px}}code{{font-size:11px;color:var(--accent);overflow-wrap:anywhere}}small{{color:var(--muted)}}.hidden{{display:none}}@media(max-width:650px){{.controls{{grid-template-columns:1fr}}}}
</style></head><body><header><h1>CB DFT Icon Library</h1><p>Найдите иконку и пришлите ссылку или ID. В PowerPoint будет вставлена исходная редактируемая группа фигур из гайдлайна.</p><div class="controls"><input id="search" type="search" placeholder="Поиск: транспорт, экономика, люди…"><select id="category"><option value="">Все категории</option>{category_options}</select><a class="back" href="index.html#icon-library">← Дизайн-система</a></div></header><main><div id="summary"></div><div class="library">{''.join(cards)}</div></main>
<script>const items=[...document.querySelectorAll('.icon-item')],q=document.querySelector('#search'),c=document.querySelector('#category'),s=document.querySelector('#summary');function filter(){{const query=q.value.trim().toLowerCase(),category=c.value;let visible=0;for(const item of items){{const show=(!query||item.dataset.search.includes(query))&&(!category||item.dataset.category===category);item.classList.toggle('hidden',!show);if(show)visible++}}s.textContent=`Показано ${{visible}} из ${{items.length}}`;}}q.addEventListener('input',filter);c.addEventListener('change',filter);filter();</script></body></html>'''
    destination = output_dir / "icons.html"
    destination.write_text(page, encoding="utf-8")
    return destination

