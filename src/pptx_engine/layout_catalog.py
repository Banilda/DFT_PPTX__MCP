from __future__ import annotations

import json
import html
import shutil
from pathlib import Path

from .powerpoint import powerpoint_app
from .util import sha256_file


def write_catalog_html(catalog: dict, output_dir: Path) -> Path:
    cards = []
    for item in catalog["layouts"]:
        preview = Path(item["preview_file"]).relative_to(output_dir).as_posix()
        deck = Path(item["template_file"]).relative_to(output_dir).as_posix()
        cards.append(
            '<article>'
            f'<img src="{html.escape(preview)}" alt="{html.escape(item["id"])}">'
            f'<h2>{html.escape(item["id"])}</h2>'
            f'<p><b>{html.escape(item["category"])}</b> · исходный слайд {item["slide_number"]}</p>'
            f'<p>{html.escape(item["use_when"])}</p>'
            f'<a href="{html.escape(deck)}">Открыть PPTX</a>'
            '</article>'
        )
    document = f"""<!doctype html><html lang="ru"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width"><title>Библиотека композиций</title>
<style>body{{font:14px/1.45 system-ui;margin:24px;background:#f5f6f8;color:#202124}}
h1{{margin-bottom:24px}}main{{display:grid;grid-template-columns:repeat(auto-fill,minmax(360px,1fr));gap:18px}}
article{{background:white;border:1px solid #ddd;border-radius:12px;padding:14px}}
img{{width:100%;box-shadow:0 2px 10px #0002}}h2{{font-size:18px;margin:12px 0 4px}}p{{margin:5px 0}}a{{color:#008fc5}}</style>
</head><body><h1>Библиотека композиций — {catalog['layout_count']} вариантов</h1>
<main>{''.join(cards)}</main></body></html>"""
    destination = output_dir / "catalog.html"
    destination.write_text(document, encoding="utf-8")
    return destination


def build_layout_catalog(source: Path, definitions: list[dict], output_dir: Path) -> dict:
    source = source.resolve()
    output_dir = output_dir.resolve()
    decks_dir = output_dir / "decks"
    previews_dir = output_dir / "previews"
    decks_dir.mkdir(parents=True, exist_ok=True)
    previews_dir.mkdir(parents=True, exist_ok=True)
    items: list[dict] = []
    with powerpoint_app() as app:
        for definition in definitions:
            slide_number = int(definition["slide_number"])
            destination = decks_dir / f"{definition['id']}.pptx"
            preview = previews_dir / f"{definition['id']}.png"
            shutil.copy2(source, destination)
            presentation = app.Presentations.Open(
                str(destination), ReadOnly=False, Untitled=False, WithWindow=False
            )
            try:
                if slide_number < 1 or slide_number > presentation.Slides.Count:
                    raise ValueError(f"Slide {slide_number} does not exist in {source.name}.")
                first_number = int(presentation.PageSetup.FirstSlideNumber)
                for index in range(presentation.Slides.Count, 0, -1):
                    if index != slide_number:
                        presentation.Slides(index).Delete()
                presentation.PageSetup.FirstSlideNumber = first_number + slide_number - 1
                presentation.Save()
                presentation.Slides(1).Export(str(preview), "PNG")
            finally:
                presentation.Close()
            items.append({
                **definition,
                "template_file": str(destination),
                "preview_file": str(preview),
            })
    catalog = {
        "source_file": str(source),
        "source_sha256": sha256_file(source),
        "layout_count": len(items),
        "layouts": items,
    }
    (output_dir / "catalog.json").write_text(
        json.dumps(catalog, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    write_catalog_html(catalog, output_dir)
    return catalog
