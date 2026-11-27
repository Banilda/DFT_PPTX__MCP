from __future__ import annotations

import html
import json
from pathlib import Path

from .models import PresentationData


def write_json(data: PresentationData, destination: Path) -> None:
    destination.parent.mkdir(parents=True, exist_ok=True)
    destination.write_text(data.model_dump_json(indent=2), encoding="utf-8")


def write_html(data: PresentationData, destination: Path) -> None:
    destination.parent.mkdir(parents=True, exist_ok=True)
    blocks = []
    for slide in data.slides:
        preview = html.escape(slide.preview or "")
        image = f'<img src="{preview}" alt="Slide {slide.number}">' if preview else "<p>Preview unavailable</p>"
        structure = json.dumps(slide.model_dump(), ensure_ascii=False, indent=2)
        blocks.append(
            f'<section><div class="preview"><h2>Slide {slide.number}</h2>{image}</div>'
            f'<details open><summary>Structure and parameters</summary><pre>{html.escape(structure)}</pre></details></section>'
        )
    limitations = "".join(f"<li>{html.escape(item)}</li>" for item in data.limitations)
    source = html.escape(data.source_file)
    document = f"""<!doctype html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width">
<title>PowerPoint analysis — {source}</title>
<style>
body{{font:14px/1.45 system-ui,sans-serif;margin:24px;color:#202124;background:#f6f7f9}}
header,section{{background:white;border:1px solid #ddd;border-radius:10px;padding:18px;margin-bottom:18px}}
section{{display:grid;grid-template-columns:minmax(320px,45%) 1fr;gap:20px}} img{{max-width:100%;box-shadow:0 2px 12px #0002}}
pre{{white-space:pre-wrap;overflow-wrap:anywhere;font-size:12px}} summary{{cursor:pointer;font-weight:600}}
@media(max-width:900px){{section{{grid-template-columns:1fr}}}}
</style></head><body><header><h1>PowerPoint analysis</h1><p>{source}</p>
<p>{data.width.points:g} × {data.height.points:g} pt · {data.slide_count} slides</p>
<h2>Known limitations</h2><ul>{limitations}</ul></header>{''.join(blocks)}</body></html>"""
    destination.write_text(document, encoding="utf-8")
