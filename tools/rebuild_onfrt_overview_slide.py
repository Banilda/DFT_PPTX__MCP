from __future__ import annotations

import json
from pathlib import Path

from pptx_engine.composition_renderer import render_composition
from pptx_engine.live_powerpoint import active_powerpoint_app, start_slide_rebuild


def build_request(image_path: Path) -> dict:
    return {
        "composition": "media-two-fill",
        "title": "Основные направления развития финансовых технологий на 2025–2027 годы",
        "bindings": [
            {
                "slot": "media",
                "component": "image",
                "data": {
                    "path": str(image_path),
                    "alt": "Обложка Основных направлений развития финансовых технологий",
                    "fit": "contain",
                    "aspect_ratio": "portrait",
                },
            },
            {
                "slot": "detail-1",
                "component": "list",
                "data": {
                    "title": "Ключевые этапы",
                    "items": [
                        "Преемственность с направлениями цифровизации финансового рынка на 2022–2024 годы",
                        "Утверждены Советом директоров и опубликованы в октябре 2024 года",
                        "Обновлённая дорожная карта утверждена в декабре 2025 года",
                    ],
                    "numbered": False,
                },
            },
            {
                "slot": "detail-2",
                "component": "thesis",
                "data": {
                    "title": "Решение от 26.12.2025",
                    "body": "IV кв. 2026 — I кв. 2027\n\nОНРФТ на следующие периоды не формировать. С 2027 года исключить ОНРФТ из перечня основных направлений развития.",
                },
            },
        ],
    }


def main() -> None:
    image_path = Path("output/work/onfrt-cover-slide3.png").resolve()
    image_path.parent.mkdir(parents=True, exist_ok=True)
    with active_powerpoint_app() as app:
        source = app.ActivePresentation.Slides.Item(3)
        source.Shapes.Item("Picture 24").Export(str(image_path), 2)

    started = start_slide_rebuild(
        source_slide_number=3,
        design_index=1,
        layout_index=3,
        checkpoint_file=Path("output/checkpoints/onfrt-before-slide3-draft-20261127.pptx"),
    )
    request = build_request(image_path)
    rendered = render_composition(
        slide_number=started["draft_slide_number"],
        request=request,
        checkpoint_file=Path("output/checkpoints/onfrt-before-slide3-composition-20261127.pptx"),
    )
    with active_powerpoint_app() as app:
        app.ActiveWindow.View.GotoSlide(started["draft_slide_number"])
        app.ActivePresentation.Save()
    print(json.dumps({"started": started, "rendered": rendered}, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
