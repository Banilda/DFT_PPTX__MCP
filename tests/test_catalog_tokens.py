from __future__ import annotations

import json

from pptx_engine.design_system import write_design_system_catalog


def test_catalog_uses_canonical_typography_and_abstract_previews(tmp_path):
    page = write_design_system_catalog(tmp_path)
    html = page.read_text(encoding="utf-8")
    data = json.loads((tmp_path / "design-system.json").read_text(encoding="utf-8"))

    assert "Эталонные рендеры" not in html
    assert data["tokens"]["typography"]["allowed_text_sizes_pt"] == [10, 12, 14, 18, 24, 28]
    assert data["tokens"]["typography"]["slide_title"]["heading_only"] is True
    assert data["tokens"]["table"]["default_variant"] == "neutral"
    assert set(data["tokens"]["table"]["variants"]) == {"neutral", "accent", "zebra"}
    assert data["tokens"]["chart"]["variants"]["stacked_100"]["object"] == "native PowerPoint 100% stacked bar chart"
    assert "neutral · default" in html
    assert "table-demo accent" in html
    assert "table-demo zebra" in html
    assert {item["id"] for item in data["data_components"]} == {
        "line-chart",
        "pie-chart",
        "horizontal-bar",
        "table-system",
        "icon-system",
    }

