from __future__ import annotations

import json

from pptx_engine.icon_library import get_icon, list_icon_library, search_icon_library, write_icon_library


def test_guideline_icons_have_stable_ids_and_searchable_categories():
    icons = list_icon_library()
    assert len(icons) == 593
    assert icons[0]["id"] == "icon-cb-35-001"
    assert icons[-1]["id"] == "icon-cb-38-113"
    assert get_icon("#icon-cb-35-001")["shape_name"] == icons[0]["shape_name"]
    result = search_icon_library("экономика")
    assert result["total"] > 0
    assert {item["category"] for item in result["items"]} == {"экономика"}


def test_icon_library_page_contains_deep_links_and_manifest(tmp_path):
    page = write_icon_library(tmp_path)
    manifest = json.loads((tmp_path / "icon-library.json").read_text(encoding="utf-8"))
    html = page.read_text(encoding="utf-8")
    assert len(manifest["icons"]) == 593
    assert "type=\"search\"" in html
    assert 'id="icon-cb-35-001"' in html
    assert 'href="#icon-cb-35-001"' in html

