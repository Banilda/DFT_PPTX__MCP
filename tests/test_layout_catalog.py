from pathlib import Path

from pptx_engine.layout_catalog import build_layout_catalog


def test_layout_catalog_function_is_importable() -> None:
    assert callable(build_layout_catalog)
