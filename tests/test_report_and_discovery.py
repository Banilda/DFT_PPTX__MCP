from __future__ import annotations

from pathlib import Path

from pptx_engine.analyzer import analyze_presentation
from pptx_engine.report import write_html, write_json
from pptx_engine.util import find_presentations


def test_discovery_is_recursive_and_case_insensitive(sample_pptx: Path, tmp_path: Path) -> None:
    nested = tmp_path / "nested"
    nested.mkdir()
    upper = nested / "COPY.PPTX"
    upper.write_bytes(sample_pptx.read_bytes())
    assert upper in find_presentations(tmp_path)


def test_writes_json_and_html(sample_pptx: Path, tmp_path: Path) -> None:
    data = analyze_presentation(sample_pptx)
    data.slides[0].preview = "previews/slide-001.png"
    json_path, html_path = tmp_path / "analysis.json", tmp_path / "report.html"
    write_json(data, json_path)
    write_html(data, html_path)
    assert '"source_file"' in json_path.read_text(encoding="utf-8")
    report = html_path.read_text(encoding="utf-8")
    assert "previews/slide-001.png" in report
    assert "Editable body" in report
