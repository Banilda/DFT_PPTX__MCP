from __future__ import annotations

from pathlib import Path

from .analyzer import analyze_presentation
from .models import PresentationData
from .powerpoint import PowerPointUnavailable, export_previews, resolve_effective_properties
from .report import write_html, write_json
from .util import find_presentations


def analyze_directory(input_dir: Path, output_dir: Path, render: bool = True) -> list[PresentationData]:
    input_dir = input_dir.resolve()
    output_dir = output_dir.resolve()
    results = []
    for source in find_presentations(input_dir):
        relative = source.resolve().relative_to(input_dir)
        stem = relative.with_suffix("")
        target = output_dir / stem
        target.mkdir(parents=True, exist_ok=True)
        data = analyze_presentation(source)
        if render:
            try:
                computed_slides = resolve_effective_properties(source)
                for slide, computed_shapes in zip(data.slides, computed_slides):
                    for shape, computed in zip(slide.shapes, computed_shapes):
                        shape.computed = computed
                previews = export_previews(source, target / "previews")
                for slide, preview in zip(data.slides, previews):
                    slide.preview = preview.relative_to(target).as_posix()
            except PowerPointUnavailable as exc:
                data.limitations.append(f"PowerPoint COM enrichment/PNG rendering failed: {exc}")
        write_json(data, target / "analysis.json")
        write_html(data, target / "report.html")
        results.append(data)
    return results
