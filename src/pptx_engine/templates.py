from __future__ import annotations

import json
import re
from pathlib import Path

from pptx import Presentation

from .models import TemplateEntry, TemplateRegistry, TemplateRole
from .powerpoint import copy_slide_to_presentation
from .util import sha256_file


def _safe_id(value: str) -> str:
    result = re.sub(r"[^a-zA-Z0-9_-]+", "-", value.strip()).strip("-")
    if not result:
        raise ValueError("Template id must contain at least one letter or digit.")
    return result


def load_registry(path: Path) -> TemplateRegistry:
    if not path.exists():
        return TemplateRegistry()
    return TemplateRegistry.model_validate_json(path.read_text(encoding="utf-8"))


def save_registry(registry: TemplateRegistry, path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(registry.model_dump_json(indent=2), encoding="utf-8")


def parse_roles(values: list[str]) -> list[TemplateRole]:
    roles = []
    for value in values:
        try:
            shape_name, role = value.split("=", 1)
        except ValueError as exc:
            raise ValueError(f"Invalid role {value!r}; use SHAPE_NAME=role.") from exc
        roles.append(TemplateRole(shape_name=shape_name, role=role))
    return roles


def _shape_names(shapes) -> set[str]:
    names: set[str] = set()
    for shape in shapes:
        names.add(shape.name)
        if hasattr(shape, "shapes"):
            names.update(_shape_names(shape.shapes))
    return names


def set_template_roles(template_id: str, roles: list[TemplateRole], registry_path: Path) -> TemplateEntry:
    registry = load_registry(registry_path)
    entry = next((item for item in registry.templates if item.id == template_id), None)
    if entry is None:
        raise ValueError(f"Unknown template id: {template_id}")
    prs = Presentation(entry.template_file)
    if len(prs.slides) != 1:
        raise ValueError(f"Template {template_id!r} must contain exactly one slide.")
    names = _shape_names(prs.slides[0].shapes)
    missing = sorted({role.shape_name for role in roles} - names)
    if missing:
        raise ValueError(f"Unknown shape names in template {template_id!r}: {', '.join(missing)}")
    entry.roles = roles
    save_registry(registry, registry_path)
    return entry


def select_template(
    source: Path, slide_number: int, template_id: str, templates_dir: Path,
    registry_path: Path, roles: list[TemplateRole], max_templates: int = 3,
) -> TemplateEntry:
    source = source.resolve()
    template_id = _safe_id(template_id)
    prs = Presentation(str(source))
    if slide_number < 1 or slide_number > len(prs.slides):
        raise ValueError(f"Slide {slide_number} does not exist.")
    names = _shape_names(prs.slides[slide_number - 1].shapes)
    missing = sorted({role.shape_name for role in roles} - names)
    if missing:
        raise ValueError(f"Unknown shape names on slide {slide_number}: {', '.join(missing)}")
    registry = load_registry(registry_path)
    existing = next((t for t in registry.templates if t.id == template_id), None)
    if existing is None and len(registry.templates) >= max_templates:
        raise ValueError(f"The registry already contains the maximum of {max_templates} templates.")
    destination = (templates_dir / f"{template_id}.pptx").resolve()
    copy_slide_to_presentation(source, slide_number, destination)
    entry = TemplateEntry(
        id=template_id, source_file=str(source), source_sha256=sha256_file(source),
        slide_number=slide_number, template_file=str(destination), roles=roles,
    )
    registry.templates = [t for t in registry.templates if t.id != template_id] + [entry]
    save_registry(registry, registry_path)
    return entry
