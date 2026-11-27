from __future__ import annotations

from typing import Any, Literal

from pydantic import BaseModel, ConfigDict, Field


class StrictModel(BaseModel):
    model_config = ConfigDict(extra="forbid")


class Length(StrictModel):
    emu: int
    points: float


class Geometry(StrictModel):
    left: Length
    top: Length
    width: Length
    height: Length
    rotation: float | None = None


class PropertyValue(StrictModel):
    value: Any = None
    source: Literal["explicit", "theme", "layout", "master", "computed", "unknown"] = "unknown"
    raw: Any = None
    note: str | None = None


class Paint(StrictModel):
    kind: PropertyValue
    color: PropertyValue
    transparency: PropertyValue
    raw_xml: str | None = None


class FontStyle(StrictModel):
    name: PropertyValue
    size_pt: PropertyValue
    bold: PropertyValue
    italic: PropertyValue
    underline: PropertyValue
    color: PropertyValue
    language: PropertyValue


class TextRun(StrictModel):
    text: str
    font: FontStyle
    start: int
    end: int
    raw_xml: str | None = None


class Paragraph(StrictModel):
    text: str
    level: int | None = None
    alignment: PropertyValue
    line_spacing: PropertyValue
    space_before: PropertyValue
    space_after: PropertyValue
    bullet: PropertyValue
    runs: list[TextRun] = Field(default_factory=list)
    raw_properties_xml: str | None = None


class TextFrameData(StrictModel):
    text: str
    margins: dict[str, PropertyValue]
    vertical_anchor: PropertyValue
    auto_size: PropertyValue
    word_wrap: PropertyValue
    paragraphs: list[Paragraph] = Field(default_factory=list)


class ShapeData(StrictModel):
    id: int | None
    name: str
    type: str
    type_code: int | None
    geometry: Geometry
    z_order: int
    visible: PropertyValue
    fill: Paint
    line: Paint
    line_width_pt: PropertyValue
    corner_radius: PropertyValue
    preset_geometry: str | None = None
    connector: dict[str, Any] | None = None
    image: dict[str, Any] | None = None
    text: TextFrameData | None = None
    children: list["ShapeData"] = Field(default_factory=list)
    raw_xml: str | None = None
    computed: dict[str, Any] | None = None
    limitations: list[str] = Field(default_factory=list)


class SlideData(StrictModel):
    number: int
    name: str | None = None
    layout_name: str | None = None
    shapes: list[ShapeData]
    preview: str | None = None
    limitations: list[str] = Field(default_factory=list)


class PresentationData(StrictModel):
    source_file: str
    sha256: str
    width: Length
    height: Length
    slide_count: int
    slides: list[SlideData]
    analyzer_version: str
    analyzed_at: str
    limitations: list[str] = Field(default_factory=list)


class TemplateRole(StrictModel):
    shape_name: str
    role: Literal[
        "slide_title", "card_title", "body_text", "background",
        "decorative_shape", "arrow", "image"
    ]


class TemplateEntry(StrictModel):
    id: str
    source_file: str
    source_sha256: str
    slide_number: int
    template_file: str
    roles: list[TemplateRole] = Field(default_factory=list)


class TemplateRegistry(StrictModel):
    templates: list[TemplateEntry] = Field(default_factory=list)


class EditResult(StrictModel):
    output_file: str
    preview_file: str | None
    warnings: list[str]
    unchanged_geometry_verified: bool
    differences: list[str]
