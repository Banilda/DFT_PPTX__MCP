from __future__ import annotations

import hashlib
import io
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn

from . import __version__
from .models import (
    FontStyle, Geometry, Paint, Paragraph, PresentationData, PropertyValue,
    ShapeData, SlideData, TextFrameData, TextRun,
)
from .util import explicit, length, sha256_file, unknown


def _xml(element) -> str | None:
    if element is None:
        return None
    return etree.tostring(element, encoding="unicode", with_tail=False)


def _attr(element, name: str, cast=lambda x: x, note: str | None = None) -> PropertyValue:
    if element is not None and name in element.attrib:
        raw = element.attrib[name]
        try:
            value = cast(raw)
        except (TypeError, ValueError):
            value = raw
        return explicit(value, raw)
    return unknown(note or f"Attribute {name!r} is not explicitly stored; it may be inherited.")


def _color_from_parent(parent) -> PropertyValue:
    if parent is None:
        return unknown("No explicit color; it may be inherited from the theme, layout, or master.")
    for name in ("srgbClr", "schemeClr", "sysClr", "prstClr", "scrgbClr", "hslClr"):
        node = parent.find(qn(f"a:{name}"))
        if node is not None:
            value = node.get("val") or dict(node.attrib)
            source = "theme" if name == "schemeClr" else "explicit"
            return PropertyValue(value=value, source=source, raw=_xml(node))
    return unknown("Color representation is absent or unsupported.", _xml(parent))


def _paint(sp_pr, kind: str) -> Paint:
    tags = ("noFill", "solidFill", "gradFill", "pattFill", "blipFill", "grpFill")
    container = sp_pr if kind == "fill" else (sp_pr.find(qn("a:ln")) if sp_pr is not None else None)
    found = None
    found_name = None
    if container is not None:
        for tag in tags:
            candidate = container.find(qn(f"a:{tag}"))
            if candidate is not None:
                found, found_name = candidate, tag
                break
    if found is None:
        note = f"No explicit {kind}; effective value can be inherited and requires PowerPoint COM resolution."
        return Paint(kind=unknown(note), color=unknown(note), transparency=unknown(note), raw_xml=_xml(container))
    color = _color_from_parent(found) if found_name == "solidFill" else unknown(
        f"A single color is not applicable to {found_name}.", _xml(found)
    )
    alpha = found.find(".//" + qn("a:alpha"))
    transparency = unknown("No explicit alpha; do not infer a transparency default.")
    if alpha is not None and alpha.get("val") is not None:
        opacity = int(alpha.get("val")) / 100000
        transparency = explicit(round(1 - opacity, 6), alpha.get("val"))
    return Paint(kind=explicit(found_name), color=color, transparency=transparency, raw_xml=_xml(found))


def _font(r_pr) -> FontStyle:
    def bool_attr(name: str) -> PropertyValue:
        return _attr(r_pr, name, lambda v: v in ("1", "true", "on"))

    size = _attr(r_pr, "sz", lambda v: int(v) / 100)
    latin = r_pr.find(qn("a:latin")) if r_pr is not None else None
    name = explicit(latin.get("typeface"), latin.get("typeface")) if latin is not None and latin.get("typeface") else unknown(
        "Typeface is inherited from paragraph/end properties, placeholder, layout, master, or theme."
    )
    return FontStyle(
        name=name,
        size_pt=size,
        bold=bool_attr("b"),
        italic=bool_attr("i"),
        underline=_attr(r_pr, "u"),
        color=_color_from_parent(r_pr),
        language=_attr(r_pr, "lang"),
    )


def _spacing(p_pr, tag: str) -> PropertyValue:
    node = p_pr.find(qn(f"a:{tag}")) if p_pr is not None else None
    if node is None:
        return unknown(f"{tag} is not explicit; it may be inherited.")
    pts = node.find(qn("a:spcPts"))
    pct = node.find(qn("a:spcPct"))
    if pts is not None and pts.get("val") is not None:
        return explicit({"points": int(pts.get("val")) / 100}, _xml(node))
    if pct is not None and pct.get("val") is not None:
        return explicit({"percent": int(pct.get("val")) / 1000}, _xml(node))
    return unknown(f"Unsupported {tag} representation.", _xml(node))


def _bullet(p_pr) -> PropertyValue:
    if p_pr is None:
        return unknown("Bullet is not explicit; it may be inherited.")
    for tag in ("buNone", "buChar", "buAutoNum", "buBlip"):
        node = p_pr.find(qn(f"a:{tag}"))
        if node is not None:
            return explicit({"type": tag, **dict(node.attrib)}, _xml(node))
    return unknown("Bullet is not explicit; it may be inherited.")


def _text_frame(shape) -> TextFrameData | None:
    if not getattr(shape, "has_text_frame", False):
        return None
    frame = shape.text_frame
    tx_body = frame._txBody
    body_pr = tx_body.bodyPr
    margin_map = {"left": "lIns", "right": "rIns", "top": "tIns", "bottom": "bIns"}
    margins = {
        key: _attr(body_pr, attr, lambda v: {"emu": int(v), "points": int(v) / 12700})
        for key, attr in margin_map.items()
    }
    paragraphs: list[Paragraph] = []
    absolute = 0
    for paragraph in frame.paragraphs:
        p = paragraph._p
        p_pr = p.pPr
        runs: list[TextRun] = []
        for run in paragraph.runs:
            r = run._r
            start = absolute
            absolute += len(run.text)
            runs.append(TextRun(text=run.text, font=_font(r.rPr), start=start, end=absolute, raw_xml=_xml(r)))
        paragraphs.append(Paragraph(
            text=paragraph.text,
            level=int(p_pr.get("lvl")) if p_pr is not None and p_pr.get("lvl") is not None else None,
            alignment=_attr(p_pr, "algn"),
            line_spacing=_spacing(p_pr, "lnSpc"),
            space_before=_spacing(p_pr, "spcBef"),
            space_after=_spacing(p_pr, "spcAft"),
            bullet=_bullet(p_pr),
            runs=runs,
            raw_properties_xml=_xml(p_pr),
        ))
        absolute += 1  # paragraph separator in the combined string
    return TextFrameData(
        text=frame.text,
        margins=margins,
        vertical_anchor=_attr(body_pr, "anchor"),
        auto_size=_attr(body_pr, "autofit", note="Autofit is represented by child elements and resolved below.")
        if not list(body_pr) else _autofit(body_pr),
        word_wrap=_attr(body_pr, "wrap"),
        paragraphs=paragraphs,
    )


def _autofit(body_pr) -> PropertyValue:
    for tag in ("noAutofit", "normAutofit", "spAutoFit"):
        node = body_pr.find(qn(f"a:{tag}"))
        if node is not None:
            return explicit({"type": tag, **dict(node.attrib)}, _xml(node))
    return unknown("Autofit is not explicitly stored; do not infer a default.")


def _shape_type(shape) -> tuple[str, int | None]:
    try:
        code = int(shape.shape_type)
        return MSO_SHAPE_TYPE(code).name, code
    except (TypeError, ValueError):
        return str(shape.shape_type), None


def _extract_shape(shape, z_order: int) -> ShapeData:
    element = shape.element
    sp_pr = getattr(element, "spPr", None)
    preset_node = sp_pr.find(qn("a:prstGeom")) if sp_pr is not None else None
    preset = preset_node.get("prst") if preset_node is not None else None
    adjustments = preset_node.find(qn("a:avLst")) if preset_node is not None else None
    type_name, type_code = _shape_type(shape)
    line_node = sp_pr.find(qn("a:ln")) if sp_pr is not None else None
    line_width = _attr(line_node, "w", lambda v: int(v) / 12700)
    connector = None
    if type_code in (int(MSO_SHAPE_TYPE.LINE),):
        connector = {"begin": None, "end": None, "note": "Endpoint attachment and arrowhead details require COM for reliable effective values."}
    image = None
    if type_code == int(MSO_SHAPE_TYPE.PICTURE):
        try:
            blob = shape.image.blob
            image = {
                "sha256": hashlib.sha256(blob).hexdigest(),
                "content_type": shape.image.content_type,
                "filename": shape.image.filename,
                "pixel_size": list(shape.image.size),
            }
            with Image.open(io.BytesIO(blob)) as bitmap:
                image["pillow"] = {
                    "format": bitmap.format,
                    "mode": bitmap.mode,
                    "width": bitmap.width,
                    "height": bitmap.height,
                    "has_alpha": "A" in bitmap.getbands() or "transparency" in bitmap.info,
                    "dpi": list(bitmap.info["dpi"]) if "dpi" in bitmap.info else None,
                }
        except (AttributeError, KeyError, ValueError) as exc:
            image = {"error": str(exc)}
    children = []
    if type_code == int(MSO_SHAPE_TYPE.GROUP):
        children = [_extract_shape(child, i) for i, child in enumerate(shape.shapes)]
    return ShapeData(
        id=getattr(shape, "shape_id", None),
        name=shape.name,
        type=type_name,
        type_code=type_code,
        geometry=Geometry(
            left=length(shape.left), top=length(shape.top), width=length(shape.width), height=length(shape.height),
            rotation=float(shape.rotation) if shape.rotation is not None else None,
        ),
        z_order=z_order,
        visible=unknown("python-pptx does not expose effective visibility; use COM enrichment."),
        fill=_paint(sp_pr, "fill"),
        line=_paint(sp_pr, "line"),
        line_width_pt=line_width,
        corner_radius=explicit(_xml(adjustments), _xml(adjustments)) if adjustments is not None else unknown(
            "No explicit adjustment list. A numeric corner radius is not consistently defined by PowerPoint presets."
        ),
        preset_geometry=preset,
        connector=connector,
        image=image,
        text=_text_frame(shape),
        children=children,
        raw_xml=_xml(element),
        limitations=["Effective inherited formatting requires PowerPoint COM resolution."] if _text_frame(shape) else [],
    )


def analyze_presentation(path: Path) -> PresentationData:
    path = path.resolve()
    prs = Presentation(str(path))
    slides: list[SlideData] = []
    for number, slide in enumerate(prs.slides, 1):
        layout_name = getattr(slide.slide_layout, "name", None)
        slides.append(SlideData(
            number=number,
            layout_name=layout_name,
            shapes=[_extract_shape(shape, i) for i, shape in enumerate(slide.shapes)],
            limitations=["z_order is the OOXML collection order (back to front)."],
        ))
    return PresentationData(
        source_file=str(path),
        sha256=sha256_file(path),
        width=length(prs.slide_width),
        height=length(prs.slide_height),
        slide_count=len(slides),
        slides=slides,
        analyzer_version=__version__,
        analyzed_at=datetime.now(timezone.utc).isoformat(),
        limitations=[
            "python-pptx exposes explicit OOXML reliably but cannot compute every inherited theme/layout/master value.",
            "Corner radius for preset/custom geometry has no universal scalar representation.",
            "SmartArt, charts, OLE, effects, animation, and some connector semantics are retained as raw XML but not fully normalized.",
        ],
    )
