from __future__ import annotations

from pathlib import Path
from typing import Any

from pydantic import BaseModel, ConfigDict, Field, model_validator

from .component_registry import ComponentInstance, ComponentRegistry
from .design_system import COMPOSITIONS, CompositionPreset, resolve_grid_row


class StrictModel(BaseModel):
    model_config = ConfigDict(extra="forbid")


class CompositionBinding(StrictModel):
    slot: str
    component: str
    data: dict[str, Any]


class CompositionRequest(StrictModel):
    composition: str
    title: str = Field(min_length=1, max_length=120)
    bindings: list[CompositionBinding] = Field(min_length=1, max_length=12)

    @model_validator(mode="after")
    def unique_slots(self):
        slots = [binding.slot for binding in self.bindings]
        if len(slots) != len(set(slots)):
            raise ValueError("Every composition slot can be bound only once")
        return self


class RenderFrame(StrictModel):
    left: float = 34.02
    top: float = 169.2
    width: float = 891.62
    height: float = 317.18
    column_gap: float = 14.0
    row_gap: float = 14.0


class PlannedBlock(StrictModel):
    slot: str
    component: str
    data: dict[str, Any]
    left: float
    top: float
    width: float
    height: float
    width_behavior: str
    height_behavior: str


SUPPORTED_RENDERERS = {"kpi", "thesis", "list", "callout", "image"}
CB_DFT_FONT_LIGHT = "CB_Stem Light"
CB_DFT_FONT_MEDIUM = "CB_Stem Medium"
CB_DFT_TYPOGRAPHY = {
    "slide_title": {"size": 28.0, "bold": True, "space_after": 8.0, "space_within": 1.0},
    "section_title": {"size": 24.0, "bold": True, "space_after": 8.0, "space_within": 1.0},
    "card_title": {"size": 18.0, "bold": True, "space_after": 6.0, "space_within": 1.0},
    "body": {"size": 12.0, "bold": False, "space_after": 6.0, "space_within": 1.05},
    "callout": {"size": 14.0, "bold": True, "space_after": 6.0},
    "eyebrow": {"size": 10.0, "bold": True, "space_after": 4.0},
    "caption": {"size": 10.0, "bold": False, "space_after": 0.0},
    "meta": {"size": 10.0, "bold": False, "space_after": 0.0, "space_within": 1.0},
    "kpi_label": {"size": 12.0, "bold": False, "space_after": 0.0},
}
CARD_RADIUS_PT = 12.0


def _preset(preset_id: str) -> CompositionPreset:
    normalized = preset_id.strip().casefold()
    for item in COMPOSITIONS:
        if item.id == normalized:
            return item
    raise ValueError(f"Unknown composition preset {preset_id!r}.")


def _estimated_hug_height(component: str, data: dict[str, Any]) -> float:
    if component == "kpi":
        return 112.0
    if component == "callout":
        return 92.0 + min(len(str(data.get("text", ""))) / 7.0, 54.0)
    if component == "list":
        return 58.0 + 24.0 * len(data.get("items", []))
    if component == "thesis":
        return 76.0 + min(len(str(data.get("body", ""))) / 6.0, 110.0)
    if component == "image":
        return {"16:9": 180.0, "4:3": 210.0, "1:1": 230.0, "portrait": 280.0}[data["aspect_ratio"]]
    return 120.0


def _validate_bindings(request: CompositionRequest, preset: CompositionPreset) -> dict[str, tuple[CompositionBinding, dict[str, Any]]]:
    registry = ComponentRegistry()
    slots = {slot.id: slot for row in preset.rows for slot in row.slots}
    resolved: dict[str, tuple[CompositionBinding, dict[str, Any]]] = {}
    for binding in request.bindings:
        if binding.slot not in slots:
            raise ValueError(f"Composition {preset.id!r} has no slot {binding.slot!r}.")
        slot = slots[binding.slot]
        if slot.compatible_components and binding.component not in slot.compatible_components:
            allowed = ", ".join(slot.compatible_components)
            raise ValueError(f"Slot {binding.slot!r} accepts only: {allowed}.")
        if binding.component not in SUPPORTED_RENDERERS:
            raise ValueError(
                f"Component {binding.component!r} is valid in the registry but has no unified renderer yet. "
                "Use a native table/chart/image tool until its adapter is added."
            )
        payload = registry.validate_instance(
            ComponentInstance(component=binding.component, columns=slot.span, data=binding.data)
        )
        resolved[binding.slot] = (binding, payload.model_dump(mode="json"))
    return resolved


def plan_composition(
    request: CompositionRequest | dict[str, Any],
    frame: RenderFrame | dict[str, Any] | None = None,
) -> dict[str, Any]:
    request = CompositionRequest.model_validate(request)
    frame = RenderFrame.model_validate(frame or {})
    preset = _preset(request.composition)
    bindings = _validate_bindings(request, preset)

    visible_rows = [row for row in preset.rows if any(slot.id in bindings for slot in row.slots)]
    if not visible_rows:
        raise ValueError("No bindings match visible composition rows.")

    desired_heights: list[float] = []
    fill_rows: list[int] = []
    for row_index, row in enumerate(visible_rows):
        bound_slots = [slot for slot in row.slots if slot.id in bindings]
        desired = max(
            _estimated_hug_height(bindings[slot.id][0].component, bindings[slot.id][1])
            for slot in bound_slots
        )
        desired_heights.append(desired)
        if any(slot.height == "fill" for slot in bound_slots):
            fill_rows.append(row_index)

    available_height = frame.height - frame.row_gap * (len(visible_rows) - 1)
    heights = desired_heights[:]
    if fill_rows:
        fixed_height = sum(height for index, height in enumerate(heights) if index not in fill_rows)
        shared = (available_height - fixed_height) / len(fill_rows)
        if shared <= 0:
            raise ValueError("Hug rows exceed the available frame height; split the composition across slides.")
        for index in fill_rows:
            heights[index] = max(desired_heights[index], shared)
    elif sum(heights) > available_height:
        raise ValueError("Hug content exceeds the available frame height; split the composition across slides.")

    total_height = sum(heights)
    if total_height > available_height + 0.01:
        raise ValueError("Composition content exceeds the available frame height; split it across slides.")

    blocks: list[PlannedBlock] = []
    cursor_top = frame.top
    for row, row_height in zip(visible_rows, heights):
        bound_slots = [slot for slot in row.slots if slot.id in bindings]
        if any(slot.width == "fixed" for slot in bound_slots):
            fixed_total = sum(slot.fixed_width_pt or 0 for slot in bound_slots)
            flexible = [slot for slot in bound_slots if slot.width != "fixed"]
            remaining = frame.width - frame.column_gap * (len(bound_slots) - 1) - fixed_total
            if remaining <= 0 or not flexible:
                raise ValueError("Fixed-width slots leave no room for fill slots.")
            flexible_weight = sum(slot.span for slot in flexible)
            cursor = frame.left
            boxes = []
            for slot in bound_slots:
                width = slot.fixed_width_pt if slot.width == "fixed" else remaining * slot.span / flexible_weight
                boxes.append({"left": round(cursor, 4), "width": round(width, 4), "span": slot.span})
                cursor += width + frame.column_gap
        else:
            boxes = resolve_grid_row(
                [slot.span for slot in bound_slots],
                frame_left=frame.left,
                frame_width=frame.width,
                gap=frame.column_gap,
            )
        for slot, box in zip(bound_slots, boxes):
            binding, payload = bindings[slot.id]
            hug_height = _estimated_hug_height(binding.component, payload)
            block_height = row_height if row.equal_height or slot.height == "fill" else min(row_height, hug_height)
            blocks.append(
                PlannedBlock(
                    slot=slot.id,
                    component=binding.component,
                    data=payload,
                    left=box["left"],
                    top=round(cursor_top, 4),
                    width=box["width"],
                    height=round(block_height, 4),
                    width_behavior=slot.width,
                    height_behavior=slot.height,
                )
            )
        cursor_top += row_height + frame.row_gap

    return {
        "composition": preset.id,
        "title": request.title,
        "frame": frame.model_dump(mode="json"),
        "blocks": [block.model_dump(mode="json") for block in blocks],
        "unused_height": round(available_height - total_height, 4),
    }


def _set_font(text_range, *, size: float, bold: bool = False, color: int = 0x000000) -> None:
    font = text_range.Font
    font.Name = CB_DFT_FONT_MEDIUM if bold else CB_DFT_FONT_LIGHT
    font.NameComplexScript = font.Name
    font.Size = size
    font.Bold = -1 if bold else 0
    font.Fill.ForeColor.RGB = color


def _text_box(
    slide,
    name: str,
    text: str,
    left: float,
    top: float,
    width: float,
    height: float,
    *,
    role: str | None = None,
    size: float | None = None,
    bold: bool | None = None,
    color: int = 0x000000,
    hug_height: bool = False,
):
    shape = slide.Shapes.AddTextbox(1, left, top, width, height)
    shape.Name = name
    frame = shape.TextFrame2
    frame.MarginLeft = frame.MarginRight = frame.MarginTop = frame.MarginBottom = 0
    frame.WordWrap = -1
    frame.AutoSize = 0
    frame.TextRange.Text = text
    token = CB_DFT_TYPOGRAPHY.get(role or "", {})
    resolved_size = float(size if size is not None else token.get("size", 12.0))
    resolved_bold = bool(bold if bold is not None else token.get("bold", False))
    _set_font(frame.TextRange, size=resolved_size, bold=resolved_bold, color=color)
    frame.TextRange.ParagraphFormat.SpaceAfter = float(token.get("space_after", 0.0))
    if "space_within" in token:
        frame.TextRange.ParagraphFormat.SpaceWithin = float(token["space_within"])
    shape.Left, shape.Top, shape.Width, shape.Height = left, top, width, height
    if hug_height:
        _hug_text_box(shape, height)
    return shape


def _hug_text_box(shape, max_height: float) -> float:
    bound_height = float(shape.TextFrame2.TextRange.BoundHeight)
    resolved = min(max_height, max(1.0, bound_height + 2.0))
    shape.Height = resolved
    return resolved


def _card(slide, name: str, left: float, top: float, width: float, height: float):
    shape = slide.Shapes.AddShape(5, left, top, width, height)
    shape.Name = name
    shape.Fill.Solid()
    shape.Fill.ForeColor.RGB = 0xF2F2F2
    shape.Line.Visible = 0
    shape.Shadow.Visible = 0
    shape.Adjustments[1] = min(CARD_RADIUS_PT / min(width, height), 0.5)
    return shape


def _render_block(slide, index: int, block: dict[str, Any]) -> list[str]:
    prefix = f"DS.Render.{index:02d}.{block['slot']}"
    left, top, width, height = (block[key] for key in ("left", "top", "width", "height"))
    data = block["data"]
    component = block["component"]
    padding = 18.0
    names = [_card(slide, f"{prefix}.Card", left, top, width, height).Name]

    if component == "kpi":
        value_size = {"m": 28, "l": 40, "xl": 52}[data["size"]]
        names.append(_text_box(slide, f"{prefix}.Value", data["value"], left + padding, top + 14, width - 2 * padding, 58, size=value_size, bold=True, color=0xBB8800).Name)
        names.append(_text_box(slide, f"{prefix}.Label", data["label"], left + padding, top + 74, width - 2 * padding, height - 88, role="kpi_label").Name)
    elif component == "list":
        title_shape = _text_box(slide, f"{prefix}.Title", data["title"], left + padding, top + 18, width - 2 * padding, 40, role="card_title", hug_height=True)
        names.append(title_shape.Name)
        lines = "\r".join(data["items"])
        items_top = float(title_shape.Top) + float(title_shape.Height) + 16.0
        items_shape = _text_box(slide, f"{prefix}.Items", lines, left + padding, items_top, width - 2 * padding, top + height - items_top - 18, role="body")
        items_shape.TextFrame.Ruler.Levels(1).FirstMargin = 4.0
        items_shape.TextFrame.Ruler.Levels(1).LeftMargin = 14.0
        for paragraph_index in range(1, len(data["items"]) + 1):
            paragraph = items_shape.TextFrame.TextRange.Paragraphs(paragraph_index, 1)
            paragraph.ParagraphFormat.SpaceAfter = 6.0
            paragraph.ParagraphFormat.Bullet.Visible = -1
            if data["numbered"]:
                paragraph.ParagraphFormat.Bullet.Type = 2
            else:
                paragraph.ParagraphFormat.Bullet.Type = 1
                paragraph.ParagraphFormat.Bullet.Character = 8226
        _hug_text_box(items_shape, top + height - items_top - 18)
        names.append(items_shape.Name)
    elif component == "thesis":
        title_shape = _text_box(slide, f"{prefix}.Title", data["title"], left + padding, top + 18, width - 2 * padding, 40, role="card_title", hug_height=True)
        names.append(title_shape.Name)
        cursor_top = float(title_shape.Top) + float(title_shape.Height) + 16.0
        segments = [segment.strip() for segment in data["body"].split("\n\n") if segment.strip()]
        for segment_index, segment in enumerate(segments, 1):
            role = "meta" if len(segments) > 1 and segment_index == 1 else "body"
            color = 0x7C7368 if role == "meta" else 0x000000
            segment_shape = _text_box(
                slide,
                f"{prefix}.Body{segment_index}",
                segment,
                left + padding,
                cursor_top,
                width - 2 * padding,
                top + height - cursor_top - 18,
                role=role,
                color=color,
                hug_height=True,
            )
            names.append(segment_shape.Name)
            cursor_top = float(segment_shape.Top) + float(segment_shape.Height) + 18.0
    elif component == "callout":
        if data.get("label"):
            names.append(_text_box(slide, f"{prefix}.Label", data["label"], left + padding, top + 15, width - 2 * padding, 30, role="eyebrow", color=0xBB8800).Name)
            body_top = top + 43
        else:
            body_top = top + 18
        names.append(_text_box(slide, f"{prefix}.Text", data["text"], left + padding, body_top, width - 2 * padding, top + height - body_top - 16, role="callout").Name)
    elif component == "image":
        image_path = Path(data["path"]).expanduser().resolve()
        if not image_path.is_file():
            raise FileNotFoundError(f"Image does not exist: {image_path}")
        caption_height = 28.0 if data.get("caption") else 0.0
        media_padding = 12.0
        inner_left = left + media_padding
        inner_top = top + media_padding
        inner_width = width - 2 * media_padding
        inner_height = height - 2 * media_padding - caption_height
        picture = slide.Shapes.AddPicture(str(image_path), 0, -1, inner_left, inner_top, -1, -1)
        picture.Name = f"{prefix}.Image"
        scale = min(inner_width / float(picture.Width), inner_height / float(picture.Height))
        picture.Width = float(picture.Width) * scale
        picture.Height = float(picture.Height) * scale
        picture.Left = inner_left + (inner_width - float(picture.Width)) / 2
        picture.Top = inner_top + (inner_height - float(picture.Height)) / 2
        names.append(picture.Name)
        if data.get("caption"):
            names.append(_text_box(slide, f"{prefix}.Caption", data["caption"], inner_left, top + height - padding - caption_height, inner_width, caption_height, role="caption").Name)
    return [str(name) for name in names]


def render_composition(
    slide_number: int,
    request: CompositionRequest | dict[str, Any],
    checkpoint_file: str | Path,
    frame: RenderFrame | dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Render a validated composition into native editable PowerPoint shapes."""
    from .live_powerpoint import _checkpoint_presentation, _read, active_powerpoint_app

    plan = plan_composition(request, frame)
    with active_powerpoint_app() as app:
        presentation = app.ActivePresentation
        if not 1 <= slide_number <= int(presentation.Slides.Count):
            raise ValueError(f"Slide {slide_number} does not exist.")
        slide = presentation.Slides.Item(slide_number)
        foreign_shapes: list[str] = []
        for index in range(1, int(slide.Shapes.Count) + 1):
            shape = slide.Shapes.Item(index)
            name = str(shape.Name)
            if name.startswith("DS.Render."):
                continue
            if int(shape.Type) == 14:
                placeholder_type = _read(lambda: int(shape.PlaceholderFormat.Type))
                placeholder_text = str(_read(lambda: shape.TextFrame2.TextRange.Text, "")).strip()
                if placeholder_type == 1 or not placeholder_text:
                    continue
            foreign_shapes.append(name)
        if foreign_shapes:
            raise ValueError(
                "render_composition only accepts a clean layout slide or its own previous output; "
                f"foreign shapes found: {', '.join(foreign_shapes)}."
            )

        checkpoint = _checkpoint_presentation(presentation, Path(checkpoint_file))

        # Re-rendering is idempotent for generated shapes and preserves native master objects.
        for index in range(int(slide.Shapes.Count), 0, -1):
            shape = slide.Shapes.Item(index)
            if str(shape.Name).startswith("DS.Render."):
                shape.Delete()

        title = None
        for index in range(1, int(slide.Shapes.Count) + 1):
            shape = slide.Shapes.Item(index)
            if int(shape.Type) == 14 and _read(lambda: int(shape.PlaceholderFormat.Type)) == 1:
                title = shape
                break
        if title is None:
            title = _text_box(slide, "DS.Render.Title", plan["title"], 34.02, 85.04, 891.62, 54, size=28, bold=True)
        else:
            title.TextFrame2.TextRange.Text = plan["title"]

        # Composition slides own their content area; remove unused empty layout placeholders.
        for index in range(int(slide.Shapes.Count), 0, -1):
            shape = slide.Shapes.Item(index)
            if int(shape.Type) != 14:
                continue
            placeholder_type = _read(lambda: int(shape.PlaceholderFormat.Type))
            placeholder_text = str(_read(lambda: shape.TextFrame2.TextRange.Text, "")).strip()
            if placeholder_type != 1 and not placeholder_text:
                shape.Delete()

        created: list[str] = []
        for index, block in enumerate(plan["blocks"], 1):
            created.extend(_render_block(slide, index, block))
        return {
            "presentation": str(presentation.Name),
            "slide_number": slide_number,
            "checkpoint": str(checkpoint),
            "composition": plan["composition"],
            "created_shapes": created,
            "plan": plan,
        }
