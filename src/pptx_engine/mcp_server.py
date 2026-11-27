from __future__ import annotations

from .design_system import (
    get_composition_preset,
    list_composition_presets,
    resolve_equal_columns,
    resolve_grid_row,
)
from .composition_renderer import plan_composition, render_composition
from .icon_library import get_icon, insert_guideline_icon, search_icon_library

from .live_powerpoint import (
    apply_layout,
    apply_typography_preset,
    audit_presentation,
    add_layout_placeholder,
    add_slide_image,
    add_slide_chart,
    add_slide_line,
    add_slide_shape,
    add_slide_table,
    add_slide_text_box,
    copy_custom_layout,
    create_custom_layout,
    create_slide_from_layout,
    delete_custom_layout,
    delete_layout_shape,
    delete_slide_shape,
    duplicate_custom_layout,
    inspect_master,
    inspect_preset,
    inspect_slide,
    import_design_preset,
    fill_slide_placeholders,
    fit_slide_text_frames,
    list_masters,
    list_presets,
    list_presentations,
    powerpoint_status,
    render_slide,
    recommend_preset_layouts,
    replace_text,
    rename_custom_layout,
    save_checkpoint,
    start_slide_rebuild,
    approve_slide_rebuild,
    update_master_shape,
    update_master_shape_style,
    update_slide_table,
    update_slide_chart,
    update_slide_shape_geometry,
)


SERVER_INSTRUCTIONS = """Work with the user's running Microsoft PowerPoint instance.
Read presentation state before editing. Create a checkpoint before structural changes such as applying a layout.
Write tools modify the open presentation in memory but do not save it unless a save tool explicitly says so.
After a write, render and inspect the affected slide. Never assume slide, design, layout, or shape names.
For slide redesign, never repair or restyle the source slide in place. Create a clean adjacent draft with
start_slide_rebuild, reconstruct the content using the preset's native layout and components, render source and draft,
and ask the user to approve. Delete the source only with approve_slide_rebuild after explicit user approval.
Do not advance to the next source slide until the current draft is approved or discarded.
When a preset layout provides placeholders, fill their text without assigning a font family directly; preserve the
native theme/master inheritance and inspect actual character runs after rendering. Never treat a matching font name
on the shape-level summary as proof that every run rendered with that font."""


def create_server():
    try:
        from mcp.server.fastmcp import FastMCP
        from mcp.types import ToolAnnotations
    except ImportError as exc:
        raise RuntimeError(
            'MCP support is not installed. Run: python -m pip install -e ".[mcp]"'
        ) from exc

    server = FastMCP("pptx-engine", instructions=SERVER_INSTRUCTIONS)

    read_only = ToolAnnotations(readOnlyHint=True, destructiveHint=False, idempotentHint=True, openWorldHint=False)
    safe_write = ToolAnnotations(readOnlyHint=False, destructiveHint=False, idempotentHint=False, openWorldHint=False)
    structural_write = ToolAnnotations(readOnlyHint=False, destructiveHint=True, idempotentHint=False, openWorldHint=False)

    server.tool(description="Check whether PowerPoint is running and report the active presentation.", annotations=read_only)(
        powerpoint_status
    )
    server.tool(description="List presentations currently open in PowerPoint.", annotations=read_only)(
        list_presentations
    )
    server.tool(description="List addressable Auto Layout composition presets such as bento, columns, comparisons, and horizontal stacks.", annotations=read_only)(
        list_composition_presets
    )
    server.tool(description="Inspect one composition preset including slots, grid spans, hug/fill behavior, and its stable HTML anchor.", annotations=read_only)(
        get_composition_preset
    )
    server.tool(description="Search the approved CB DFT icon library by category, stable icon ID, shape name, or keyword. Returns deep links for direct reference.", annotations=read_only)(
        search_icon_library
    )
    server.tool(description="Inspect one approved CB DFT icon by stable ID such as icon-cb-35-001.", annotations=read_only)(
        get_icon
    )
    server.tool(description="Distribute 1–12 repeated items across a 12-column grid for adaptive 2/3/4-column variants.", annotations=read_only)(
        resolve_equal_columns
    )
    server.tool(description="Resolve relative grid spans into PowerPoint left/width bounds within a supplied content frame.", annotations=read_only)(
        resolve_grid_row
    )
    server.tool(description="Validate component payloads and resolve a named Auto Layout composition into PowerPoint geometry without changing the presentation.", annotations=read_only)(
        plan_composition
    )
    server.tool(description="Render a validated composition as native editable PowerPoint shapes on a clean draft slide after checkpointing.", annotations=structural_write)(
        render_composition
    )
    server.tool(description="List built-in design and typography presets available to the PowerPoint engine.", annotations=read_only)(
        list_presets
    )
    server.tool(description="Inspect font roles, application rules, and limitations of one built-in preset.", annotations=read_only)(
        inspect_preset
    )
    server.tool(description="Import a preset's native PowerPoint Slide Master and Custom Layouts into the active presentation. Checkpoints first and does not re-layout existing slides.", annotations=structural_write)(
        import_design_preset
    )
    server.tool(description="Recommend the three best preset Custom Layouts for each selected slide without changing PowerPoint.", annotations=read_only)(
        recommend_preset_layouts
    )
    server.tool(description="Audit selected slides for bounds, text overflow, overlaps, CB Stem typography, CB DFT colors, and title-grid alignment without changing PowerPoint.", annotations=read_only)(
        audit_presentation
    )
    server.tool(description="Increase selected slide text-frame heights to their rendered text height after creating one checkpoint; preserves text, width, top position, and styling.", annotations=structural_write)(
        fit_slide_text_frames
    )
    server.tool(description="Update one slide shape's position or size after checkpointing while preserving its content and styling.", annotations=structural_write)(
        update_slide_shape_geometry
    )
    server.tool(description="Create a clean adjacent draft slide on a selected native layout and link it to the unchanged source slide for review.", annotations=structural_write)(
        start_slide_rebuild
    )
    server.tool(description="After explicit user approval, verify the draft/source link and delete only the old source slide.", annotations=structural_write)(
        approve_slide_rebuild
    )
    server.tool(description="Inspect one slide from the active presentation, including shapes and text.", annotations=read_only)(
        inspect_slide
    )
    server.tool(description="List designs, slide masters, and custom layouts in the active presentation.", annotations=read_only)(
        list_masters
    )
    server.tool(description="Inspect all shapes on a slide master or one custom layout.", annotations=read_only)(
        inspect_master
    )
    server.tool(description="Render a slide from the active presentation to a PNG file.", annotations=safe_write)(
        render_slide
    )
    server.tool(description="Create a PPTX checkpoint copy without changing the active file.", annotations=safe_write)(
        save_checkpoint
    )
    server.tool(description="Replace text in a named shape while restoring its geometry.", annotations=safe_write)(
        replace_text
    )
    server.tool(description="Apply a native PowerPoint custom layout to a slide. Create a checkpoint first.", annotations=structural_write)(
        apply_layout
    )
    server.tool(description="Apply a typography preset to one slide or the presentation, preserving text, geometry, colors, and paragraph layout. Always checkpoints first.", annotations=structural_write)(
        apply_typography_preset
    )
    server.tool(description="Update text or geometry on a master/layout shape. Always creates the requested checkpoint first.", annotations=structural_write)(
        update_master_shape
    )
    server.tool(description="Set native fill, line, and font styling on a master/layout shape after creating a checkpoint.", annotations=structural_write)(
        update_master_shape_style
    )
    server.tool(description="Create an empty native Custom Layout in the active presentation after checkpointing.", annotations=structural_write)(
        create_custom_layout
    )
    server.tool(description="Duplicate a Custom Layout natively in PowerPoint after checkpointing.", annotations=structural_write)(
        duplicate_custom_layout
    )
    server.tool(description="Rename a Custom Layout after checkpointing.", annotations=structural_write)(
        rename_custom_layout
    )
    server.tool(description="Delete a Custom Layout after checkpointing; refuses layouts in use unless explicitly allowed.", annotations=structural_write)(
        delete_custom_layout
    )
    server.tool(description="Copy a Custom Layout between two open presentations using native PowerPoint Copy/Paste.", annotations=structural_write)(
        copy_custom_layout
    )
    server.tool(description="Add a native typed placeholder to a Custom Layout after checkpointing.", annotations=structural_write)(
        add_layout_placeholder
    )
    server.tool(description="Delete a named shape or placeholder from a Custom Layout after checkpointing.", annotations=structural_write)(
        delete_layout_shape
    )
    server.tool(description="Create a slide from a Custom Layout and optionally fill placeholders by semantic key.", annotations=structural_write)(
        create_slide_from_layout
    )
    server.tool(description="Fill placeholders on an existing slide by name or semantic keys such as title and body#2.", annotations=structural_write)(
        fill_slide_placeholders
    )
    server.tool(description="Add an editable native text box to a slide with optional font styling.", annotations=structural_write)(
        add_slide_text_box
    )
    server.tool(description="Add a common editable PowerPoint AutoShape with optional text and styling.", annotations=structural_write)(
        add_slide_shape
    )
    server.tool(description="Add an editable line with optional native arrowheads.", annotations=structural_write)(
        add_slide_line
    )
    server.tool(description="Insert a local raster image or SVG as a native PowerPoint picture.", annotations=structural_write)(
        add_slide_image
    )
    server.tool(description="Insert an approved guideline icon by stable ID as its original editable PowerPoint vector group after checkpointing.", annotations=structural_write)(
        insert_guideline_icon
    )
    server.tool(description="Delete a named shape from a slide after checkpointing.", annotations=structural_write)(
        delete_slide_shape
    )
    server.tool(description="Add an editable native PowerPoint table from a rectangular data matrix.", annotations=structural_write)(
        add_slide_table
    )
    server.tool(description="Replace data and styling in an existing PowerPoint table with matching dimensions.", annotations=structural_write)(
        update_slide_table
    )
    server.tool(description="Add a native editable PowerPoint chart backed by an embedded workbook.", annotations=structural_write)(
        add_slide_chart
    )
    server.tool(description="Replace data and basic styling in an existing native PowerPoint chart.", annotations=structural_write)(
        update_slide_chart
    )
    return server


def main() -> None:
    create_server().run(transport="stdio")


if __name__ == "__main__":
    main()
