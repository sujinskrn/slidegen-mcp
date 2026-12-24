"""Main FastMCP server entry point for slidegen-mcp.

Default mode is token-efficient catalog mode (~700 tokens):
  - ppt_describe
  - ppt_run
  - ppt_run_steps

Set SLIDEGEN_TOOL_MODE=full to expose every tool individually.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

try:
    from mcp.server.mcpserver import MCPServer as _MCPServer
except ImportError:
    from mcp.server.fastmcp import FastMCP as _MCPServer  # type: ignore[no-redef]

from slidegen_mcp.builders import (
    charts,
    deck,
    layout_ops,
    semantic,
    shapes,
    slides,
    tables,
    text_ops,
)
from slidegen_mcp.catalog import ToolCatalog
from slidegen_mcp.config import get_config
from slidegen_mcp.core.colors import THEME_PRESETS
from slidegen_mcp.core.fonts import list_safe_fonts
from slidegen_mcp.ooxml.hyperlinks import add_hyperlink, get_hyperlinks, remove_hyperlink
from slidegen_mcp.ooxml.icons import search_icons
from slidegen_mcp.ooxml.sections import add_section, list_sections
from slidegen_mcp.qa.autofix import auto_fix_layout
from slidegen_mcp.qa.layout import check_layout
from slidegen_mcp.render.base import render_deck_auto
from slidegen_mcp.render.capabilities import detect_capabilities
from slidegen_mcp.render.lo_renderer import render_deck_pngs, render_slide_wireframe_svg
from slidegen_mcp.render.mac_ppt import render_deck_mac_powerpoint
from slidegen_mcp.render.win_ppt import render_deck_win_powerpoint

INSTRUCTIONS = (
    "slidegen-mcp builds and edits native, cross-platform PowerPoint (.pptx) files "
    "in pure OOXML with ZERO Microsoft PowerPoint dependency, full Mac/Windows parity, "
    "real font-metrics layout QA, and atomic saves. "
    "Prefer semantic builders (ppt_build_hero_slide, ppt_build_kpi_slide, ppt_build_cards_slide, "
    "ppt_build_two_column_slide, ppt_build_timeline_slide, ppt_build_chart_slide, "
    "ppt_build_table_slide, ppt_build_quote_slide) and batch calls with ppt_run_steps. "
    "Run ppt_check_layout before saving to catch overflow, overlap, contrast, and font drift."
)


def build_catalog() -> ToolCatalog:
    cat = ToolCatalog()

    # Deck & Theme
    cat.register(
        "ppt_create_presentation",
        deck.create_presentation,
        category="deck",
        description="Create a new .pptx presentation with optional template, theme preset, or brand primary_color.",
        mutating=True,
    )
    cat.register(
        "ppt_open_presentation",
        deck.open_presentation,
        category="deck",
        description="Open an existing .pptx file into the in-memory store.",
        mutating=True,
    )
    cat.register(
        "ppt_save_presentation",
        deck.save_presentation,
        category="deck",
        description="Atomically validate and save a presentation to disk.",
        mutating=True,
    )
    cat.register(
        "ppt_close_presentation",
        deck.close_presentation,
        category="deck",
        description="Close an open presentation from memory.",
        mutating=True,
    )
    cat.register(
        "ppt_activate_presentation",
        deck.activate_presentation,
        category="deck",
        description="Set the default active deck ID.",
        mutating=False,
    )
    cat.register(
        "ppt_list_presentations",
        deck.list_presentations,
        category="deck",
        description="List all open presentations.",
        mutating=False,
    )
    cat.register(
        "ppt_get_presentation_info",
        deck.get_presentation_info,
        category="deck",
        description="Get deck info, slide count, layouts, and theme palette.",
        mutating=False,
    )
    cat.register(
        "ppt_set_theme_colors",
        deck.set_theme_colors,
        category="theme",
        description="Apply one of 17 WCAG AA theme presets, generate a harmony palette from primary_color, or override slots.",
        mutating=True,
    )
    cat.register(
        "ppt_list_theme_presets",
        lambda: {"presets": sorted(THEME_PRESETS.keys())},
        category="theme",
        description="List available WCAG AA theme color presets.",
        mutating=False,
    )
    cat.register(
        "ppt_set_metadata",
        deck.set_metadata,
        category="deck",
        description="Set title, author, subject, keywords, and comments metadata.",
        mutating=True,
    )
    cat.register(
        "ppt_undo",
        deck.undo,
        category="edit",
        description="Undo the last mutation using the in-memory snapshot ring.",
        mutating=True,
    )
    cat.register(
        "ppt_redo",
        deck.redo,
        category="edit",
        description="Redo a previously undone mutation.",
        mutating=True,
    )

    # Slides
    cat.register(
        "ppt_add_slide",
        slides.add_slide,
        category="slides",
        description="Add a blank or layout-based slide.",
        mutating=True,
    )
    cat.register(
        "ppt_delete_slide",
        slides.delete_slide,
        category="slides",
        description="Delete a slide (1-based index).",
        mutating=True,
    )
    cat.register(
        "ppt_duplicate_slide",
        slides.duplicate_slide,
        category="slides",
        description="Duplicate a slide in place.",
        mutating=True,
    )
    cat.register(
        "ppt_move_slide",
        slides.move_slide,
        category="slides",
        description="Reorder a slide from from_index to to_index.",
        mutating=True,
    )
    cat.register(
        "ppt_list_slides",
        slides.list_slides,
        category="slides",
        description="List all slides with shape, note, comment, and animation counts.",
        mutating=False,
    )
    cat.register(
        "ppt_set_slide_background",
        slides.set_slide_background,
        category="slides",
        description="Set solid or multi-stop gradient slide background.",
        mutating=True,
    )
    cat.register(
        "ppt_set_slide_notes",
        slides.set_slide_notes,
        category="slides",
        description="Set speaker notes on a slide.",
        mutating=True,
    )
    cat.register(
        "ppt_get_slide_notes",
        slides.get_slide_notes,
        category="slides",
        description="Read speaker notes from a slide.",
        mutating=False,
    )
    cat.register(
        "ppt_extract_markdown",
        slides.extract_markdown,
        category="slides",
        description="Extract all slide text, tables, and notes as clean Markdown.",
        mutating=False,
    )

    # Transitions, Animations & Comments (direct OOXML — zero PowerPoint/VBA needed!)
    cat.register(
        "ppt_set_transition",
        slides.tool_set_transition,
        category="animation",
        description="Set slide transition (fade, push, wipe, split, cover, uncover, zoom, cut, morph, none).",
        mutating=True,
    )
    cat.register(
        "ppt_add_animation",
        slides.tool_add_animation,
        category="animation",
        description="Add OOXML entrance/exit/emphasis animation to a shape.",
        mutating=True,
    )
    cat.register(
        "ppt_clear_animations",
        slides.tool_clear_animations,
        category="animation",
        description="Remove all animations from a slide.",
        mutating=True,
    )
    cat.register(
        "ppt_add_comment",
        slides.tool_add_comment,
        category="comments",
        description="Add an OOXML slide comment with exact XY coordinates on both Mac & Windows.",
        mutating=True,
    )
    cat.register(
        "ppt_list_comments",
        slides.tool_list_comments,
        category="comments",
        description="List comments on a slide.",
        mutating=False,
    )
    cat.register(
        "ppt_delete_comment",
        slides.tool_delete_comment,
        category="comments",
        description="Delete a comment by index.",
        mutating=True,
    )

    # Semantic High-Level Slide Builders
    cat.register(
        "ppt_build_hero_slide",
        semantic.build_hero_slide,
        category="semantic",
        description="Build a polished cover/hero slide in 1 call.",
        mutating=True,
    )
    cat.register(
        "ppt_build_kpi_slide",
        semantic.build_kpi_slide,
        category="semantic",
        description="Build a KPI metrics row slide in 1 call.",
        mutating=True,
    )
    cat.register(
        "ppt_build_cards_slide",
        semantic.build_cards_slide,
        category="semantic",
        description="Build a responsive grid of flat cards slide in 1 call.",
        mutating=True,
    )
    cat.register(
        "ppt_build_two_column_slide",
        semantic.build_two_column_slide,
        category="semantic",
        description="Build a balanced two-column comparison slide in 1 call.",
        mutating=True,
    )
    cat.register(
        "ppt_build_timeline_slide",
        semantic.build_timeline_slide,
        category="semantic",
        description="Build a horizontal roadmap/timeline slide in 1 call.",
        mutating=True,
    )
    cat.register(
        "ppt_build_chart_slide",
        semantic.build_chart_slide,
        category="semantic",
        description="Build a slide with a native editable chart and optional takeaway callout.",
        mutating=True,
    )
    cat.register(
        "ppt_build_table_slide",
        semantic.build_table_slide,
        category="semantic",
        description="Build a slide with a clean striped table.",
        mutating=True,
    )
    cat.register(
        "ppt_build_quote_slide",
        semantic.build_quote_slide,
        category="semantic",
        description="Build an editorial pull-quote slide.",
        mutating=True,
    )

    # Granular Shapes, Text, Effects, Icons, Charts & Tables
    cat.register(
        "ppt_add_textbox",
        shapes.add_textbox,
        category="shapes",
        description="Add a formatted textbox with inline markup (<b>, <i>, <u>, <color=#HEX|slot>), font checking, and Unicode safety.",
        mutating=True,
    )
    cat.register(
        "ppt_add_shape",
        shapes.add_shape,
        category="shapes",
        description="Add a shape with solid/gradient fill, line, corner radius, rotation, shadow, and text.",
        mutating=True,
    )
    cat.register(
        "ppt_add_line",
        shapes.add_line,
        category="shapes",
        description="Add a straight connector line with optional dash_style and arrowheads (arrow_start, arrow_end).",
        mutating=True,
    )
    cat.register(
        "ppt_add_picture",
        shapes.add_picture,
        category="shapes",
        description="Insert a local image with optional alt text.",
        mutating=True,
    )
    cat.register(
        "ppt_add_icon",
        shapes.add_icon,
        category="icons",
        description="Insert a Google Material Symbols icon with theme color.",
        mutating=True,
    )
    cat.register(
        "ppt_search_icons",
        search_icons,
        category="icons",
        description="Search Google Material Symbols icons by keyword.",
        mutating=False,
    )
    cat.register(
        "ppt_list_shapes",
        shapes.list_shapes,
        category="shapes",
        description="List shapes on a slide with coordinates, text previews, and custom tags.",
        mutating=False,
    )
    cat.register(
        "ppt_update_shape",
        shapes.update_shape,
        category="shapes",
        description="Move, resize, rotate, recolor, retext, or set alt text on a shape.",
        mutating=True,
    )
    cat.register(
        "ppt_delete_shape",
        shapes.delete_shape,
        category="shapes",
        description="Delete a shape by name or ID.",
        mutating=True,
    )
    cat.register(
        "ppt_apply_effect",
        shapes.apply_effect,
        category="effects",
        description="Apply shadow, inner_shadow, glow, reflection, or soft_edge effect.",
        mutating=True,
    )
    cat.register(
        "ppt_tag_shape",
        shapes.tag_shape,
        category="tags",
        description="Attach custom XML key/value tag to a shape (Mac & Win, no VBA).",
        mutating=True,
    )
    cat.register(
        "ppt_add_chart",
        charts.add_chart,
        category="charts",
        description="Add a native editable chart (column, bar, line, line_plain, area, area_stacked, pie, doughnut, scatter, scatter_lines, bubble) without Excel.",
        mutating=True,
    )
    cat.register(
        "ppt_update_chart_data",
        charts.update_chart_data,
        category="charts",
        description="Replace an existing chart's data in place without Excel.",
        mutating=True,
    )
    cat.register(
        "ppt_add_table",
        tables.add_table,
        category="tables",
        description="Add a styled table with header and alternating rows.",
        mutating=True,
    )
    cat.register(
        "ppt_update_table_cell",
        tables.update_table_cell,
        category="tables",
        description="Update text, colors, bold, or font size on a single table cell.",
        mutating=True,
    )
    cat.register(
        "ppt_merge_table_cells",
        tables.merge_table_cells,
        category="tables",
        description="Merge a rectangular range of table cells.",
        mutating=True,
    )

    # Rich Text, Hyperlinks, Sections & Layout Ops
    cat.register(
        "ppt_find_and_replace",
        text_ops.find_and_replace,
        category="text",
        description="Find and replace text across a slide or deck (including groups) preserving formatting.",
        mutating=True,
    )
    cat.register(
        "ppt_format_text_run",
        text_ops.format_text_run,
        category="text",
        description="Format a specific text run (bold, italic, underline, font, size, color, spacing, hyperlink).",
        mutating=True,
    )
    cat.register(
        "ppt_set_paragraph_style",
        text_ops.set_paragraph_style,
        category="text",
        description="Update bullets, spacing, or RTL direction on one or all paragraphs.",
        mutating=True,
    )
    cat.register(
        "ppt_add_hyperlink",
        add_hyperlink,
        category="hyperlinks",
        description="Attach a clickable URL or mailto hyperlink to a shape.",
        mutating=True,
    )
    cat.register(
        "ppt_get_hyperlinks",
        get_hyperlinks,
        category="hyperlinks",
        description="List all shape and text hyperlinks on a slide.",
        mutating=False,
    )
    cat.register(
        "ppt_remove_hyperlink",
        remove_hyperlink,
        category="hyperlinks",
        description="Remove a hyperlink from a shape.",
        mutating=True,
    )
    cat.register(
        "ppt_add_section",
        add_section,
        category="sections",
        description="Create a named OOXML presentation section grouping slides.",
        mutating=True,
    )
    cat.register(
        "ppt_list_sections",
        list_sections,
        category="sections",
        description="List presentation sections and their slide indices.",
        mutating=False,
    )
    cat.register(
        "ppt_align_shapes",
        layout_ops.align_shapes,
        category="layout",
        description="Align 2+ shapes (left, right, center, top, bottom, middle).",
        mutating=True,
    )
    cat.register(
        "ppt_distribute_shapes",
        layout_ops.distribute_shapes,
        category="layout",
        description="Evenly distribute 3+ shapes horizontally or vertically.",
        mutating=True,
    )
    cat.register(
        "ppt_set_z_order",
        layout_ops.set_z_order,
        category="layout",
        description="Move a shape to front or back of stacking order.",
        mutating=True,
    )
    cat.register(
        "ppt_duplicate_shape",
        layout_ops.duplicate_shape,
        category="layout",
        description="Duplicate a shape on the same slide with an offset.",
        mutating=True,
    )

    # QA, Compatibility, Capabilities & Rendering
    cat.register(
        "ppt_check_layout",
        check_layout,
        category="qa",
        description="Run font-metrics layout & typography QA (off-slide, overflow, overlap, contrast, widows, font drift).",
        mutating=False,
    )
    cat.register(
        "ppt_auto_fix_layout",
        auto_fix_layout,
        category="qa",
        description="Automatically fix off-slide bounds and text overflow issues in place.",
        mutating=True,
    )
    cat.register(
        "ppt_list_safe_fonts",
        lambda: {"fonts": list_safe_fonts()},
        category="qa",
        description="List cross-platform safe fonts for macOS and Windows.",
        mutating=False,
    )
    cat.register(
        "ppt_get_capabilities",
        detect_capabilities,
        category="system",
        description="Inspect OS, active visual renderer, and optional extras.",
        mutating=False,
    )
    cat.register(
        "ppt_render_wireframe_svg",
        render_slide_wireframe_svg,
        category="render",
        description="Render an instant zero-dependency SVG wireframe preview of a slide.",
        mutating=False,
    )
    cat.register(
        "ppt_render_deck_pngs",
        render_deck_pngs,
        category="render",
        description="Render all slides to PNG via LibreOffice headless + PyMuPDF (if installed).",
        mutating=False,
    )
    cat.register(
        "ppt_render_auto",
        render_deck_auto,
        category="render",
        description="Auto-select best installed renderer (Win PowerPoint COM -> Mac PowerPoint AE -> LibreOffice -> Wireframe SVG).",
        mutating=False,
    )
    cat.register(
        "ppt_render_native_mac",
        render_deck_mac_powerpoint,
        category="render",
        description="Export slides using Microsoft PowerPoint for Mac Apple Events (optional, no VBA).",
        mutating=False,
    )
    cat.register(
        "ppt_render_native_win",
        render_deck_win_powerpoint,
        category="render",
        description="Export slides using Microsoft PowerPoint COM on Windows (optional).",
        mutating=False,
    )

    if get_config().skills_enabled:

        def read_skill(name: str | None = None) -> dict[str, Any]:
            """List bundled design/storytelling guides or read one by name."""
            skills_dir = Path(__file__).parent / "skills"
            available = sorted(
                p.name for p in skills_dir.iterdir() if p.is_dir() and (p / "SKILL.md").exists()
            )
            if not name:
                return {"skills": available}
            if name not in available:
                return {"error": f"Unknown skill {name!r}.", "available": available}
            return {
                "name": name,
                "content": (skills_dir / name / "SKILL.md").read_text(encoding="utf-8"),
            }

        cat.register(
            "ppt_read_skill",
            read_skill,
            category="skills",
            description="List or read bundled slide-design and deck-storytelling guides.",
            mutating=False,
        )

    return cat


def create_server() -> _MCPServer:
    cfg = get_config()
    mcp = _MCPServer("slidegen-mcp", instructions=INSTRUCTIONS)
    catalog = build_catalog()

    if cfg.tool_mode == "full":
        for spec in catalog.all_specs():
            mcp.add_tool(spec.fn, name=spec.name, description=spec.description)
    else:

        @mcp.tool()
        def ppt_describe(names: list[str] | None = None) -> dict[str, Any]:
            """List all available tools (when names omitted) or return full schema for named tools."""
            return catalog.describe(names)

        @mcp.tool()
        def ppt_run(tool: str, params: dict[str, Any] | None = None) -> dict[str, Any]:
            """Run one slidegen-mcp tool by name with a params dict."""
            return catalog.run(tool, params)

        @mcp.tool()
        def ppt_run_steps(
            steps: list[dict[str, Any]],
            defaults: dict[str, Any] | None = None,
            start_from: int = 1,
        ) -> dict[str, Any]:
            """Run multiple tools sequentially in one round-trip. Supports $prev.field and $N.field references."""
            return catalog.run_steps(steps, defaults=defaults, start_from=start_from)

    return mcp


def main() -> None:
    server = create_server()
    server.run()


if __name__ == "__main__":
    main()
