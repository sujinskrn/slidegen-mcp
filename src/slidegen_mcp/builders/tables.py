"""Clean styled PowerPoint tables built in pure OOXML."""

from __future__ import annotations

from typing import Any

from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from slidegen_mcp.builders.slides import get_slide
from slidegen_mcp.core.colors import hex_to_rgbcolor, resolve_color
from slidegen_mcp.core.store import STORE
from slidegen_mcp.ooxml.text import set_run_fonts


def add_table_impl(
    slide_index: int,
    rows: list[list[str]],
    left_in: float,
    top_in: float,
    width_in: float,
    height_in: float,
    *,
    header_bg: str = "dk2",
    header_fg: str = "lt1",
    stripe_bg: str = "lt2",
    text_color: str = "dk1",
    font_name: str | None = None,
    font_size_pt: float = 11.0,
    has_header: bool = True,
    deck_id: str | None = None,
    take_snapshot: bool = True,
) -> dict[str, Any]:
    if not rows or not rows[0]:
        raise ValueError("Table requires non-empty rows and columns.")
    n_rows = len(rows)
    n_cols = max(len(r) for r in rows)

    session = STORE.get(deck_id)
    chosen_font = font_name or session.default_font
    hdr_bg_hex, _ = resolve_color(header_bg, session.theme_colors)
    hdr_fg_hex, _ = resolve_color(header_fg, session.theme_colors)
    stripe_hex, _ = resolve_color(stripe_bg, session.theme_colors)
    txt_hex, _ = resolve_color(text_color, session.theme_colors)

    with session.lock:
        slide = get_slide(session, slide_index)
        if take_snapshot:
            session.snapshot()
        gf = slide.shapes.add_table(
            n_rows, n_cols, Inches(left_in), Inches(top_in), Inches(width_in), Inches(height_in)
        )
        tbl = gf.table

        for r_idx, row_vals in enumerate(rows):
            for c_idx in range(n_cols):
                cell = tbl.cell(r_idx, c_idx)
                val = str(row_vals[c_idx]) if c_idx < len(row_vals) else ""
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                cell.margin_left = Pt(8)
                cell.margin_right = Pt(8)
                cell.margin_top = Pt(5)
                cell.margin_bottom = Pt(5)

                if has_header and r_idx == 0:
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = hex_to_rgbcolor(hdr_bg_hex)
                    fg = hdr_fg_hex
                    is_bold = True
                elif (r_idx % 2 == 0 and has_header) or (r_idx % 2 == 1 and not has_header):
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = hex_to_rgbcolor(stripe_hex)
                    fg = txt_hex
                    is_bold = False
                else:
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = hex_to_rgbcolor("#FFFFFF")
                    fg = txt_hex
                    is_bold = False

                tf = cell.text_frame
                tf.clear()
                p = tf.paragraphs[0]
                p.alignment = PP_ALIGN.LEFT
                run = p.add_run()
                run.text = val
                set_run_fonts(run, chosen_font)
                run.font.size = Pt(font_size_pt)
                run.font.bold = is_bold
                run.font.color.rgb = hex_to_rgbcolor(fg)

        return {"shape_name": gf.name, "shape_id": gf.shape_id, "rows": n_rows, "cols": n_cols}


def add_table(
    slide_index: int,
    rows: list[list[str]],
    left_in: float,
    top_in: float,
    width_in: float,
    height_in: float,
    *,
    header_bg: str = "dk2",
    header_fg: str = "lt1",
    stripe_bg: str = "lt2",
    text_color: str = "dk1",
    font_name: str | None = None,
    font_size_pt: float = 11.0,
    has_header: bool = True,
    deck_id: str | None = None,
) -> dict[str, Any]:
    return add_table_impl(
        slide_index,
        rows,
        left_in,
        top_in,
        width_in,
        height_in,
        header_bg=header_bg,
        header_fg=header_fg,
        stripe_bg=stripe_bg,
        text_color=text_color,
        font_name=font_name,
        font_size_pt=font_size_pt,
        has_header=has_header,
        deck_id=deck_id,
        take_snapshot=True,
    )


def update_table_cell(
    slide_index: int,
    shape_name: str,
    row_index: int,
    col_index: int,
    text: str,
    *,
    bg_color: str | None = None,
    text_color: str | None = None,
    bold: bool | None = None,
    font_size_pt: float | None = None,
    deck_id: str | None = None,
) -> dict[str, Any]:
    """Update a single table cell (0-based row_index and col_index)."""
    from slidegen_mcp.builders.slides import find_shape

    session = STORE.get(deck_id)
    with session.lock:
        slide = get_slide(session, slide_index)
        sh = find_shape(slide, shape_name, slide_index)
        if not sh.has_table:
            raise ValueError(f"Shape '{shape_name}' is not a table.")
        session.snapshot()
        cell = sh.table.cell(row_index, col_index)
        if bg_color is not None:
            hx, _ = resolve_color(bg_color, session.theme_colors)
            cell.fill.solid()
            cell.fill.fore_color.rgb = hex_to_rgbcolor(hx)
        p = cell.text_frame.paragraphs[0]
        if p.runs:
            r = p.runs[0]
            r.text = text
        else:
            r = p.add_run()
            r.text = text
            set_run_fonts(r, session.default_font)
        if text_color is not None:
            hx, _ = resolve_color(text_color, session.theme_colors)
            r.font.color.rgb = hex_to_rgbcolor(hx)
        if bold is not None:
            r.font.bold = bold
        if font_size_pt is not None:
            r.font.size = Pt(font_size_pt)
        return {"shape_name": sh.name, "row": row_index, "col": col_index, "text": text}


def merge_table_cells(
    slide_index: int,
    shape_name: str,
    start_row: int,
    start_col: int,
    end_row: int,
    end_col: int,
    *,
    deck_id: str | None = None,
) -> dict[str, Any]:
    """Merge a rectangular range of table cells (0-based inclusive)."""
    from slidegen_mcp.builders.slides import find_shape

    session = STORE.get(deck_id)
    with session.lock:
        slide = get_slide(session, slide_index)
        sh = find_shape(slide, shape_name, slide_index)
        if not sh.has_table:
            raise ValueError(f"Shape '{shape_name}' is not a table.")
        session.snapshot()
        tbl = sh.table
        tbl.cell(start_row, start_col).merge(tbl.cell(end_row, end_col))
        return {"shape_name": sh.name, "merged": [start_row, start_col, end_row, end_col]}
