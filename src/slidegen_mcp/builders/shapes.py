"""Granular shape, textbox, picture, line, effect, tag, align, and distribute tools."""

from __future__ import annotations

from pathlib import Path
from typing import Any

from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.util import Inches, Pt

from slidegen_mcp.builders.slides import find_shape, get_slide
from slidegen_mcp.config import get_config
from slidegen_mcp.core.colors import apply_color_format
from slidegen_mcp.core.fonts import check_font_compatibility
from slidegen_mcp.core.store import STORE
from slidegen_mcp.ooxml.effects import apply_glow, apply_reflection, apply_shadow, apply_soft_edge
from slidegen_mcp.ooxml.fills import apply_gradient_fill, apply_no_fill, apply_solid_fill
from slidegen_mcp.ooxml.icons import add_svg_icon_to_slide
from slidegen_mcp.ooxml.tags import get_shape_tags, set_shape_tag
from slidegen_mcp.ooxml.text import apply_text_content

SHAPE_MAP: dict[str, MSO_SHAPE] = {
    "rectangle": MSO_SHAPE.RECTANGLE,
    "rounded_rectangle": MSO_SHAPE.ROUNDED_RECTANGLE,
    "oval": MSO_SHAPE.OVAL,
    "circle": MSO_SHAPE.OVAL,
    "triangle": MSO_SHAPE.ISOSCELES_TRIANGLE,
    "right_triangle": MSO_SHAPE.RIGHT_TRIANGLE,
    "diamond": MSO_SHAPE.DIAMOND,
    "pentagon": MSO_SHAPE.PENTAGON,
    "hexagon": MSO_SHAPE.HEXAGON,
    "octagon": MSO_SHAPE.OCTAGON,
    "chevron": MSO_SHAPE.CHEVRON,
    "home_plate": MSO_SHAPE.PENTAGON,
    "right_arrow": MSO_SHAPE.RIGHT_ARROW,
    "left_arrow": MSO_SHAPE.LEFT_ARROW,
    "up_arrow": MSO_SHAPE.UP_ARROW,
    "down_arrow": MSO_SHAPE.DOWN_ARROW,
    "star": MSO_SHAPE.STAR_5_POINT,
    "callout": MSO_SHAPE.ROUNDED_RECTANGULAR_CALLOUT,
    "cloud": MSO_SHAPE.CLOUD,
    "parallelogram": MSO_SHAPE.PARALLELOGRAM,
    "trapezoid": MSO_SHAPE.TRAPEZOID,
    "pill": MSO_SHAPE.ROUNDED_RECTANGLE,
}


def add_textbox(
    slide_index: int,
    text: str,
    left_in: float,
    top_in: float,
    width_in: float,
    height_in: float,
    *,
    font_name: str | None = None,
    font_size_pt: float = 16.0,
    color: str = "dk1",
    bold: bool = False,
    italic: bool = False,
    align: str = "left",
    vertical_anchor: str = "top",
    auto_size: str = "none",
    line_spacing: float | None = 1.2,
    letter_spacing_pt: float | None = None,
    bullets: bool = False,
    rtl: bool = False,
    name: str | None = None,
    deck_id: str | None = None,
) -> dict[str, Any]:
    session = STORE.get(deck_id)
    cfg = get_config()
    chosen_font = font_name or session.default_font
    fc = check_font_compatibility(chosen_font, auto_substitute=cfg.auto_font_substitute)

    with session.lock:
        slide = get_slide(session, slide_index)
        session.snapshot()
        tb = slide.shapes.add_textbox(
            Inches(left_in), Inches(top_in), Inches(width_in), Inches(height_in)
        )
        if name:
            tb.name = name
        apply_text_content(
            tb.text_frame,
            text,
            font_name=fc["font"],
            font_size_pt=font_size_pt,
            color=color,
            bold=bold,
            italic=italic,
            align=align,
            vertical_anchor=vertical_anchor,
            auto_size=auto_size,
            line_spacing=line_spacing,
            letter_spacing_pt=letter_spacing_pt,
            bullets=bullets,
            rtl=rtl,
            margin_pt=(4, 2, 4, 2),
            theme_colors=session.theme_colors,
        )
        res: dict[str, Any] = {
            "shape_name": tb.name,
            "shape_id": tb.shape_id,
            "slide_index": slide_index,
            "font_used": fc["font"],
        }
        if fc["warning"] and cfg.font_warnings:
            res["warnings"] = [fc["warning"]]
        return res


def add_shape(
    slide_index: int,
    shape_type: str,
    left_in: float,
    top_in: float,
    width_in: float,
    height_in: float,
    *,
    fill_color: str | None = "accent1",
    fill_alpha: float | None = None,
    gradient_stops: list[dict[str, Any]] | None = None,
    gradient_angle_deg: float = 135.0,
    line_color: str | None = None,
    line_width_pt: float = 1.0,
    corner_radius: float | None = None,
    rotation: float = 0.0,
    shadow: bool = False,
    text: str | None = None,
    font_name: str | None = None,
    font_size_pt: float = 14.0,
    text_color: str = "lt1",
    bold: bool = False,
    align: str = "center",
    vertical_anchor: str = "middle",
    name: str | None = None,
    deck_id: str | None = None,
) -> dict[str, Any]:
    session = STORE.get(deck_id)
    mso = SHAPE_MAP.get(shape_type.strip().lower(), MSO_SHAPE.RECTANGLE)
    with session.lock:
        slide = get_slide(session, slide_index)
        session.snapshot()
        sh = slide.shapes.add_shape(
            mso, Inches(left_in), Inches(top_in), Inches(width_in), Inches(height_in)
        )
        if name:
            sh.name = name
        if gradient_stops:
            apply_gradient_fill(
                sh._element.spPr,
                gradient_stops,
                angle_deg=gradient_angle_deg,
                theme_colors=session.theme_colors,
            )
        elif fill_color is None or fill_color.lower() == "none":
            apply_no_fill(sh)
        else:
            apply_solid_fill(sh, fill_color, alpha=fill_alpha, theme_colors=session.theme_colors)

        if line_color is None or line_color.lower() == "none":
            sh.line.fill.background()
        else:
            sh.line.fill.solid()
            apply_color_format(sh.line.color, line_color, session.theme_colors)
            sh.line.width = Pt(line_width_pt)

        if corner_radius is not None and len(sh.adjustments) > 0:
            sh.adjustments[0] = max(0.0, min(0.5, float(corner_radius)))
        if rotation:
            sh.rotation = rotation
        if shadow:
            apply_shadow(sh, theme_colors=session.theme_colors)
        if text:
            apply_text_content(
                sh.text_frame,
                text,
                font_name=font_name or session.default_font,
                font_size_pt=font_size_pt,
                color=text_color,
                bold=bold,
                align=align,
                vertical_anchor=vertical_anchor,
                margin_pt=(8, 6, 8, 6),
                theme_colors=session.theme_colors,
            )
        return {
            "shape_name": sh.name,
            "shape_id": sh.shape_id,
            "slide_index": slide_index,
            "shape_type": shape_type,
        }


_DASH_MAP = {
    "solid": None,
    "dash": "dash",
    "dot": "dot",
    "dash_dot": "dashDot",
    "long_dash": "lgDash",
    "sys_dot": "sysDot",
}
_ARROW_TYPES = {"none", "triangle", "stealth", "diamond", "oval", "arrow"}


def add_line(
    slide_index: int,
    x1_in: float,
    y1_in: float,
    x2_in: float,
    y2_in: float,
    *,
    color: str = "accent1",
    width_pt: float = 1.5,
    dash_style: str = "solid",
    arrow_start: str | None = None,
    arrow_end: str | None = None,
    name: str | None = None,
    deck_id: str | None = None,
) -> dict[str, Any]:
    """Add a straight connector line with optional dash style and OOXML arrowheads."""
    from slidegen_mcp.ooxml.namespaces import qn, sub_el

    session = STORE.get(deck_id)
    with session.lock:
        slide = get_slide(session, slide_index)
        session.snapshot()
        conn = slide.shapes.add_connector(
            MSO_CONNECTOR.STRAIGHT, Inches(x1_in), Inches(y1_in), Inches(x2_in), Inches(y2_in)
        )
        if name:
            conn.name = name
        conn.line.fill.solid()
        apply_color_format(conn.line.color, color, session.theme_colors)
        conn.line.width = Pt(width_pt)
        ln = conn._element.spPr.find(qn("a:ln"))
        if ln is not None:
            prst_dash = _DASH_MAP.get(dash_style.strip().lower())
            if prst_dash:
                sub_el(ln, "a:prstDash", val=prst_dash)
            if (
                arrow_start
                and arrow_start.lower() in _ARROW_TYPES
                and arrow_start.lower() != "none"
            ):
                sub_el(ln, "a:headEnd", type=arrow_start.lower(), w="med", len="med")
            if arrow_end and arrow_end.lower() in _ARROW_TYPES and arrow_end.lower() != "none":
                sub_el(ln, "a:tailEnd", type=arrow_end.lower(), w="med", len="med")
        return {
            "shape_name": conn.name,
            "shape_id": conn.shape_id,
            "slide_index": slide_index,
            "dash_style": dash_style,
            "arrow_start": arrow_start,
            "arrow_end": arrow_end,
        }


def add_picture(
    slide_index: int,
    image_path: str,
    left_in: float,
    top_in: float,
    *,
    width_in: float | None = None,
    height_in: float | None = None,
    alt_text: str | None = None,
    deck_id: str | None = None,
) -> dict[str, Any]:
    session = STORE.get(deck_id)
    p = Path(image_path).expanduser().resolve()
    if not p.exists():
        raise FileNotFoundError(f"Image not found: {p}")
    with session.lock:
        slide = get_slide(session, slide_index)
        session.snapshot()
        kwargs: dict[str, Any] = {}
        if width_in is not None:
            kwargs["width"] = Inches(width_in)
        if height_in is not None:
            kwargs["height"] = Inches(height_in)
        pic = slide.shapes.add_picture(str(p), Inches(left_in), Inches(top_in), **kwargs)
        if alt_text:
            pic._element.nvPicPr.cNvPr.set("descr", alt_text)
        return {"shape_name": pic.name, "shape_id": pic.shape_id, "slide_index": slide_index}


def add_icon(
    slide_index: int,
    icon_name: str,
    left_in: float,
    top_in: float,
    size_in: float = 0.55,
    *,
    color: str = "accent1",
    style: str = "outlined",
    filled: bool = False,
    alt_text: str | None = None,
    deck_id: str | None = None,
) -> dict[str, Any]:
    session = STORE.get(deck_id)
    with session.lock:
        slide = get_slide(session, slide_index)
        session.snapshot()
        return add_svg_icon_to_slide(
            slide,
            icon_name,
            left_in,
            top_in,
            size_in,
            color=color,
            style=style,
            filled=filled,
            alt_text=alt_text,
            theme_colors=session.theme_colors,
        )


def list_shapes(slide_index: int, *, deck_id: str | None = None) -> dict[str, Any]:
    session = STORE.get(deck_id)
    slide = get_slide(session, slide_index)
    shapes = []
    for sh in slide.shapes:
        item: dict[str, Any] = {
            "name": sh.name,
            "shape_id": sh.shape_id,
            "type": str(sh.shape_type),
            "left_in": round(sh.left.inches, 3),
            "top_in": round(sh.top.inches, 3),
            "width_in": round(sh.width.inches, 3),
            "height_in": round(sh.height.inches, 3),
        }
        if sh.has_text_frame:
            item["text_preview"] = sh.text_frame.text.strip()[:80]
        tags = get_shape_tags(sh)
        if tags:
            item["tags"] = tags
        shapes.append(item)
    return {"slide_index": slide_index, "shapes": shapes}


def update_shape(
    slide_index: int,
    shape_name: str,
    *,
    left_in: float | None = None,
    top_in: float | None = None,
    width_in: float | None = None,
    height_in: float | None = None,
    rotation: float | None = None,
    fill_color: str | None = None,
    text: str | None = None,
    alt_text: str | None = None,
    deck_id: str | None = None,
) -> dict[str, Any]:
    session = STORE.get(deck_id)
    with session.lock:
        slide = get_slide(session, slide_index)
        sh = find_shape(slide, shape_name, slide_index)
        session.snapshot()
        if left_in is not None:
            sh.left = Inches(left_in)
        if top_in is not None:
            sh.top = Inches(top_in)
        if width_in is not None:
            sh.width = Inches(width_in)
        if height_in is not None:
            sh.height = Inches(height_in)
        if rotation is not None:
            sh.rotation = rotation
        if fill_color is not None:
            if fill_color.lower() == "none":
                apply_no_fill(sh)
            else:
                apply_solid_fill(sh, fill_color, theme_colors=session.theme_colors)
        if text is not None and sh.has_text_frame:
            sh.text_frame.text = text
        if alt_text is not None:
            c_nv = sh._element.find(
                ".//{http://schemas.openxmlformats.org/presentationml/2006/main}cNvPr"
            )
            if c_nv is not None:
                c_nv.set("descr", alt_text)
        return {"updated": sh.name, "shape_id": sh.shape_id}


def delete_shape(
    slide_index: int, shape_name: str, *, deck_id: str | None = None
) -> dict[str, Any]:
    session = STORE.get(deck_id)
    with session.lock:
        slide = get_slide(session, slide_index)
        sh = find_shape(slide, shape_name, slide_index)
        session.snapshot()
        slide.shapes._spTree.remove(sh._element)
        return {"deleted": shape_name}


def apply_effect(
    slide_index: int,
    shape_name: str,
    effect: str,
    *,
    color: str = "#000000",
    opacity: float = 0.25,
    radius_pt: float = 8.0,
    distance_pt: float = 4.0,
    deck_id: str | None = None,
) -> dict[str, Any]:
    session = STORE.get(deck_id)
    with session.lock:
        slide = get_slide(session, slide_index)
        sh = find_shape(slide, shape_name, slide_index)
        session.snapshot()
        e = effect.lower().strip()
        if e == "shadow":
            return apply_shadow(
                sh,
                color=color,
                opacity=opacity,
                blur_pt=radius_pt,
                distance_pt=distance_pt,
                theme_colors=session.theme_colors,
            )
        if e == "inner_shadow":
            return apply_shadow(
                sh,
                color=color,
                opacity=opacity,
                blur_pt=radius_pt,
                distance_pt=distance_pt,
                inner=True,
                theme_colors=session.theme_colors,
            )
        if e == "glow":
            return apply_glow(
                sh,
                color=color,
                radius_pt=radius_pt,
                opacity=opacity,
                theme_colors=session.theme_colors,
            )
        if e == "reflection":
            return apply_reflection(
                sh, blur_pt=radius_pt / 8.0, start_opacity=opacity, distance_pt=distance_pt
            )
        if e == "soft_edge":
            return apply_soft_edge(sh, radius_pt=radius_pt)
        raise ValueError(
            f"Unsupported effect {effect!r}. Use shadow, inner_shadow, glow, reflection, or soft_edge."
        )


def tag_shape(
    slide_index: int, shape_name: str, key: str, value: str, *, deck_id: str | None = None
) -> dict[str, Any]:
    session = STORE.get(deck_id)
    with session.lock:
        slide = get_slide(session, slide_index)
        sh = find_shape(slide, shape_name, slide_index)
        session.snapshot()
        return {"shape_name": sh.name, "tag": set_shape_tag(sh, key, value)}
