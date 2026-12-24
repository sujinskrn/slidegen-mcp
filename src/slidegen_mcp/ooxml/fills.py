"""OOXML fill helpers: solid, multi-stop linear/radial gradients, and slide backgrounds."""

from __future__ import annotations

from typing import Any

from slidegen_mcp.core.colors import normalize_hex, resolve_color
from slidegen_mcp.ooxml.namespaces import qn, remove_children, sub_el


def _clear_fills(sp_pr: Any) -> None:
    remove_children(sp_pr, "a:noFill", "a:solidFill", "a:gradFill", "a:pattFill", "a:blipFill")


def _insert_fill_element(sp_pr: Any, fill_el: Any) -> None:
    """Insert a fill element in strict ECMA-376 CT_ShapeProperties order (before a:ln / a:effectLst)."""
    after_tags = {
        qn("a:ln"),
        qn("a:effectLst"),
        qn("a:effectDag"),
        qn("a:scene3d"),
        qn("a:sp3d"),
        qn("a:extLst"),
    }
    for idx, child in enumerate(list(sp_pr)):
        if child.tag in after_tags:
            sp_pr.insert(idx, fill_el)
            return
    sp_pr.append(fill_el)


def apply_solid_fill(
    shape: Any,
    color: str,
    *,
    alpha: float | None = None,
    theme_colors: dict[str, str] | None = None,
) -> str:
    """Set solid fill with optional opacity (0.0 transparent .. 1.0 opaque)."""
    from lxml import etree

    hex_val, _ = resolve_color(color, theme_colors)
    sp_pr = shape._element.spPr
    _clear_fills(sp_pr)
    solid = etree.Element(qn("a:solidFill"))
    srgb = sub_el(solid, "a:srgbClr", val=hex_val[1:])
    if alpha is not None:
        clamped = max(0.0, min(1.0, float(alpha)))
        sub_el(srgb, "a:alpha", val=str(round(clamped * 100000)))
    _insert_fill_element(sp_pr, solid)
    return hex_val


def apply_no_fill(shape: Any) -> None:
    from lxml import etree

    sp_pr = shape._element.spPr
    _clear_fills(sp_pr)
    _insert_fill_element(sp_pr, etree.Element(qn("a:noFill")))


def apply_gradient_fill(
    sp_pr: Any,
    stops: list[dict[str, Any]],
    *,
    angle_deg: float = 135.0,
    gradient_type: str = "linear",
    theme_colors: dict[str, str] | None = None,
) -> list[dict[str, Any]]:
    """Apply a multi-stop OOXML gradient fill to any spPr element.

    Each stop: {"pos": 0.0..1.0, "color": "#RRGGBB" or theme slot, "alpha": optional 0..1}.
    """
    from lxml import etree

    if len(stops) < 2:
        raise ValueError("Gradient fill requires at least 2 color stops.")
    _clear_fills(sp_pr)
    grad = etree.Element(qn("a:gradFill"), flip="none", rotWithShape="1")
    gs_lst = sub_el(grad, "a:gsLst")

    resolved_stops: list[dict[str, Any]] = []
    for st in sorted(stops, key=lambda s: float(s.get("pos", 0.0))):
        pos = max(0.0, min(1.0, float(st["pos"])))
        hex_val, _ = resolve_color(st["color"], theme_colors)
        gs = sub_el(gs_lst, "a:gs", pos=str(round(pos * 100000)))
        srgb = sub_el(gs, "a:srgbClr", val=hex_val[1:])
        alpha = st.get("alpha")
        if alpha is not None:
            sub_el(srgb, "a:alpha", val=str(round(max(0.0, min(1.0, float(alpha))) * 100000)))
        resolved_stops.append({"pos": pos, "color": hex_val, "alpha": alpha})

    if gradient_type.lower() == "radial":
        path = sub_el(grad, "a:path", path="circle")
        sub_el(path, "a:fillToRect", l="50000", t="50000", r="50000", b="50000")
    else:
        ang = round((angle_deg % 360.0) * 60000)
        sub_el(grad, "a:lin", ang=str(ang), scaled="1")
    _insert_fill_element(sp_pr, grad)
    return resolved_stops


def apply_slide_background_solid(
    slide: Any,
    color: str,
    theme_colors: dict[str, str] | None = None,
) -> str:
    hex_val, _ = resolve_color(color, theme_colors)
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = _rgb(hex_val)
    return hex_val


def apply_slide_background_gradient(
    slide: Any,
    stops: list[dict[str, Any]],
    *,
    angle_deg: float = 135.0,
    gradient_type: str = "linear",
    theme_colors: dict[str, str] | None = None,
) -> list[dict[str, Any]]:
    c_sld = slide._element.find(qn("p:cSld"))
    bg = c_sld.find(qn("p:bg"))
    if bg is None:
        bg = sub_el(c_sld, "p:bg")
        # p:bg must appear before p:spTree
        sp_tree = c_sld.find(qn("p:spTree"))
        if sp_tree is not None:
            c_sld.remove(bg)
            c_sld.insert(list(c_sld).index(sp_tree), bg)
    remove_children(bg, "p:bgPr", "p:bgRef")
    bg_pr = sub_el(bg, "p:bgPr")
    stops = apply_gradient_fill(
        bg_pr,
        stops,
        angle_deg=angle_deg,
        gradient_type=gradient_type,
        theme_colors=theme_colors,
    )
    sub_el(bg_pr, "a:effectLst")
    return stops


def _rgb(hex_val: str):
    from slidegen_mcp.core.colors import hex_to_rgbcolor

    return hex_to_rgbcolor(normalize_hex(hex_val))
