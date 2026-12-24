"""OOXML visual effects: outer/inner shadow, glow, reflection, and soft edge."""

from __future__ import annotations

from typing import Any

from slidegen_mcp.core.colors import resolve_color
from slidegen_mcp.ooxml.namespaces import qn, remove_children, sub_el


def _get_effect_lst(shape: Any) -> Any:
    """Return or create a:effectLst in strict ECMA-376 CT_ShapeProperties order."""
    from lxml import etree

    sp_pr = shape._element.spPr
    eff = sp_pr.find(qn("a:effectLst"))
    if eff is not None:
        return eff
    eff = etree.Element(qn("a:effectLst"))
    after_tags = {qn("a:effectDag"), qn("a:scene3d"), qn("a:sp3d"), qn("a:extLst")}
    for idx, child in enumerate(list(sp_pr)):
        if child.tag in after_tags:
            sp_pr.insert(idx, eff)
            return eff
    sp_pr.append(eff)
    return eff


def clear_effects(shape: Any) -> None:
    eff = shape._element.spPr.find(qn("a:effectLst"))
    if eff is not None:
        shape._element.spPr.remove(eff)


def apply_shadow(
    shape: Any,
    *,
    color: str = "#000000",
    opacity: float = 0.22,
    blur_pt: float = 8.0,
    distance_pt: float = 4.0,
    angle_deg: float = 90.0,
    inner: bool = False,
    theme_colors: dict[str, str] | None = None,
) -> dict[str, Any]:
    hex_val, _ = resolve_color(color, theme_colors)
    eff = _get_effect_lst(shape)
    remove_children(eff, "a:outerShdw", "a:innerShdw")

    tag = "a:innerShdw" if inner else "a:outerShdw"
    attrs = {
        "blurRad": str(round(max(0.0, blur_pt) * 12700)),
        "dist": str(round(max(0.0, distance_pt) * 12700)),
        "dir": str(round((angle_deg % 360.0) * 60000)),
    }
    if not inner:
        attrs["algn"] = "t"
        attrs["rotWithShape"] = "0"
    shdw = sub_el(eff, tag, **attrs)
    srgb = sub_el(shdw, "a:srgbClr", val=hex_val[1:])
    sub_el(srgb, "a:alpha", val=str(round(max(0.0, min(1.0, opacity)) * 100000)))
    return {
        "type": "inner" if inner else "outer",
        "color": hex_val,
        "opacity": opacity,
        "blur_pt": blur_pt,
        "distance_pt": distance_pt,
    }


def apply_glow(
    shape: Any,
    *,
    color: str = "accent1",
    radius_pt: float = 8.0,
    opacity: float = 0.55,
    theme_colors: dict[str, str] | None = None,
) -> dict[str, Any]:
    hex_val, _ = resolve_color(color, theme_colors)
    eff = _get_effect_lst(shape)
    remove_children(eff, "a:glow")
    glow = sub_el(eff, "a:glow", rad=str(round(max(0.0, radius_pt) * 12700)))
    srgb = sub_el(glow, "a:srgbClr", val=hex_val[1:])
    sub_el(srgb, "a:alpha", val=str(round(max(0.0, min(1.0, opacity)) * 100000)))
    return {"color": hex_val, "radius_pt": radius_pt, "opacity": opacity}


def apply_reflection(
    shape: Any,
    *,
    blur_pt: float = 0.5,
    start_opacity: float = 0.45,
    distance_pt: float = 0.0,
    end_pos: float = 0.35,
) -> dict[str, Any]:
    eff = _get_effect_lst(shape)
    remove_children(eff, "a:reflection")
    sub_el(
        eff,
        "a:reflection",
        blurRad=str(round(max(0.0, blur_pt) * 12700)),
        stA=str(round(max(0.0, min(1.0, start_opacity)) * 100000)),
        endA="0",
        endPos=str(round(max(0.05, min(1.0, end_pos)) * 100000)),
        dist=str(round(max(0.0, distance_pt) * 12700)),
        dir="5400000",
        sy="-100000",
        algn="bl",
        rotWithShape="0",
    )
    return {"blur_pt": blur_pt, "start_opacity": start_opacity, "end_pos": end_pos}


def apply_soft_edge(shape: Any, *, radius_pt: float = 5.0) -> dict[str, Any]:
    eff = _get_effect_lst(shape)
    remove_children(eff, "a:softEdge")
    sub_el(eff, "a:softEdge", rad=str(round(max(0.0, radius_pt) * 12700)))
    return {"radius_pt": radius_pt}
