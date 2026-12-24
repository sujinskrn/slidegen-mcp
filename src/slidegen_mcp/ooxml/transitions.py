"""OOXML slide transition builder (p:transition)."""

from __future__ import annotations

from typing import Any

from slidegen_mcp.ooxml.namespaces import qn, remove_children, sub_el

SUPPORTED_TRANSITIONS = (
    "none",
    "fade",
    "push",
    "wipe",
    "split",
    "cover",
    "uncover",
    "zoom",
    "cut",
    "morph",
)


def _remove_existing_transitions(sld: Any) -> None:
    """Remove any existing p:transition AND mc:AlternateContent wrapping p:transition (e.g., Morph)."""
    remove_children(sld, "p:transition")
    ac_tag = qn("mc:AlternateContent")
    tr_tag = qn("p:transition")
    for child in list(sld):
        if child.tag == ac_tag and child.find(f".//{tr_tag}") is not None:
            sld.remove(child)


def _insert_before_timing(sld: Any, el: Any) -> None:
    timing = sld.find(qn("p:timing"))
    if timing is not None:
        sld.insert(list(sld).index(timing), el)
    else:
        sld.append(el)


def set_slide_transition(
    slide: Any,
    transition: str = "fade",
    *,
    duration_ms: int = 500,
    direction: str = "l",
    advance_after_ms: int | None = None,
    advance_on_click: bool = True,
) -> dict[str, Any]:
    """Apply a standard ECMA-376 slide transition directly in XML."""
    t = transition.strip().lower()
    if t not in SUPPORTED_TRANSITIONS:
        raise ValueError(
            f"Unsupported transition {transition!r}. Choose from {SUPPORTED_TRANSITIONS}."
        )

    sld = slide._element
    _remove_existing_transitions(sld)
    if t == "none":
        return {"transition": "none"}

    attrs: dict[str, str] = {
        "spd": "fast" if duration_ms <= 350 else "med" if duration_ms <= 750 else "slow",
        "advClick": "1" if advance_on_click else "0",
    }
    if advance_after_ms is not None:
        attrs["advTm"] = str(max(0, int(advance_after_ms)))

    if t == "morph":
        # Office 2015+ Morph uses mc:AlternateContent with explicit nsmap so Requires="p159"
        # always resolves cleanly on macOS PowerPoint, Windows PowerPoint, and Keynote.
        from lxml import etree

        from slidegen_mcp.ooxml.namespaces import NS

        ac = etree.Element(
            qn("mc:AlternateContent"),
            nsmap={"mc": NS["mc"], "p14": NS["p14"], "p159": NS["p159"]},
        )
        choice = sub_el(ac, "mc:Choice", Requires="p159")
        tr_m = sub_el(choice, "p:transition", **attrs, **{f"{{{NS['p14']}}}dur": str(duration_ms)})
        sub_el(tr_m, "p159:morph", option="byObject")
        fb = sub_el(ac, "mc:Fallback")
        tr_fb = sub_el(fb, "p:transition", **attrs)
        sub_el(tr_fb, "p:fade")
        _insert_before_timing(sld, ac)
        return {"transition": "morph", "duration_ms": duration_ms, "fallback": "fade"}

    from lxml import etree

    tr = etree.Element(qn("p:transition"), **attrs)
    _insert_before_timing(sld, tr)

    if t == "fade":
        sub_el(tr, "p:fade", thruBlk="0")
    elif t == "cut":
        sub_el(tr, "p:cut", thruBlk="0")
    elif t == "push":
        sub_el(tr, "p:push", dir=direction)
    elif t == "wipe":
        sub_el(tr, "p:wipe", dir=direction)
    elif t == "split":
        sub_el(tr, "p:split", orient="horz" if direction in ("u", "d") else "vert", dir="out")
    elif t == "cover":
        sub_el(tr, "p:cover", dir=direction)
    elif t == "uncover":
        sub_el(tr, "p:uncover", dir=direction)
    elif t == "zoom":
        sub_el(tr, "p:zoom", dir="in")

    return {"transition": t, "duration_ms": duration_ms, "direction": direction}
