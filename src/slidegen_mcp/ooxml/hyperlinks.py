"""OOXML hyperlink helpers for shapes and text runs (Mac & Windows compatible)."""

from __future__ import annotations

import contextlib
from typing import Any

from slidegen_mcp.builders.slides import find_shape, get_slide
from slidegen_mcp.core.store import STORE


def add_hyperlink(
    slide_index: int,
    shape_name: str,
    url: str,
    *,
    tooltip: str | None = None,
    deck_id: str | None = None,
) -> dict[str, Any]:
    """Attach a clickable hyperlink (URL or mailto:) to a shape."""
    session = STORE.get(deck_id)
    with session.lock:
        slide = get_slide(session, slide_index)
        sh = find_shape(slide, shape_name, slide_index)
        session.snapshot()
        sh.click_action.hyperlink.address = url
        if tooltip:
            # Set tooltip on hlinkClick element directly
            c_nv = sh._element.find(
                ".//{http://schemas.openxmlformats.org/presentationml/2006/main}cNvPr"
            )
            if c_nv is not None:
                hl = c_nv.find("{http://schemas.openxmlformats.org/drawingml/2006/main}hlinkClick")
                if hl is not None:
                    hl.set("tooltip", tooltip)
        return {"shape_name": sh.name, "url": url, "tooltip": tooltip}


def get_hyperlinks(slide_index: int, *, deck_id: str | None = None) -> dict[str, Any]:
    session = STORE.get(deck_id)
    slide = get_slide(session, slide_index)
    out: list[dict[str, Any]] = []
    for sh in slide.shapes:
        with contextlib.suppress(AttributeError, KeyError, TypeError, ValueError):
            addr = sh.click_action.hyperlink.address
            if addr:
                out.append({"shape_name": sh.name, "scope": "shape", "url": addr})
        if sh.has_text_frame:
            for p_idx, p in enumerate(sh.text_frame.paragraphs):
                for r_idx, r in enumerate(p.runs):
                    with contextlib.suppress(AttributeError, KeyError, TypeError, ValueError):
                        if r.hyperlink and r.hyperlink.address:
                            out.append(
                                {
                                    "shape_name": sh.name,
                                    "scope": f"p{p_idx}.r{r_idx}",
                                    "text": r.text,
                                    "url": r.hyperlink.address,
                                }
                            )
    return {"slide_index": slide_index, "hyperlinks": out}


def remove_hyperlink(
    slide_index: int, shape_name: str, *, deck_id: str | None = None
) -> dict[str, Any]:
    session = STORE.get(deck_id)
    with session.lock:
        slide = get_slide(session, slide_index)
        sh = find_shape(slide, shape_name, slide_index)
        session.snapshot()
        sh.click_action.hyperlink.address = None
        return {"shape_name": sh.name, "removed": True}
