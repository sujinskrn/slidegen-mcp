"""Slide management, background, notes, transitions, animations, comments, and Markdown export."""

from __future__ import annotations

from copy import deepcopy
from typing import Any

from slidegen_mcp.core.errors import ShapeNotFoundError, SlideIndexError
from slidegen_mcp.core.store import STORE, DeckSession
from slidegen_mcp.ooxml.animations import add_animation, clear_animations, list_animations
from slidegen_mcp.ooxml.comments import add_comment, delete_comment, list_comments
from slidegen_mcp.ooxml.fills import apply_slide_background_gradient, apply_slide_background_solid
from slidegen_mcp.ooxml.transitions import set_slide_transition


def get_slide(session: DeckSession, slide_index: int) -> Any:
    slides = session.prs.slides
    total = len(slides)
    if slide_index < 1 or slide_index > total:
        raise SlideIndexError(slide_index, total)
    return slides[slide_index - 1]


def find_shape(slide: Any, identifier: str | int, slide_index: int) -> Any:
    ident_str = str(identifier)
    for sh in slide.shapes:
        if sh.name == ident_str or str(sh.shape_id) == ident_str:
            return sh
    raise ShapeNotFoundError(ident_str, slide_index)


def _find_layout(prs: Any, layout_name: str | None, layout_index: int | None):
    if layout_name:
        target = layout_name.strip().lower()
        for lay in prs.slide_layouts:
            if lay.name.strip().lower() == target:
                return lay
        for lay in prs.slide_layouts:
            if target in lay.name.strip().lower():
                return lay
    idx = 6 if layout_index is None else layout_index
    if 0 <= idx < len(prs.slide_layouts):
        return prs.slide_layouts[idx]
    return prs.slide_layouts[min(6, len(prs.slide_layouts) - 1)]


def add_slide(
    *,
    layout_name: str | None = None,
    layout_index: int | None = None,
    background_color: str | None = None,
    notes: str | None = None,
    deck_id: str | None = None,
) -> dict[str, Any]:
    session = STORE.get(deck_id)
    with session.lock:
        session.snapshot()
        layout = _find_layout(session.prs, layout_name, layout_index)
        slide = session.prs.slides.add_slide(layout)
        idx = len(session.prs.slides)
        if background_color:
            apply_slide_background_solid(slide, background_color, session.theme_colors)
        if notes:
            slide.notes_slide.notes_text_frame.text = notes
        return {"slide_index": idx, "layout": layout.name, "slide_count": idx}


def delete_slide(slide_index: int, *, deck_id: str | None = None) -> dict[str, Any]:
    session = STORE.get(deck_id)
    with session.lock:
        get_slide(session, slide_index)
        session.snapshot()
        sld_id_lst = session.prs.slides._sldIdLst
        sld_id = list(sld_id_lst)[slide_index - 1]
        r_id = sld_id.rId
        session.prs.part.drop_rel(r_id)
        sld_id_lst.remove(sld_id)
        return {"deleted": slide_index, "slide_count": len(session.prs.slides)}


def duplicate_slide(slide_index: int, *, deck_id: str | None = None) -> dict[str, Any]:
    session = STORE.get(deck_id)
    with session.lock:
        src = get_slide(session, slide_index)
        session.snapshot()
        dest = session.prs.slides.add_slide(src.slide_layout)
        # Clear default placeholders on dest
        for sh in list(dest.shapes):
            dest.shapes._spTree.remove(sh._element)
        for sh in src.shapes:
            new_el = deepcopy(sh._element)
            dest.shapes._spTree.insert_element_before(new_el, "p:extLst")
        return {"source": slide_index, "new_slide_index": len(session.prs.slides)}


def move_slide(from_index: int, to_index: int, *, deck_id: str | None = None) -> dict[str, Any]:
    session = STORE.get(deck_id)
    with session.lock:
        total = len(session.prs.slides)
        get_slide(session, from_index)
        if to_index < 1 or to_index > total:
            raise SlideIndexError(to_index, total)
        session.snapshot()
        lst = session.prs.slides._sldIdLst
        item = lst[from_index - 1]
        lst.remove(item)
        lst.insert(to_index - 1, item)
        return {"moved_from": from_index, "moved_to": to_index}


def set_slide_background(
    slide_index: int,
    *,
    color: str | None = None,
    gradient_stops: list[dict[str, Any]] | None = None,
    angle_deg: float = 135.0,
    gradient_type: str = "linear",
    deck_id: str | None = None,
) -> dict[str, Any]:
    session = STORE.get(deck_id)
    with session.lock:
        slide = get_slide(session, slide_index)
        session.snapshot()
        if gradient_stops:
            stops = apply_slide_background_gradient(
                slide,
                gradient_stops,
                angle_deg=angle_deg,
                gradient_type=gradient_type,
                theme_colors=session.theme_colors,
            )
            return {"slide_index": slide_index, "type": "gradient", "stops": stops}
        if color:
            hx = apply_slide_background_solid(slide, color, session.theme_colors)
            return {"slide_index": slide_index, "type": "solid", "color": hx}
        raise ValueError("Provide either 'color' or 'gradient_stops'.")


def set_slide_notes(slide_index: int, notes: str, *, deck_id: str | None = None) -> dict[str, Any]:
    session = STORE.get(deck_id)
    with session.lock:
        slide = get_slide(session, slide_index)
        session.snapshot()
        slide.notes_slide.notes_text_frame.text = notes
        return {"slide_index": slide_index, "notes_length": len(notes)}


def get_slide_notes(slide_index: int, *, deck_id: str | None = None) -> dict[str, Any]:
    session = STORE.get(deck_id)
    slide = get_slide(session, slide_index)
    text = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
    return {"slide_index": slide_index, "notes": text}


def list_slides(*, deck_id: str | None = None) -> dict[str, Any]:
    session = STORE.get(deck_id)
    out = []
    for i, slide in enumerate(session.prs.slides, start=1):
        title = ""
        if slide.shapes.title and slide.shapes.title.has_text_frame:
            title = slide.shapes.title.text_frame.text.strip()
        else:
            for sh in slide.shapes:
                if sh.has_text_frame and sh.text_frame.text.strip():
                    title = sh.text_frame.text.strip().splitlines()[0][:80]
                    break
        out.append(
            {
                "slide_index": i,
                "layout": slide.slide_layout.name,
                "shape_count": len(slide.shapes),
                "title_preview": title,
                "has_notes": slide.has_notes_slide
                and bool(slide.notes_slide.notes_text_frame.text.strip()),
                "comment_count": len(list_comments(slide)),
                "animation_count": len(list_animations(slide)),
            }
        )
    return {"slide_count": len(out), "slides": out}


def extract_markdown(*, deck_id: str | None = None) -> dict[str, Any]:
    session = STORE.get(deck_id)
    chunks: list[str] = []
    for i, slide in enumerate(session.prs.slides, start=1):
        lines = [f"## Slide {i}"]
        for sh in slide.shapes:
            if sh.has_text_frame:
                txt = sh.text_frame.text.strip()
                if txt:
                    lines.append(txt)
            elif sh.has_table:
                tbl = sh.table
                for r_idx, row in enumerate(tbl.rows):
                    vals = [c.text.replace("\n", " ").strip() for c in row.cells]
                    lines.append("| " + " | ".join(vals) + " |")
                    if r_idx == 0:
                        lines.append("| " + " | ".join(["---"] * len(vals)) + " |")
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame.text.strip():
            lines.append(f"\n> **Notes:** {slide.notes_slide.notes_text_frame.text.strip()}")
        chunks.append("\n\n".join(lines))
    return {"markdown": "\n\n---\n\n".join(chunks), "slide_count": len(session.prs.slides)}


def tool_set_transition(
    slide_index: int,
    transition: str = "fade",
    *,
    duration_ms: int = 500,
    direction: str = "l",
    advance_after_ms: int | None = None,
    deck_id: str | None = None,
) -> dict[str, Any]:
    session = STORE.get(deck_id)
    with session.lock:
        slide = get_slide(session, slide_index)
        session.snapshot()
        return set_slide_transition(
            slide,
            transition,
            duration_ms=duration_ms,
            direction=direction,
            advance_after_ms=advance_after_ms,
        )


def tool_add_animation(
    slide_index: int,
    shape_name: str,
    effect: str = "fade_in",
    *,
    duration_ms: int = 500,
    delay_ms: int = 0,
    trigger: str = "on_click",
    deck_id: str | None = None,
) -> dict[str, Any]:
    session = STORE.get(deck_id)
    with session.lock:
        slide = get_slide(session, slide_index)
        sh = find_shape(slide, shape_name, slide_index)
        session.snapshot()
        return add_animation(
            slide, sh, effect, duration_ms=duration_ms, delay_ms=delay_ms, trigger=trigger
        )


def tool_clear_animations(slide_index: int, *, deck_id: str | None = None) -> dict[str, Any]:
    session = STORE.get(deck_id)
    with session.lock:
        slide = get_slide(session, slide_index)
        session.snapshot()
        return {"cleared": clear_animations(slide)}


def tool_add_comment(
    slide_index: int,
    text: str,
    *,
    author: str = "SlideGen",
    initials: str = "SC",
    x_pt: float = 40.0,
    y_pt: float = 40.0,
    deck_id: str | None = None,
) -> dict[str, Any]:
    session = STORE.get(deck_id)
    with session.lock:
        slide = get_slide(session, slide_index)
        session.snapshot()
        return add_comment(
            session.prs,
            slide,
            slide_index,
            text,
            author=author,
            initials=initials,
            x_pt=x_pt,
            y_pt=y_pt,
        )


def tool_list_comments(slide_index: int, *, deck_id: str | None = None) -> dict[str, Any]:
    session = STORE.get(deck_id)
    slide = get_slide(session, slide_index)
    return {"slide_index": slide_index, "comments": list_comments(slide)}


def tool_delete_comment(
    slide_index: int, idx: int, *, deck_id: str | None = None
) -> dict[str, Any]:
    session = STORE.get(deck_id)
    with session.lock:
        slide = get_slide(session, slide_index)
        session.snapshot()
        return {"deleted": delete_comment(slide, idx)}
