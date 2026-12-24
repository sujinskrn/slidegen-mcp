"""Rich text operations: find/replace (including groups), run-level formatting, bullets."""

from __future__ import annotations

from typing import Any

from pptx.util import Pt

from slidegen_mcp.builders.slides import find_shape, get_slide
from slidegen_mcp.core.colors import apply_color_format
from slidegen_mcp.core.store import STORE
from slidegen_mcp.ooxml.text import (
    set_character_spacing,
    set_paragraph_bullet,
    set_paragraph_rtl,
    set_run_fonts,
)


def _iter_text_shapes(shapes: Any, include_groups: bool = True):
    for sh in shapes:
        if sh.has_text_frame:
            yield sh
        if include_groups and getattr(sh, "shape_type", None) == 6:  # GROUP
            yield from _iter_text_shapes(sh.shapes, include_groups=True)


def find_and_replace(
    find_text: str,
    replace_text: str,
    *,
    slide_index: int | None = None,
    match_case: bool = True,
    include_groups: bool = True,
    deck_id: str | None = None,
) -> dict[str, Any]:
    """Find and replace text across a slide or the entire deck (preserving run formatting)."""
    if not find_text:
        raise ValueError("find_text cannot be empty.")
    session = STORE.get(deck_id)
    with session.lock:
        session.snapshot()
        targets = (
            [get_slide(session, slide_index)]
            if slide_index is not None
            else list(session.prs.slides)
        )
        replacements = 0
        for sl in targets:
            for sh in _iter_text_shapes(sl.shapes, include_groups=include_groups):
                for p in sh.text_frame.paragraphs:
                    for run in p.runs:
                        src = run.text
                        if not src:
                            continue
                        if match_case:
                            cnt = src.count(find_text)
                            if cnt:
                                run.text = src.replace(find_text, replace_text)
                                replacements += cnt
                        else:
                            import re

                            new_text, cnt = re.subn(
                                re.escape(find_text), replace_text, src, flags=re.IGNORECASE
                            )
                            if cnt:
                                run.text = new_text
                                replacements += cnt
        return {"find": find_text, "replace": replace_text, "replacements": replacements}


def format_text_run(
    slide_index: int,
    shape_name: str,
    *,
    paragraph_index: int = 0,
    run_index: int = 0,
    bold: bool | None = None,
    italic: bool | None = None,
    underline: bool | None = None,
    font_name: str | None = None,
    font_size_pt: float | None = None,
    color: str | None = None,
    letter_spacing_pt: float | None = None,
    url: str | None = None,
    deck_id: str | None = None,
) -> dict[str, Any]:
    """Format a specific text run (0-based paragraph and run indices)."""
    session = STORE.get(deck_id)
    with session.lock:
        slide = get_slide(session, slide_index)
        sh = find_shape(slide, shape_name, slide_index)
        if not sh.has_text_frame:
            raise ValueError(f"Shape '{shape_name}' has no text frame.")
        session.snapshot()
        p = sh.text_frame.paragraphs[paragraph_index]
        r = p.runs[run_index]
        if bold is not None:
            r.font.bold = bold
        if italic is not None:
            r.font.italic = italic
        if underline is not None:
            r.font.underline = underline
        if font_name is not None:
            set_run_fonts(r, font_name)
        if font_size_pt is not None:
            r.font.size = Pt(font_size_pt)
        if color is not None:
            apply_color_format(r.font.color, color, session.theme_colors)
        if letter_spacing_pt is not None:
            set_character_spacing(r, letter_spacing_pt)
        if url is not None:
            r.hyperlink.address = url
        return {
            "shape_name": sh.name,
            "paragraph_index": paragraph_index,
            "run_index": run_index,
            "text": r.text,
        }


def set_paragraph_style(
    slide_index: int,
    shape_name: str,
    *,
    paragraph_index: int | None = None,
    bullets: bool | None = None,
    bullet_char: str = "•",
    bullet_color: str | None = None,
    line_spacing: float | None = None,
    space_after_pt: float | None = None,
    space_before_pt: float | None = None,
    rtl: bool | None = None,
    deck_id: str | None = None,
) -> dict[str, Any]:
    """Update bullet, spacing, or RTL direction on one or all paragraphs of a shape."""
    session = STORE.get(deck_id)
    with session.lock:
        slide = get_slide(session, slide_index)
        sh = find_shape(slide, shape_name, slide_index)
        if not sh.has_text_frame:
            raise ValueError(f"Shape '{shape_name}' has no text frame.")
        session.snapshot()
        paras = (
            [sh.text_frame.paragraphs[paragraph_index]]
            if paragraph_index is not None
            else list(sh.text_frame.paragraphs)
        )
        for p in paras:
            if bullets is not None:
                set_paragraph_bullet(p, enabled=bullets, char=bullet_char, color=bullet_color)
            if line_spacing is not None:
                p.line_spacing = line_spacing
            if space_after_pt is not None:
                p.space_after = Pt(space_after_pt)
            if space_before_pt is not None:
                p.space_before = Pt(space_before_pt)
            if rtl is not None:
                set_paragraph_rtl(p, rtl)
        return {"shape_name": sh.name, "paragraphs_updated": len(paras)}
