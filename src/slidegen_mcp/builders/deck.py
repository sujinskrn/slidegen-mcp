"""Presentation lifecycle, themes, metadata, and undo/redo tools."""

from __future__ import annotations

import uuid
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.util import Inches

from slidegen_mcp.config import get_config
from slidegen_mcp.core.colors import THEME_PRESETS, generate_harmony_palette, resolve_color
from slidegen_mcp.core.errors import ValidationError
from slidegen_mcp.core.fonts import check_font_compatibility
from slidegen_mcp.core.store import STORE
from slidegen_mcp.core.units import SLIDE_HEIGHT_16_9_IN, SLIDE_WIDTH_16_9_IN
from slidegen_mcp.ooxml.namespaces import qn


def _apply_theme_xml(prs: Any, palette: dict[str, str]) -> None:
    """Write 12 theme color slots directly into ppt/theme/theme1.xml."""
    try:
        from lxml import etree

        theme_part = None
        for rel in prs.slide_master.part.rels.values():
            if "theme" in rel.reltype:
                theme_part = rel.target_part
                break
        if theme_part is None:
            return
        root = etree.fromstring(theme_part.blob)
        clr_scheme = root.find(f".//{qn('a:clrScheme')}")
        if clr_scheme is None:
            return
        for slot, hex_val in palette.items():
            el = clr_scheme.find(qn(f"a:{slot}"))
            if el is None:
                continue
            for child in list(el):
                el.remove(child)
            etree.SubElement(el, qn("a:srgbClr"), val=hex_val.lstrip("#").upper())
        theme_part._blob = etree.tostring(
            root, xml_declaration=True, encoding="UTF-8", standalone=True
        )
    except (AttributeError, KeyError, ValueError, TypeError):
        # Keep in-memory palette even if a custom template omits standard theme XML
        return


def create_presentation(
    *,
    deck_id: str | None = None,
    template_path: str | None = None,
    width_in: float = SLIDE_WIDTH_16_9_IN,
    height_in: float = SLIDE_HEIGHT_16_9_IN,
    theme: str | None = "corporate_blue",
    primary_color: str | None = None,
    default_font: str = "Calibri",
    title: str | None = None,
    author: str | None = None,
) -> dict[str, Any]:
    if template_path:
        tp = Path(template_path).expanduser().resolve()
        if not tp.exists():
            raise ValidationError(f"Template not found: {tp}")
        prs = Presentation(str(tp))
    else:
        prs = Presentation()
        prs.slide_width = Inches(width_in)
        prs.slide_height = Inches(height_in)

    if primary_color:
        palette = generate_harmony_palette(primary_color)
    elif theme and theme in THEME_PRESETS:
        palette = dict(THEME_PRESETS[theme])
    else:
        palette = dict(THEME_PRESETS["corporate_blue"])

    _apply_theme_xml(prs, palette)

    if title:
        prs.core_properties.title = title
    if author:
        prs.core_properties.author = author

    cfg = get_config()
    fc = check_font_compatibility(default_font, auto_substitute=cfg.auto_font_substitute)
    did = deck_id or f"deck_{uuid.uuid4().hex[:8]}"
    session = STORE.register(did, prs, theme_colors=palette, default_font=fc["font"], activate=True)

    out = session.info()
    out["theme_colors"] = palette
    if fc["warning"] and cfg.font_warnings:
        out["warnings"] = [fc["warning"]]
    return out


def open_presentation(path: str, *, deck_id: str | None = None) -> dict[str, Any]:
    p = Path(path).expanduser().resolve()
    if not p.exists():
        raise ValidationError(f"File not found: {p}")
    prs = Presentation(str(p))
    did = deck_id or p.stem
    session = STORE.register(did, prs, path=p, activate=True)
    return session.info()


def save_presentation(deck_id: str | None = None, *, path: str | None = None) -> dict[str, Any]:
    session = STORE.get(deck_id)
    with session.lock:
        res = session.save(path)
        res["deck_id"] = session.deck_id
        return res


def close_presentation(deck_id: str | None = None) -> dict[str, Any]:
    session = STORE.get(deck_id)
    STORE.close(session.deck_id)
    return {"closed": session.deck_id}


def activate_presentation(deck_id: str) -> dict[str, Any]:
    session = STORE.activate(deck_id)
    return session.info()


def list_presentations() -> dict[str, Any]:
    return {"presentations": STORE.list_sessions()}


def get_presentation_info(deck_id: str | None = None) -> dict[str, Any]:
    session = STORE.get(deck_id)
    info = session.info()
    info["theme_colors"] = session.theme_colors
    return info


def set_theme_colors(
    *,
    preset: str | None = None,
    primary_color: str | None = None,
    overrides: dict[str, str] | None = None,
    deck_id: str | None = None,
) -> dict[str, Any]:
    session = STORE.get(deck_id)
    with session.lock:
        session.snapshot()
        palette = dict(session.theme_colors)
        if preset:
            if preset not in THEME_PRESETS:
                raise ValidationError(
                    f"Unknown theme preset {preset!r}.",
                    hint=f"Available presets: {sorted(THEME_PRESETS)}",
                )
            palette = dict(THEME_PRESETS[preset])
        if primary_color:
            palette = generate_harmony_palette(primary_color)
        if overrides:
            for k, v in overrides.items():
                hex_val, _ = resolve_color(v, palette)
                palette[k] = hex_val
        session.theme_colors = palette
        _apply_theme_xml(session.prs, palette)
        return {"deck_id": session.deck_id, "theme_colors": palette}


def set_metadata(
    *,
    title: str | None = None,
    author: str | None = None,
    subject: str | None = None,
    keywords: str | None = None,
    comments: str | None = None,
    deck_id: str | None = None,
) -> dict[str, Any]:
    session = STORE.get(deck_id)
    with session.lock:
        session.snapshot()
        cp = session.prs.core_properties
        if title is not None:
            cp.title = title
        if author is not None:
            cp.author = author
        if subject is not None:
            cp.subject = subject
        if keywords is not None:
            cp.keywords = keywords
        if comments is not None:
            cp.comments = comments
        return {
            "title": cp.title,
            "author": cp.author,
            "subject": cp.subject,
            "keywords": cp.keywords,
            "comments": cp.comments,
        }


def undo(deck_id: str | None = None) -> dict[str, Any]:
    session = STORE.get(deck_id)
    with session.lock:
        ok = session.undo()
        return {
            "undone": ok,
            "undo_depth": len(session.undo_stack),
            "redo_depth": len(session.redo_stack),
        }


def redo(deck_id: str | None = None) -> dict[str, Any]:
    session = STORE.get(deck_id)
    with session.lock:
        ok = session.redo()
        return {
            "redone": ok,
            "undo_depth": len(session.undo_stack),
            "redo_depth": len(session.redo_stack),
        }
