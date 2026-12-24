"""Fast, cached font-metrics text measurement using fontTools + Pillow fallback."""

from __future__ import annotations

from functools import lru_cache
from typing import Any

from fontTools.ttLib import TTFont

from slidegen_mcp.core.fonts import SAFE_CROSS_PLATFORM_FONTS, find_font_file


@lru_cache(maxsize=64)
def _load_ttfont_metrics(font_name: str, bold: bool, italic: bool) -> dict[str, Any] | None:
    """Load horizontal advance widths and vertical metrics from a real TTF/OTF font."""
    path = find_font_file(font_name, bold=bold, italic=italic)
    if path is None:
        return None
    try:
        idx = 0 if path.suffix.lower() == ".ttc" else None
        font = TTFont(str(path), fontNumber=idx) if idx is not None else TTFont(str(path))
        upem = float(font["head"].unitsPerEm)
        cmap = font.getBestCmap() or {}
        hmtx = font["hmtx"].metrics
        ascent = float(font["hhea"].ascent) / upem
        descent = abs(float(font["hhea"].descent)) / upem
        line_gap = float(font["hhea"].lineGap) / upem
        return {
            "upem": upem,
            "cmap": cmap,
            "hmtx": hmtx,
            "ascent": ascent,
            "descent": descent,
            "line_height": max(1.05, ascent + descent + line_gap),
        }
    except (OSError, KeyError, ValueError, TypeError):
        return None


def measure_text_width_pt(
    text: str,
    font_name: str,
    font_size_pt: float,
    *,
    bold: bool = False,
    italic: bool = False,
) -> float:
    """Measure single-line text width in points using cached real font glyph advances."""
    if not text:
        return 0.0
    m = _load_ttfont_metrics(font_name, bold, italic)
    if m is not None:
        upem = m["upem"]
        cmap = m["cmap"]
        hmtx = m["hmtx"]
        total = 0.0
        for ch in text:
            glyph = cmap.get(ord(ch))
            if glyph and glyph in hmtx:
                total += hmtx[glyph][0]
            else:
                # Wide CJK / emoji estimate
                total += upem * (1.0 if ord(ch) > 0x2E80 else 0.52)
        return (total / upem) * font_size_pt

    # Deterministic fallback scaled by font table
    scale = SAFE_CROSS_PLATFORM_FONTS.get(font_name, {}).get("width_scale", 1.0)
    bold_mult = 1.07 if bold else 1.0
    total_em = sum(1.0 if ord(c) > 0x2E80 else (0.28 if c == " " else 0.52) for c in text)
    return total_em * font_size_pt * scale * bold_mult


def wrap_text_lines(
    text: str,
    max_width_pt: float,
    font_name: str,
    font_size_pt: float,
    *,
    bold: bool = False,
    italic: bool = False,
) -> list[str]:
    """Word-wrap text into estimated rendered lines for the given box width."""
    if max_width_pt <= 1.0:
        return text.split("\n")
    out: list[str] = []
    for para in text.replace("\v", "\n").split("\n"):
        if not para.strip():
            out.append("")
            continue
        words = para.split(" ")
        current = words[0]
        for w in words[1:]:
            candidate = f"{current} {w}"
            if (
                measure_text_width_pt(candidate, font_name, font_size_pt, bold=bold, italic=italic)
                <= max_width_pt
            ):
                current = candidate
            else:
                out.append(current)
                current = w
        out.append(current)
    return out


def estimate_text_height_pt(
    text: str,
    box_width_pt: float,
    font_name: str,
    font_size_pt: float,
    *,
    bold: bool = False,
    italic: bool = False,
    line_spacing: float = 1.2,
    space_after_pt: float = 0.0,
) -> tuple[float, list[str]]:
    """Return (estimated_height_pt, wrapped_lines) with cross-platform safety margin."""
    lines = wrap_text_lines(text, box_width_pt, font_name, font_size_pt, bold=bold, italic=italic)
    m = _load_ttfont_metrics(font_name, bold, italic)
    base_lh = m["line_height"] if m else 1.2
    eff_lh = max(base_lh, line_spacing)
    para_count = max(1, text.count("\n") + 1)
    # 4% vertical cushion protects against Mac <-> Windows line-height drift
    height = len(lines) * font_size_pt * eff_lh * 1.04 + (para_count - 1) * space_after_pt
    return round(height, 2), lines
