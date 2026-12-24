"""Layout & typography QA checker — catches overflow, overlap, contrast, off-slide, widows, and font issues."""

from __future__ import annotations

import contextlib
import re
from typing import Any

from slidegen_mcp.core.colors import contrast_ratio, resolve_color
from slidegen_mcp.core.fonts import check_font_compatibility
from slidegen_mcp.core.store import STORE
from slidegen_mcp.core.units import emu_to_pt, rects_overlap
from slidegen_mcp.qa.metrics import estimate_text_height_pt

_SAMPLE_TEXT_RE = re.compile(
    r"(lorem ipsum|your title here|\[company name\]|click to add|insert text here|\bxx%\b)",
    re.IGNORECASE,
)


def _shape_fill_hex(shape: Any) -> str | None:
    with contextlib.suppress(AttributeError, KeyError, TypeError, ValueError):
        if shape.fill.type == 1:  # SOLID
            return f"#{shape.fill.fore_color.rgb}"
    # Inspect raw OOXML a:solidFill / a:gradFill so gradient cards don't trigger false contrast alerts
    with contextlib.suppress(AttributeError, KeyError, TypeError, ValueError):
        from slidegen_mcp.ooxml.namespaces import qn

        sp_pr = shape._element.find(qn("p:spPr"))
        if sp_pr is not None:
            grad_stops = sp_pr.findall(f"{qn('a:gradFill')}/{qn('a:gsLst')}/{qn('a:gs')}")
            if grad_stops:
                colors = []
                for gs in grad_stops:
                    srgb = gs.find(qn("a:srgbClr"))
                    if srgb is not None and srgb.get("val"):
                        colors.append(f"#{srgb.get('val').upper()}")
                if colors:
                    return colors[len(colors) // 2]
            solid = sp_pr.find(f"{qn('a:solidFill')}/{qn('a:srgbClr')}")
            if solid is not None and solid.get("val"):
                return f"#{solid.get('val').upper()}"
    return None


def _slide_bg_hex(slide: Any, theme_colors: dict[str, str]) -> str:
    with contextlib.suppress(AttributeError, KeyError, TypeError, ValueError):
        if slide.background.fill.type == 1:
            return f"#{slide.background.fill.fore_color.rgb}"
    # Also inspect raw OOXML p:bg/p:bgPr/a:gradFill so dark gradient hero slides aren't misread as white
    with contextlib.suppress(AttributeError, KeyError, TypeError, ValueError):
        from slidegen_mcp.ooxml.namespaces import qn

        grad_stops = slide._element.findall(
            f".//{qn('p:bg')}/{qn('p:bgPr')}/{qn('a:gradFill')}/{qn('a:gsLst')}/{qn('a:gs')}"
        )
        if grad_stops:
            srgb = grad_stops[0].find(qn("a:srgbClr"))
            if srgb is not None and srgb.get("val"):
                return f"#{srgb.get('val').upper()}"
    return resolve_color("lt1", theme_colors)[0]


def _run_color_hex(run: Any, theme_colors: dict[str, str]) -> str | None:
    with contextlib.suppress(AttributeError, KeyError, TypeError, ValueError):
        return f"#{run.font.color.rgb}"
    with contextlib.suppress(AttributeError, KeyError, TypeError, ValueError):
        tc = str(run.font.color.theme_color)
        if "DARK_1" in tc:
            return resolve_color("dk1", theme_colors)[0]
        if "LIGHT_1" in tc:
            return resolve_color("lt1", theme_colors)[0]
        if "DARK_2" in tc:
            return resolve_color("dk2", theme_colors)[0]
        if "LIGHT_2" in tc:
            return resolve_color("lt2", theme_colors)[0]
        for i in range(1, 7):
            if f"ACCENT_{i}" in tc:
                return resolve_color(f"accent{i}", theme_colors)[0]
    return None


def check_slide_layout(
    slide: Any,
    slide_index: int,
    slide_w_pt: float,
    slide_h_pt: float,
    theme_colors: dict[str, str],
    default_font: str,
) -> list[dict[str, Any]]:
    issues: list[dict[str, Any]] = []
    bg_hex = _slide_bg_hex(slide, theme_colors)
    text_boxes: list[tuple[str, tuple[float, float, float, float]]] = []
    card_fills: list[tuple[tuple[float, float, float, float], str]] = []

    for sh in slide.shapes:
        l = emu_to_pt(sh.left)
        t = emu_to_pt(sh.top)
        w = emu_to_pt(sh.width)
        h = emu_to_pt(sh.height)
        rect = (l, t, w, h)

        # 1. Off-slide check
        tol = 2.0
        if l < -tol or t < -tol or (l + w) > slide_w_pt + tol or (t + h) > slide_h_pt + tol:
            issues.append(
                {
                    "severity": "error",
                    "type": "off_slide",
                    "slide_index": slide_index,
                    "shape": sh.name,
                    "message": f"Shape '{sh.name}' extends outside slide bounds ({l:.1f}, {t:.1f}, {w:.1f}x{h:.1f} pt vs {slide_w_pt:.0f}x{slide_h_pt:.0f} pt).",
                }
            )

        # Track solid fills for contrast lookup
        sf = _shape_fill_hex(sh)
        if sf and w * h > 400:
            card_fills.append((rect, sf))

        # 2. Text checks
        if sh.has_text_frame:
            tf = sh.text_frame
            raw = tf.text.strip()
            if not raw:
                continue
            if _SAMPLE_TEXT_RE.search(raw):
                issues.append(
                    {
                        "severity": "warning",
                        "type": "sample_text",
                        "slide_index": slide_index,
                        "shape": sh.name,
                        "message": f"Shape '{sh.name}' still contains placeholder/sample text.",
                    }
                )

            p0 = tf.paragraphs[0]
            r0 = p0.runs[0] if p0.runs else None
            font_name = r0.font.name if r0 and r0.font.name else default_font
            font_size = float(r0.font.size.pt) if r0 and r0.font.size else 14.0
            bold = bool(r0.font.bold) if r0 and r0.font.bold is not None else False
            italic = bool(r0.font.italic) if r0 and r0.font.italic is not None else False

            # Font compatibility Mac <-> Win
            fc = check_font_compatibility(font_name)
            if not fc["safe"] and fc["warning"]:
                issues.append(
                    {
                        "severity": "info",
                        "type": "font_compatibility",
                        "slide_index": slide_index,
                        "shape": sh.name,
                        "message": fc["warning"],
                    }
                )

            # Small text check
            if font_size < 9.0:
                issues.append(
                    {
                        "severity": "warning",
                        "type": "small_text",
                        "slide_index": slide_index,
                        "shape": sh.name,
                        "message": f"Text in '{sh.name}' is {font_size:.1f} pt (< 9 pt may be hard to read when projected).",
                    }
                )

            # Text overflow check using cached font metrics
            ml = emu_to_pt(tf.margin_left) if tf.margin_left else 4.0
            mr = emu_to_pt(tf.margin_right) if tf.margin_right else 4.0
            mt = emu_to_pt(tf.margin_top) if tf.margin_top else 2.0
            mb = emu_to_pt(tf.margin_bottom) if tf.margin_bottom else 2.0
            inner_w = max(8.0, w - ml - mr)
            inner_h = max(8.0, h - mt - mb)
            est_h, wrapped = estimate_text_height_pt(
                raw,
                inner_w,
                font_name,
                font_size,
                bold=bold,
                italic=italic,
                line_spacing=float(p0.line_spacing)
                if isinstance(p0.line_spacing, (int, float))
                else 1.2,
            )
            if est_h > inner_h * 1.12 and font_size >= 8.0:
                issues.append(
                    {
                        "severity": "warning",
                        "type": "text_overflow",
                        "slide_index": slide_index,
                        "shape": sh.name,
                        "message": f"Estimated text height ({est_h:.1f} pt) exceeds box height ({inner_h:.1f} pt) in '{sh.name}'.",
                        "suggested_height_in": round((est_h + mt + mb + 6) / 72.0, 2),
                    }
                )

            # Widow check (last line <= 3 non-space chars when >= 2 lines)
            if len(wrapped) >= 2 and 0 < len(wrapped[-1].strip()) <= 3:
                issues.append(
                    {
                        "severity": "info",
                        "type": "widow_line",
                        "slide_index": slide_index,
                        "shape": sh.name,
                        "message": f"Possible widow line ({wrapped[-1].strip()!r}) at end of '{sh.name}'.",
                    }
                )

            # Contrast check against nearest underlying card or slide background
            fg = _run_color_hex(r0, theme_colors) if r0 else None
            if fg:
                eff_bg = sf or bg_hex
                if not sf:
                    for c_rect, c_hex in reversed(card_fills):
                        if rects_overlap(rect, c_rect, tolerance_pt=4.0):
                            eff_bg = c_hex
                            break
                ratio = contrast_ratio(fg, eff_bg)
                min_req = 3.0 if font_size >= 18.0 or (bold and font_size >= 14.0) else 4.5
                if ratio < min_req:
                    issues.append(
                        {
                            "severity": "warning",
                            "type": "low_contrast",
                            "slide_index": slide_index,
                            "shape": sh.name,
                            "message": f"Low contrast {ratio}:1 ({fg} on {eff_bg}, min {min_req}:1) in '{sh.name}'.",
                        }
                    )

            if len(raw) > 2:
                text_boxes.append((sh.name, rect))

    # 3. Text-to-text overlap check
    for i in range(len(text_boxes)):
        n1, r1 = text_boxes[i]
        for j in range(i + 1, len(text_boxes)):
            n2, r2 = text_boxes[j]
            if rects_overlap(r1, r2, tolerance_pt=3.0):
                issues.append(
                    {
                        "severity": "warning",
                        "type": "text_overlap",
                        "slide_index": slide_index,
                        "shapes": [n1, n2],
                        "message": f"Text boxes '{n1}' and '{n2}' overlap.",
                    }
                )

    return issues


def check_layout(*, slide_index: int | None = None, deck_id: str | None = None) -> dict[str, Any]:
    session = STORE.get(deck_id)
    w_pt = emu_to_pt(session.prs.slide_width)
    h_pt = emu_to_pt(session.prs.slide_height)
    all_issues: list[dict[str, Any]] = []

    if slide_index is not None:
        from slidegen_mcp.builders.slides import get_slide

        sl = get_slide(session, slide_index)
        all_issues.extend(
            check_slide_layout(
                sl, slide_index, w_pt, h_pt, session.theme_colors, session.default_font
            )
        )
    else:
        for i, sl in enumerate(session.prs.slides, start=1):
            all_issues.extend(
                check_slide_layout(sl, i, w_pt, h_pt, session.theme_colors, session.default_font)
            )

    counts = {
        "error": sum(1 for x in all_issues if x["severity"] == "error"),
        "warning": sum(1 for x in all_issues if x["severity"] == "warning"),
        "info": sum(1 for x in all_issues if x["severity"] == "info"),
    }
    return {
        "deck_id": session.deck_id,
        "issue_count": len(all_issues),
        "counts": counts,
        "issues": all_issues,
    }
