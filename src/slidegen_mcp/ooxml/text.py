"""OOXML rich text helpers: font slots (Latin/EA/CS), bullets, RTL/bidi, exact spacing, runs."""

from __future__ import annotations

import re
from typing import Any

from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.util import Pt

from slidegen_mcp.core.colors import apply_color_format
from slidegen_mcp.ooxml.namespaces import qn, remove_children, sub_el

_MARKUP_RE = re.compile(
    r"(</?(?:b|i|u)>|<color=(#[0-9a-fA-F]{3,6}|[a-zA-Z][a-zA-Z0-9_]*)>|</color>)"
)


def _parse_rich_segments(
    text: str,
    *,
    bold: bool,
    italic: bool,
    underline: bool,
    color: str,
) -> list[tuple[str, bool, bool, bool, str]]:
    """Parse lightweight inline markup (<b>, <i>, <u>, <color=#RRGGBB|slot>) into styled runs."""
    if "<" not in text:
        return [(text, bold, italic, underline, color)]
    b, it, u = bold, italic, underline
    color_stack: list[str] = [color]
    segments: list[tuple[str, bool, bool, bool, str]] = []
    pos = 0
    for m in _MARKUP_RE.finditer(text):
        if m.start() > pos:
            segments.append((text[pos : m.start()], b, it, u, color_stack[-1]))
        token = m.group(1)
        if token == "<b>":
            b = True
        elif token == "</b>":
            b = bold
        elif token == "<i>":
            it = True
        elif token == "</i>":
            it = italic
        elif token == "<u>":
            u = True
        elif token == "</u>":
            u = underline
        elif token == "</color>":
            if len(color_stack) > 1:
                color_stack.pop()
        elif m.group(2):
            color_stack.append(m.group(2))
        pos = m.end()
    if pos < len(text):
        segments.append((text[pos:], b, it, u, color_stack[-1]))
    return segments or [("", bold, italic, underline, color)]


ALIGN_MAP = {
    "left": PP_ALIGN.LEFT,
    "center": PP_ALIGN.CENTER,
    "right": PP_ALIGN.RIGHT,
    "justify": PP_ALIGN.JUSTIFY,
}

ANCHOR_MAP = {
    "top": MSO_ANCHOR.TOP,
    "middle": MSO_ANCHOR.MIDDLE,
    "center": MSO_ANCHOR.MIDDLE,
    "bottom": MSO_ANCHOR.BOTTOM,
}

AUTOSIZE_MAP = {
    "none": MSO_AUTO_SIZE.NONE,
    "fit": MSO_AUTO_SIZE.SHAPE_TO_FIT_TEXT,
    "shape_to_fit": MSO_AUTO_SIZE.SHAPE_TO_FIT_TEXT,
    "shrink": MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE,
    "text_to_fit": MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE,
}


def set_run_fonts(
    run: Any, font_name: str, ea_font: str | None = None, cs_font: str | None = None
) -> None:
    """Set Latin, East Asian, and Complex Script font slots cleanly in OOXML."""
    run.font.name = font_name
    r_pr = run._r.get_or_add_rPr()
    for tag, val in (("a:ea", ea_font or font_name), ("a:cs", cs_font or font_name)):
        el = r_pr.find(qn(tag))
        if el is None:
            el = sub_el(r_pr, tag, typeface=val)
        else:
            el.set("typeface", val)


def set_character_spacing(run: Any, spacing_pt: float) -> None:
    """Set character tracking/spacing in points (OOXML spc is in 1/100 pt)."""
    r_pr = run._r.get_or_add_rPr()
    r_pr.set("spc", str(round(spacing_pt * 100)))


def set_paragraph_rtl(paragraph: Any, rtl: bool) -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    p_pr.set("rtl", "1" if rtl else "0")


def set_paragraph_bullet(
    paragraph: Any,
    *,
    char: str = "•",
    enabled: bool = True,
    font_name: str = "Arial",
    size_pct: int = 110,
    color: str | None = None,
    margin_left_pt: float = 18.0,
    indent_pt: float = -12.0,
) -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    remove_children(p_pr, "a:buNone", "a:buChar", "a:buAutoNum", "a:buFont", "a:buSzPct", "a:buClr")
    if not enabled:
        sub_el(p_pr, "a:buNone")
        return
    p_pr.set("marL", str(round(margin_left_pt * 12700)))
    p_pr.set("indent", str(round(indent_pt * 12700)))
    if color:
        bu_clr = sub_el(p_pr, "a:buClr")
        sub_el(bu_clr, "a:srgbClr", val=color.lstrip("#").upper())
    sub_el(p_pr, "a:buSzPct", val=str(round(size_pct * 1000)))
    sub_el(p_pr, "a:buFont", typeface=font_name)
    sub_el(p_pr, "a:buChar", char=char)


def set_paragraph_auto_num(
    paragraph: Any, scheme: str = "arabicPeriod", margin_left_pt: float = 20.0
) -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    remove_children(p_pr, "a:buNone", "a:buChar", "a:buAutoNum")
    p_pr.set("marL", str(round(margin_left_pt * 12700)))
    p_pr.set("indent", str(round(-14.0 * 12700)))
    sub_el(p_pr, "a:buAutoNum", type=scheme)


def apply_text_content(
    text_frame: Any,
    text: str,
    *,
    font_name: str = "Calibri",
    font_size_pt: float = 14.0,
    color: str = "dk1",
    bold: bool = False,
    italic: bool = False,
    underline: bool = False,
    align: str = "left",
    vertical_anchor: str = "top",
    auto_size: str = "none",
    line_spacing: float | None = None,
    space_after_pt: float | None = None,
    space_before_pt: float | None = None,
    letter_spacing_pt: float | None = None,
    margin_pt: tuple[float, float, float, float] | None = None,
    rtl: bool = False,
    bullets: bool = False,
    bullet_color: str | None = None,
    theme_colors: dict[str, str] | None = None,
) -> None:
    """Populate a text frame cleanly with Unicode UTF-8, soft breaks (\\v), and OOXML font slots."""
    text_frame.word_wrap = True
    text_frame.vertical_anchor = ANCHOR_MAP.get(vertical_anchor.lower(), MSO_ANCHOR.TOP)
    text_frame.auto_size = AUTOSIZE_MAP.get(auto_size.lower(), MSO_AUTO_SIZE.NONE)

    if margin_pt is not None:
        left, top, right, bottom = margin_pt
        text_frame.margin_left = Pt(left)
        text_frame.margin_top = Pt(top)
        text_frame.margin_right = Pt(right)
        text_frame.margin_bottom = Pt(bottom)

    lines = text.split("\n")
    text_frame.clear()
    for idx, line in enumerate(lines):
        p = text_frame.paragraphs[0] if idx == 0 else text_frame.add_paragraph()
        p.alignment = ALIGN_MAP.get(align.lower(), PP_ALIGN.LEFT)
        if line_spacing is not None:
            p.line_spacing = line_spacing
        if space_after_pt is not None:
            p.space_after = Pt(space_after_pt)
        if space_before_pt is not None:
            p.space_before = Pt(space_before_pt)
        if rtl:
            set_paragraph_rtl(p, True)
        if bullets:
            set_paragraph_bullet(p, enabled=True, font_name="Arial", color=bullet_color)

        # Support soft line breaks (\v) and lightweight inline markup (<b>, <i>, <u>, <color=...>)
        sublines = line.split("\v")
        for s_idx, sub in enumerate(sublines):
            if s_idx > 0:
                sub_el(p._p, "a:br")
            for seg_text, seg_b, seg_i, seg_u, seg_c in _parse_rich_segments(
                sub, bold=bold, italic=italic, underline=underline, color=color
            ):
                if not seg_text and len(sublines) == 1 and sub != "":
                    continue
                run = p.add_run()
                run.text = seg_text
                set_run_fonts(run, font_name)
                run.font.size = Pt(font_size_pt)
                run.font.bold = seg_b
                run.font.italic = seg_i
                run.font.underline = seg_u
                apply_color_format(run.font.color, seg_c, theme_colors)
                if letter_spacing_pt is not None:
                    set_character_spacing(run, letter_spacing_pt)
