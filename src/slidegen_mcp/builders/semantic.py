"""High-level semantic slide builders — 1 tool call builds a polished, grid-aligned slide."""

from __future__ import annotations

from typing import Any

from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt

from slidegen_mcp.builders.charts import add_chart_impl
from slidegen_mcp.builders.tables import add_table_impl
from slidegen_mcp.core.colors import ensure_min_contrast, resolve_color
from slidegen_mcp.core.store import STORE
from slidegen_mcp.ooxml.effects import apply_shadow
from slidegen_mcp.ooxml.fills import (
    apply_no_fill,
    apply_slide_background_gradient,
    apply_slide_background_solid,
    apply_solid_fill,
)
from slidegen_mcp.ooxml.text import apply_text_content


def _blank_slide(session: Any) -> tuple[int, Any]:
    layout = session.prs.slide_layouts[min(6, len(session.prs.slide_layouts) - 1)]
    slide = session.prs.slides.add_slide(layout)
    return len(session.prs.slides), slide


def _add_header(
    session: Any, slide: Any, title: str, subtitle: str | None = None, *, eyebrow: str | None = None
) -> float:
    """Draw a clean editorial header band and return the Y coordinate where content starts."""
    w = session.prs.slide_width.inches
    font = session.default_font
    y = 0.45
    if eyebrow:
        tb_e = slide.shapes.add_textbox(Inches(0.65), Inches(y), Inches(w - 1.3), Inches(0.28))
        apply_text_content(
            tb_e.text_frame,
            eyebrow.upper(),
            font_name=font,
            font_size_pt=10,
            color="accent1",
            bold=True,
            letter_spacing_pt=1.2,
            theme_colors=session.theme_colors,
        )
        y += 0.28
    tb_t = slide.shapes.add_textbox(Inches(0.65), Inches(y), Inches(w - 1.3), Inches(0.55))
    apply_text_content(
        tb_t.text_frame,
        title,
        font_name=font,
        font_size_pt=26,
        color="dk1",
        bold=True,
        theme_colors=session.theme_colors,
    )
    y += 0.58
    if subtitle:
        tb_s = slide.shapes.add_textbox(Inches(0.65), Inches(y), Inches(w - 1.3), Inches(0.38))
        apply_text_content(
            tb_s.text_frame,
            subtitle,
            font_name=font,
            font_size_pt=13,
            color="dk2",
            theme_colors=session.theme_colors,
        )
        y += 0.42
    # Thin accent rule
    rule = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0.65), Inches(y), Inches(0.85), Inches(0.05)
    )
    apply_solid_fill(rule, "accent1", theme_colors=session.theme_colors)
    rule.line.fill.background()
    return y + 0.30


def _add_footer(session: Any, slide: Any, slide_index: int, footer_text: str | None = None) -> None:
    w = session.prs.slide_width.inches
    h = session.prs.slide_height.inches
    font = session.default_font
    if footer_text:
        tb_l = slide.shapes.add_textbox(
            Inches(0.65), Inches(h - 0.42), Inches(w - 2.0), Inches(0.28)
        )
        apply_text_content(
            tb_l.text_frame,
            footer_text,
            font_name=font,
            font_size_pt=9,
            color="accent6",
            theme_colors=session.theme_colors,
        )
    tb_r = slide.shapes.add_textbox(Inches(w - 1.2), Inches(h - 0.42), Inches(0.55), Inches(0.28))
    apply_text_content(
        tb_r.text_frame,
        str(slide_index),
        font_name=font,
        font_size_pt=9,
        color="accent6",
        align="right",
        theme_colors=session.theme_colors,
    )


def build_hero_slide(
    title: str,
    *,
    subtitle: str | None = None,
    eyebrow: str | None = None,
    dark: bool = True,
    notes: str | None = None,
    deck_id: str | None = None,
) -> dict[str, Any]:
    """Create a bold, high-contrast title/cover slide."""
    session = STORE.get(deck_id)
    with session.lock:
        session.snapshot()
        idx, slide = _blank_slide(session)
        w = session.prs.slide_width.inches
        font = session.default_font

        if dark:
            dk2, _ = resolve_color("dk2", session.theme_colors)
            a1, _ = resolve_color("accent1", session.theme_colors)
            apply_slide_background_gradient(
                slide,
                [{"pos": 0.0, "color": dk2}, {"pos": 1.0, "color": a1}],
                angle_deg=135.0,
                theme_colors=session.theme_colors,
            )
            title_color = "#FFFFFF"
            sub_color = "#E2E8F0"
            eyebrow_color = "#93C5FD"
        else:
            apply_slide_background_solid(slide, "lt1", session.theme_colors)
            title_color = "dk1"
            sub_color = "dk2"
            eyebrow_color = "accent1"

        # Decorative subtle side bar
        bar = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Inches(0.85), Inches(2.0), Inches(0.08), Inches(2.6)
        )
        apply_solid_fill(
            bar,
            "#FFFFFF" if dark else "accent1",
            alpha=0.85 if dark else 1.0,
            theme_colors=session.theme_colors,
        )
        bar.line.fill.background()

        y = 2.0
        if eyebrow:
            tb_e = slide.shapes.add_textbox(Inches(1.2), Inches(y), Inches(w - 2.2), Inches(0.35))
            apply_text_content(
                tb_e.text_frame,
                eyebrow.upper(),
                font_name=font,
                font_size_pt=12,
                color=eyebrow_color,
                bold=True,
                letter_spacing_pt=1.5,
                theme_colors=session.theme_colors,
            )
            y += 0.45

        tb_t = slide.shapes.add_textbox(Inches(1.2), Inches(y), Inches(w - 2.2), Inches(1.4))
        apply_text_content(
            tb_t.text_frame,
            title,
            font_name=font,
            font_size_pt=42,
            color=title_color,
            bold=True,
            line_spacing=1.1,
            theme_colors=session.theme_colors,
        )
        y += 1.45

        if subtitle:
            tb_s = slide.shapes.add_textbox(Inches(1.2), Inches(y), Inches(w - 2.6), Inches(0.9))
            apply_text_content(
                tb_s.text_frame,
                subtitle,
                font_name=font,
                font_size_pt=18,
                color=sub_color,
                line_spacing=1.25,
                theme_colors=session.theme_colors,
            )

        if notes:
            slide.notes_slide.notes_text_frame.text = notes
        return {"slide_index": idx, "builder": "hero", "dark": dark}


def build_kpi_slide(
    title: str,
    metrics: list[dict[str, str]],
    *,
    subtitle: str | None = None,
    footer: str | None = None,
    notes: str | None = None,
    deck_id: str | None = None,
) -> dict[str, Any]:
    """Create a clean KPI row slide (each metric: {value, label, delta?})."""
    session = STORE.get(deck_id)
    n = max(1, min(4, len(metrics)))
    with session.lock:
        session.snapshot()
        idx, slide = _blank_slide(session)
        apply_slide_background_solid(slide, "lt2", session.theme_colors)
        y = _add_header(session, slide, title, subtitle, eyebrow="Key Metrics")

        w = session.prs.slide_width.inches
        gap = 0.32
        usable = w - 1.3 - gap * (n - 1)
        card_w = usable / n
        card_h = 2.75
        card_y = y + 0.55
        font = session.default_font
        slots = ["accent1", "accent2", "accent3", "accent4"]

        for i, m in enumerate(metrics[:n]):
            cx = 0.65 + i * (card_w + gap)
            card = slide.shapes.add_shape(
                MSO_SHAPE.ROUNDED_RECTANGLE,
                Inches(cx),
                Inches(card_y),
                Inches(card_w),
                Inches(card_h),
            )
            apply_solid_fill(card, "#FFFFFF")
            card.line.color.rgb = _hex_rgb("#E2E8F0")
            card.line.width = Pt(0.75)
            if len(card.adjustments) > 0:
                card.adjustments[0] = 0.06
            apply_shadow(card, opacity=0.08, blur_pt=10, distance_pt=3)

            top_bar = slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE,
                Inches(cx + 0.2),
                Inches(card_y + 0.22),
                Inches(0.55),
                Inches(0.06),
            )
            apply_solid_fill(top_bar, slots[i % len(slots)], theme_colors=session.theme_colors)
            top_bar.line.fill.background()

            tb_v = slide.shapes.add_textbox(
                Inches(cx + 0.22), Inches(card_y + 0.55), Inches(card_w - 0.44), Inches(0.95)
            )
            apply_text_content(
                tb_v.text_frame,
                str(m.get("value", "")),
                font_name=font,
                font_size_pt=36,
                color=slots[i % len(slots)],
                bold=True,
                theme_colors=session.theme_colors,
            )

            tb_l = slide.shapes.add_textbox(
                Inches(cx + 0.22), Inches(card_y + 1.55), Inches(card_w - 0.44), Inches(0.65)
            )
            apply_text_content(
                tb_l.text_frame,
                str(m.get("label", "")),
                font_name=font,
                font_size_pt=14,
                color="dk1",
                bold=True,
                theme_colors=session.theme_colors,
            )

            delta = m.get("delta")
            if delta:
                tb_d = slide.shapes.add_textbox(
                    Inches(cx + 0.22), Inches(card_y + 2.18), Inches(card_w - 0.44), Inches(0.35)
                )
                apply_text_content(
                    tb_d.text_frame,
                    str(delta),
                    font_name=font,
                    font_size_pt=11,
                    color="accent3",
                    theme_colors=session.theme_colors,
                )

        _add_footer(session, slide, idx, footer)
        if notes:
            slide.notes_slide.notes_text_frame.text = notes
        return {"slide_index": idx, "builder": "kpi", "metric_count": n}


def build_cards_slide(
    title: str,
    cards: list[dict[str, str]],
    *,
    subtitle: str | None = None,
    columns: int | None = None,
    footer: str | None = None,
    notes: str | None = None,
    deck_id: str | None = None,
) -> dict[str, Any]:
    """Create a responsive grid of clean flat cards (each card: {heading, body})."""
    session = STORE.get(deck_id)
    count = len(cards)
    cols = columns or (2 if count <= 4 else 3)
    rows = (count + cols - 1) // cols

    with session.lock:
        session.snapshot()
        idx, slide = _blank_slide(session)
        apply_slide_background_solid(slide, "lt2", session.theme_colors)
        y_start = _add_header(session, slide, title, subtitle)

        w = session.prs.slide_width.inches
        h = session.prs.slide_height.inches
        gx, gy = 0.28, 0.28
        card_w = (w - 1.3 - gx * (cols - 1)) / cols
        avail_h = h - y_start - 0.65
        card_h = (avail_h - gy * (rows - 1)) / rows
        font = session.default_font
        slots = ["accent1", "accent2", "accent3", "accent4", "accent5", "accent6"]

        for i, item in enumerate(cards):
            r, c = divmod(i, cols)
            cx = 0.65 + c * (card_w + gx)
            cy = y_start + r * (card_h + gy)
            card = slide.shapes.add_shape(
                MSO_SHAPE.ROUNDED_RECTANGLE, Inches(cx), Inches(cy), Inches(card_w), Inches(card_h)
            )
            apply_solid_fill(card, "#FFFFFF")
            card.line.color.rgb = _hex_rgb("#E2E8F0")
            card.line.width = Pt(0.75)
            if len(card.adjustments) > 0:
                card.adjustments[0] = 0.05

            pill = slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE,
                Inches(cx + 0.22),
                Inches(cy + 0.22),
                Inches(0.08),
                Inches(0.32),
            )
            apply_solid_fill(pill, slots[i % len(slots)], theme_colors=session.theme_colors)
            pill.line.fill.background()

            tb_h = slide.shapes.add_textbox(
                Inches(cx + 0.40), Inches(cy + 0.18), Inches(card_w - 0.62), Inches(0.42)
            )
            apply_text_content(
                tb_h.text_frame,
                str(item.get("heading", "")),
                font_name=font,
                font_size_pt=15,
                color="dk1",
                bold=True,
                theme_colors=session.theme_colors,
            )

            tb_b = slide.shapes.add_textbox(
                Inches(cx + 0.22), Inches(cy + 0.68), Inches(card_w - 0.44), Inches(card_h - 0.85)
            )
            apply_text_content(
                tb_b.text_frame,
                str(item.get("body", "")),
                font_name=font,
                font_size_pt=12,
                color="dk2",
                line_spacing=1.28,
                theme_colors=session.theme_colors,
            )

        _add_footer(session, slide, idx, footer)
        if notes:
            slide.notes_slide.notes_text_frame.text = notes
        return {"slide_index": idx, "builder": "cards", "card_count": count}


def build_two_column_slide(
    title: str,
    left_heading: str,
    left_bullets: list[str],
    right_heading: str,
    right_bullets: list[str],
    *,
    subtitle: str | None = None,
    footer: str | None = None,
    notes: str | None = None,
    deck_id: str | None = None,
) -> dict[str, Any]:
    """Create a balanced two-column comparison slide."""
    session = STORE.get(deck_id)
    with session.lock:
        session.snapshot()
        idx, slide = _blank_slide(session)
        apply_slide_background_solid(slide, "lt1", session.theme_colors)
        y_start = _add_header(session, slide, title, subtitle)

        w = session.prs.slide_width.inches
        h = session.prs.slide_height.inches
        col_w = (w - 1.75) / 2
        col_h = h - y_start - 0.72
        font = session.default_font

        for i, (cx, heading, bullets, accent) in enumerate(
            [
                (0.65, left_heading, left_bullets, "accent1"),
                (0.65 + col_w + 0.45, right_heading, right_bullets, "accent2"),
            ]
        ):
            hdr = slide.shapes.add_shape(
                MSO_SHAPE.ROUNDED_RECTANGLE, Inches(cx), Inches(y_start), Inches(col_w), Inches(0.5)
            )
            apply_solid_fill(hdr, accent, theme_colors=session.theme_colors)
            hdr.line.fill.background()
            if len(hdr.adjustments) > 0:
                hdr.adjustments[0] = 0.12
            acc_hex, _ = resolve_color(accent, session.theme_colors)
            apply_text_content(
                hdr.text_frame,
                heading,
                font_name=font,
                font_size_pt=14,
                color=ensure_min_contrast("#FFFFFF", acc_hex, 3.0),
                bold=True,
                align="left",
                vertical_anchor="middle",
                margin_pt=(12, 4, 12, 4),
            )

            box = slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE,
                Inches(cx),
                Inches(y_start + 0.58),
                Inches(col_w),
                Inches(col_h - 0.58),
            )
            apply_no_fill(box)
            box.line.fill.background()
            apply_text_content(
                box.text_frame,
                "\n".join(bullets),
                font_name=font,
                font_size_pt=13.5,
                color="dk1",
                line_spacing=1.35,
                space_after_pt=8,
                bullets=True,
                bullet_color=acc_hex,
                margin_pt=(8, 8, 8, 6),
                theme_colors=session.theme_colors,
            )

        _add_footer(session, slide, idx, footer)
        if notes:
            slide.notes_slide.notes_text_frame.text = notes
        return {"slide_index": idx, "builder": "two_column"}


def build_timeline_slide(
    title: str,
    steps: list[dict[str, str]],
    *,
    subtitle: str | None = None,
    footer: str | None = None,
    notes: str | None = None,
    deck_id: str | None = None,
) -> dict[str, Any]:
    """Create a horizontal process/roadmap timeline (each step: {label, heading, detail})."""
    session = STORE.get(deck_id)
    n = max(2, min(6, len(steps)))
    with session.lock:
        session.snapshot()
        idx, slide = _blank_slide(session)
        apply_slide_background_solid(slide, "lt1", session.theme_colors)
        y_start = _add_header(session, slide, title, subtitle, eyebrow="Roadmap")

        w = session.prs.slide_width.inches
        line_y = y_start + 1.15
        font = session.default_font

        # Horizontal connector line
        line = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Inches(0.95), Inches(line_y), Inches(w - 1.9), Inches(0.05)
        )
        apply_solid_fill(line, "accent1", theme_colors=session.theme_colors)
        line.line.fill.background()

        step_w = (w - 1.3) / n
        for i, st in enumerate(steps[:n]):
            cx = 0.65 + i * step_w
            dot_x = cx + step_w / 2 - 0.24
            dot = slide.shapes.add_shape(
                MSO_SHAPE.OVAL, Inches(dot_x), Inches(line_y - 0.215), Inches(0.48), Inches(0.48)
            )
            apply_solid_fill(dot, "accent1", theme_colors=session.theme_colors)
            dot.line.color.rgb = _hex_rgb("#FFFFFF")
            dot.line.width = Pt(2)
            apply_text_content(
                dot.text_frame,
                str(i + 1),
                font_name=font,
                font_size_pt=13,
                color="#FFFFFF",
                bold=True,
                align="center",
                vertical_anchor="middle",
            )

            tb_lbl = slide.shapes.add_textbox(
                Inches(cx + 0.08), Inches(line_y - 0.68), Inches(step_w - 0.16), Inches(0.32)
            )
            apply_text_content(
                tb_lbl.text_frame,
                str(st.get("label", "")),
                font_name=font,
                font_size_pt=11,
                color="accent2",
                bold=True,
                align="center",
                theme_colors=session.theme_colors,
            )

            tb_h = slide.shapes.add_textbox(
                Inches(cx + 0.08), Inches(line_y + 0.45), Inches(step_w - 0.16), Inches(0.48)
            )
            apply_text_content(
                tb_h.text_frame,
                str(st.get("heading", "")),
                font_name=font,
                font_size_pt=13,
                color="dk1",
                bold=True,
                align="center",
                theme_colors=session.theme_colors,
            )

            tb_d = slide.shapes.add_textbox(
                Inches(cx + 0.08), Inches(line_y + 0.98), Inches(step_w - 0.16), Inches(1.5)
            )
            apply_text_content(
                tb_d.text_frame,
                str(st.get("detail", "")),
                font_name=font,
                font_size_pt=11,
                color="dk2",
                align="center",
                line_spacing=1.25,
                theme_colors=session.theme_colors,
            )

        _add_footer(session, slide, idx, footer)
        if notes:
            slide.notes_slide.notes_text_frame.text = notes
        return {"slide_index": idx, "builder": "timeline", "step_count": n}


def build_chart_slide(
    title: str,
    chart_type: str,
    categories: list[str],
    series: list[dict[str, Any]],
    *,
    subtitle: str | None = None,
    takeaway: str | None = None,
    show_data_labels: bool = True,
    footer: str | None = None,
    notes: str | None = None,
    deck_id: str | None = None,
) -> dict[str, Any]:
    session = STORE.get(deck_id)
    with session.lock:
        session.snapshot()
        idx, slide = _blank_slide(session)
        apply_slide_background_solid(slide, "lt1", session.theme_colors)
        y_start = _add_header(session, slide, title, subtitle)
        w = session.prs.slide_width.inches
        h = session.prs.slide_height.inches
        chart_w = w - (4.0 if takeaway else 1.3)
        chart_h = h - y_start - 0.72
        if takeaway:
            tb = slide.shapes.add_textbox(
                Inches(0.65 + chart_w + 0.3),
                Inches(y_start + 0.25),
                Inches(2.4),
                Inches(chart_h - 0.4),
            )
            apply_text_content(
                tb.text_frame,
                takeaway,
                font_name=session.default_font,
                font_size_pt=13,
                color="dk2",
                line_spacing=1.35,
                theme_colors=session.theme_colors,
            )
        _add_footer(session, slide, idx, footer)
        if notes:
            slide.notes_slide.notes_text_frame.text = notes
        add_chart_impl(
            idx,
            chart_type,
            categories,
            series,
            0.65,
            y_start,
            chart_w,
            chart_h,
            has_legend=len(series) > 1 or chart_type in ("pie", "doughnut"),
            show_data_labels=show_data_labels,
            deck_id=deck_id,
            take_snapshot=False,
        )
    return {"slide_index": idx, "builder": "chart", "chart_type": chart_type}


def build_table_slide(
    title: str,
    rows: list[list[str]],
    *,
    subtitle: str | None = None,
    footer: str | None = None,
    notes: str | None = None,
    deck_id: str | None = None,
) -> dict[str, Any]:
    session = STORE.get(deck_id)
    with session.lock:
        session.snapshot()
        idx, slide = _blank_slide(session)
        apply_slide_background_solid(slide, "lt1", session.theme_colors)
        y_start = _add_header(session, slide, title, subtitle)
        w = session.prs.slide_width.inches
        h = session.prs.slide_height.inches
        table_h = min(h - y_start - 0.75, max(1.8, len(rows) * 0.55))
        _add_footer(session, slide, idx, footer)
        if notes:
            slide.notes_slide.notes_text_frame.text = notes
        add_table_impl(
            idx, rows, 0.65, y_start + 0.1, w - 1.3, table_h, deck_id=deck_id, take_snapshot=False
        )
    return {"slide_index": idx, "builder": "table", "rows": len(rows)}


def build_quote_slide(
    quote: str,
    attribution: str,
    *,
    dark: bool = True,
    notes: str | None = None,
    deck_id: str | None = None,
) -> dict[str, Any]:
    session = STORE.get(deck_id)
    with session.lock:
        session.snapshot()
        idx, slide = _blank_slide(session)
        w = session.prs.slide_width.inches
        bg = "dk2" if dark else "lt2"
        fg = "#FFFFFF" if dark else "dk1"
        attr_fg = "#CBD5E1" if dark else "accent1"
        apply_slide_background_solid(slide, bg, session.theme_colors)

        mark = slide.shapes.add_textbox(Inches(1.1), Inches(1.1), Inches(1.4), Inches(1.8))
        apply_text_content(
            mark.text_frame,
            "“",
            font_name="Georgia",
            font_size_pt=96,
            color="#93C5FD" if dark else "accent1",
            bold=True,
            line_spacing=1.0,
            theme_colors=session.theme_colors,
        )

        tb_q = slide.shapes.add_textbox(Inches(1.4), Inches(2.2), Inches(w - 2.8), Inches(2.6))
        apply_text_content(
            tb_q.text_frame,
            quote,
            font_name="Georgia",
            font_size_pt=26,
            color=fg,
            italic=True,
            line_spacing=1.35,
            vertical_anchor="middle",
            theme_colors=session.theme_colors,
        )

        tb_a = slide.shapes.add_textbox(Inches(1.4), Inches(5.05), Inches(w - 2.8), Inches(0.5))
        apply_text_content(
            tb_a.text_frame,
            f"— {attribution}",
            font_name=session.default_font,
            font_size_pt=14,
            color=attr_fg,
            bold=True,
            theme_colors=session.theme_colors,
        )
        if notes:
            slide.notes_slide.notes_text_frame.text = notes
        return {"slide_index": idx, "builder": "quote"}


def _hex_rgb(hex_str: str):
    from slidegen_mcp.core.colors import hex_to_rgbcolor

    return hex_to_rgbcolor(hex_str)
