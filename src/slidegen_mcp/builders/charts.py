"""Native editable PowerPoint charts (no Excel required on macOS, Windows, or Linux)."""

from __future__ import annotations

from typing import Any

from pptx.chart.data import BubbleChartData, CategoryChartData, XyChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.util import Inches, Pt

from slidegen_mcp.builders.slides import find_shape, get_slide
from slidegen_mcp.core.colors import hex_to_rgbcolor, resolve_color
from slidegen_mcp.core.store import STORE

CHART_TYPE_MAP: dict[str, XL_CHART_TYPE] = {
    "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
    "column_stacked": XL_CHART_TYPE.COLUMN_STACKED,
    "bar": XL_CHART_TYPE.BAR_CLUSTERED,
    "bar_stacked": XL_CHART_TYPE.BAR_STACKED,
    "line": XL_CHART_TYPE.LINE_MARKERS,
    "line_plain": XL_CHART_TYPE.LINE,
    "area": XL_CHART_TYPE.AREA,
    "area_stacked": XL_CHART_TYPE.AREA_STACKED,
    "pie": XL_CHART_TYPE.PIE,
    "doughnut": XL_CHART_TYPE.DOUGHNUT,
    "scatter": XL_CHART_TYPE.XY_SCATTER,
    "scatter_lines": XL_CHART_TYPE.XY_SCATTER_LINES,
    "bubble": XL_CHART_TYPE.BUBBLE,
}

LEGEND_MAP = {
    "bottom": XL_LEGEND_POSITION.BOTTOM,
    "top": XL_LEGEND_POSITION.TOP,
    "left": XL_LEGEND_POSITION.LEFT,
    "right": XL_LEGEND_POSITION.RIGHT,
}


def add_chart_impl(
    slide_index: int,
    chart_type: str,
    categories: list[str],
    series: list[dict[str, Any]],
    left_in: float,
    top_in: float,
    width_in: float,
    height_in: float,
    *,
    title: str | None = None,
    has_legend: bool = True,
    legend_position: str = "bottom",
    show_data_labels: bool = False,
    series_colors: list[str] | None = None,
    font_name: str | None = None,
    deck_id: str | None = None,
    take_snapshot: bool = True,
) -> dict[str, Any]:
    """Internal implementation for adding a native editable PowerPoint chart via OOXML."""
    session = STORE.get(deck_id)
    ct = CHART_TYPE_MAP.get(chart_type.strip().lower(), XL_CHART_TYPE.COLUMN_CLUSTERED)
    is_xy = ct in (XL_CHART_TYPE.XY_SCATTER, XL_CHART_TYPE.XY_SCATTER_LINES)
    is_bubble = ct == XL_CHART_TYPE.BUBBLE

    if is_xy:
        chart_data: Any = XyChartData()
        for s in series:
            xy_ser = chart_data.add_series(str(s["name"]))
            xs = s.get("x_values") or list(range(1, len(s.get("values", [])) + 1))
            ys = s.get("values", [])
            for x_val, y_val in zip(xs, ys, strict=False):
                xy_ser.add_data_point(float(x_val), float(y_val))
    elif is_bubble:
        chart_data = BubbleChartData()
        for s in series:
            b_ser = chart_data.add_series(str(s["name"]))
            xs = s.get("x_values") or list(range(1, len(s.get("values", [])) + 1))
            ys = s.get("values", [])
            sizes = s.get("sizes") or [10.0] * len(ys)
            for x_val, y_val, sz in zip(xs, ys, sizes, strict=False):
                b_ser.add_data_point(float(x_val), float(y_val), float(sz))
    else:
        chart_data = CategoryChartData()
        chart_data.categories = categories
        for s in series:
            chart_data.add_series(str(s["name"]), list(s["values"]))

    palette_slots = ["accent1", "accent2", "accent3", "accent4", "accent5", "accent6"]
    with session.lock:
        slide = get_slide(session, slide_index)
        if take_snapshot:
            session.snapshot()
        gf = slide.shapes.add_chart(
            ct, Inches(left_in), Inches(top_in), Inches(width_in), Inches(height_in), chart_data
        )
        chart = gf.chart
        if title:
            chart.has_title = True
            chart.chart_title.text_frame.text = title
            for run in chart.chart_title.text_frame.paragraphs[0].runs:
                run.font.name = font_name or session.default_font
                run.font.size = Pt(14)
        else:
            chart.has_title = False

        chart.has_legend = has_legend
        if has_legend:
            chart.legend.position = LEGEND_MAP.get(
                legend_position.lower(), XL_LEGEND_POSITION.BOTTOM
            )
            chart.legend.include_in_layout = False
            chart.legend.font.size = Pt(10)
            chart.legend.font.name = font_name or session.default_font

        for idx, ser in enumerate(chart.series):
            color_spec = (
                series_colors[idx]
                if series_colors and idx < len(series_colors)
                else palette_slots[idx % len(palette_slots)]
            )
            hex_val, _ = resolve_color(color_spec, session.theme_colors)
            if ct in (
                XL_CHART_TYPE.LINE_MARKERS,
                XL_CHART_TYPE.LINE,
                XL_CHART_TYPE.XY_SCATTER_LINES,
            ):
                ser.format.line.color.rgb = hex_to_rgbcolor(hex_val)
                ser.format.line.width = Pt(2.5)
            elif ct == XL_CHART_TYPE.XY_SCATTER:
                ser.marker.format.fill.solid()
                ser.marker.format.fill.fore_color.rgb = hex_to_rgbcolor(hex_val)
            elif ct not in (XL_CHART_TYPE.PIE, XL_CHART_TYPE.DOUGHNUT):
                ser.format.fill.solid()
                ser.format.fill.fore_color.rgb = hex_to_rgbcolor(hex_val)
            else:
                for p_idx in range(len(categories)):
                    pt_hex, _ = resolve_color(
                        palette_slots[p_idx % len(palette_slots)], session.theme_colors
                    )
                    pt = ser.points[p_idx]
                    pt.format.fill.solid()
                    pt.format.fill.fore_color.rgb = hex_to_rgbcolor(pt_hex)

        if show_data_labels:
            plot = chart.plots[0]
            plot.has_data_labels = True
            plot.data_labels.font.size = Pt(10)
            plot.data_labels.font.name = font_name or session.default_font

        return {
            "shape_name": gf.name,
            "shape_id": gf.shape_id,
            "chart_type": chart_type,
            "series_count": len(series),
            "category_count": len(categories),
        }


def add_chart(
    slide_index: int,
    chart_type: str,
    categories: list[str],
    series: list[dict[str, Any]],
    left_in: float,
    top_in: float,
    width_in: float,
    height_in: float,
    *,
    title: str | None = None,
    has_legend: bool = True,
    legend_position: str = "bottom",
    show_data_labels: bool = False,
    series_colors: list[str] | None = None,
    font_name: str | None = None,
    deck_id: str | None = None,
) -> dict[str, Any]:
    """Add a native editable PowerPoint chart directly via OOXML."""
    return add_chart_impl(
        slide_index,
        chart_type,
        categories,
        series,
        left_in,
        top_in,
        width_in,
        height_in,
        title=title,
        has_legend=has_legend,
        legend_position=legend_position,
        show_data_labels=show_data_labels,
        series_colors=series_colors,
        font_name=font_name,
        deck_id=deck_id,
        take_snapshot=True,
    )


def update_chart_data(
    slide_index: int,
    shape_name: str,
    categories: list[str],
    series: list[dict[str, Any]],
    *,
    deck_id: str | None = None,
) -> dict[str, Any]:
    """Replace an existing chart's data in place without launching Excel."""
    session = STORE.get(deck_id)
    with session.lock:
        slide = get_slide(session, slide_index)
        sh = find_shape(slide, shape_name, slide_index)
        if not sh.has_chart:
            raise ValueError(f"Shape '{shape_name}' is not a chart.")
        session.snapshot()
        chart_data = CategoryChartData()
        chart_data.categories = categories
        for s in series:
            chart_data.add_series(str(s["name"]), list(s["values"]))
        sh.chart.replace_data(chart_data)
        return {
            "shape_name": sh.name,
            "series_count": len(series),
            "category_count": len(categories),
        }
