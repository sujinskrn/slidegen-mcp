"""Tests for deck, slides, shapes, text_ops, charts, tables, layout_ops, and semantic builders."""

from __future__ import annotations

from pathlib import Path

import pytest


def test_deck_and_slides_lifecycle(catalog, deck_id, tmp_path: Path):
    assert (
        catalog.run("ppt_set_metadata", {"deck_id": deck_id, "title": "Deck T", "author": "A"})[
            "title"
        ]
        == "Deck T"
    )
    assert "presets" in catalog.run("ppt_list_theme_presets")
    assert "theme_colors" in catalog.run(
        "ppt_set_theme_colors", {"deck_id": deck_id, "preset": "tailwind"}
    )
    assert catalog.run("ppt_activate_presentation", {"deck_id": deck_id})["deck_id"] == deck_id
    assert len(catalog.run("ppt_list_presentations")["presentations"]) >= 1
    assert catalog.run("ppt_get_presentation_info", {"deck_id": deck_id})["deck_id"] == deck_id

    catalog.run("ppt_add_slide", {"deck_id": deck_id, "background_color": "#FFFFFF", "notes": "N1"})
    catalog.run("ppt_add_slide", {"deck_id": deck_id})
    assert (
        catalog.run("ppt_duplicate_slide", {"deck_id": deck_id, "slide_index": 1})[
            "new_slide_index"
        ]
        == 3
    )
    assert (
        catalog.run("ppt_move_slide", {"deck_id": deck_id, "from_index": 3, "to_index": 2})[
            "moved_to"
        ]
        == 2
    )
    assert (
        catalog.run("ppt_delete_slide", {"deck_id": deck_id, "slide_index": 3})["slide_count"] == 2
    )
    assert (
        catalog.run("ppt_set_slide_notes", {"deck_id": deck_id, "slide_index": 2, "notes": "N2"})[
            "notes_length"
        ]
        == 2
    )
    assert (
        catalog.run("ppt_get_slide_notes", {"deck_id": deck_id, "slide_index": 2})["notes"] == "N2"
    )
    assert catalog.run("ppt_list_slides", {"deck_id": deck_id})["slide_count"] == 2
    assert "## Slide 1" in catalog.run("ppt_extract_markdown", {"deck_id": deck_id})["markdown"]

    p = tmp_path / "life.pptx"
    assert (
        catalog.run("ppt_save_presentation", {"deck_id": deck_id, "path": str(p)})["valid"] is True
    )
    reopened = catalog.run("ppt_open_presentation", {"path": str(p), "deck_id": f"{deck_id}_ro"})
    assert reopened["slide_count"] == 2
    catalog.run("ppt_close_presentation", {"deck_id": f"{deck_id}_ro"})


def test_shapes_text_and_layout_ops(catalog, deck_id, sample_png: Path):
    catalog.run("ppt_add_slide", {"deck_id": deck_id})
    catalog.run(
        "ppt_add_textbox",
        {
            "deck_id": deck_id,
            "slide_index": 1,
            "text": "Hello\vWorld\nSecond",
            "left_in": 1,
            "top_in": 1,
            "width_in": 3,
            "height_in": 1,
            "name": "TB1",
            "bullets": True,
        },
    )
    catalog.run(
        "ppt_add_shape",
        {
            "deck_id": deck_id,
            "slide_index": 1,
            "shape_type": "oval",
            "left_in": 5,
            "top_in": 1.3,
            "width_in": 1.5,
            "height_in": 1.0,
            "text": "Hello",
            "name": "S2",
        },
    )
    catalog.run(
        "ppt_add_shape",
        {
            "deck_id": deck_id,
            "slide_index": 1,
            "shape_type": "diamond",
            "left_in": 9,
            "top_in": 1.1,
            "width_in": 1.5,
            "height_in": 1.0,
            "name": "S3",
        },
    )
    catalog.run(
        "ppt_add_line",
        {"deck_id": deck_id, "slide_index": 1, "x1_in": 1, "y1_in": 3, "x2_in": 10, "y2_in": 3},
    )
    catalog.run(
        "ppt_add_picture",
        {
            "deck_id": deck_id,
            "slide_index": 1,
            "image_path": str(sample_png),
            "left_in": 1,
            "top_in": 3.5,
            "width_in": 2.0,
            "alt_text": "Swatch",
        },
    )

    # Update, format run, paragraph style, find/replace (case-insensitive)
    assert (
        catalog.run(
            "ppt_update_shape",
            {"deck_id": deck_id, "slide_index": 1, "shape_name": "S3", "alt_text": "Diamond"},
        )["updated"]
        == "S3"
    )
    assert (
        catalog.run(
            "ppt_format_text_run",
            {
                "deck_id": deck_id,
                "slide_index": 1,
                "shape_name": "TB1",
                "bold": True,
                "italic": True,
                "underline": True,
                "letter_spacing_pt": 1.0,
            },
        )["shape_name"]
        == "TB1"
    )
    assert (
        catalog.run(
            "ppt_set_paragraph_style",
            {
                "deck_id": deck_id,
                "slide_index": 1,
                "shape_name": "TB1",
                "line_spacing": 1.3,
                "space_after_pt": 4,
                "rtl": False,
            },
        )["paragraphs_updated"]
        == 2
    )
    rep = catalog.run(
        "ppt_find_and_replace",
        {"deck_id": deck_id, "find_text": "hello", "replace_text": "Hi", "match_case": False},
    )
    assert rep["replacements"] == 2

    # Align (all modes), distribute, z-order, duplicate, delete
    for mode in ("left", "right", "center", "top", "bottom", "middle"):
        assert (
            catalog.run(
                "ppt_align_shapes",
                {
                    "deck_id": deck_id,
                    "slide_index": 1,
                    "shape_names": ["TB1", "S2"],
                    "alignment": mode,
                },
            )["mode"]
            == mode
        )
    assert (
        catalog.run(
            "ppt_distribute_shapes",
            {
                "deck_id": deck_id,
                "slide_index": 1,
                "shape_names": ["TB1", "S2", "S3"],
                "direction": "horizontal",
            },
        )["direction"]
        == "horizontal"
    )
    assert (
        catalog.run(
            "ppt_distribute_shapes",
            {
                "deck_id": deck_id,
                "slide_index": 1,
                "shape_names": ["TB1", "S2", "S3"],
                "direction": "vertical",
            },
        )["direction"]
        == "vertical"
    )
    assert (
        catalog.run(
            "ppt_set_z_order",
            {"deck_id": deck_id, "slide_index": 1, "shape_name": "S2", "position": "back"},
        )["position"]
        == "back"
    )
    assert (
        catalog.run(
            "ppt_set_z_order",
            {"deck_id": deck_id, "slide_index": 1, "shape_name": "S2", "position": "front"},
        )["position"]
        == "front"
    )
    dup = catalog.run(
        "ppt_duplicate_shape",
        {"deck_id": deck_id, "slide_index": 1, "shape_name": "S3", "new_name": "S3_Copy"},
    )
    assert (
        catalog.run(
            "ppt_delete_shape",
            {"deck_id": deck_id, "slide_index": 1, "shape_name": dup["shape_name"]},
        )["deleted"]
        == "S3_Copy"
    )


@pytest.mark.parametrize(
    "chart_type",
    ["column", "column_stacked", "bar", "bar_stacked", "line", "area", "pie", "doughnut"],
)
def test_all_chart_types_and_update(catalog, deck_id, chart_type):
    catalog.run("ppt_add_slide", {"deck_id": deck_id})
    ch = catalog.run(
        "ppt_add_chart",
        {
            "deck_id": deck_id,
            "slide_index": 1,
            "chart_type": chart_type,
            "categories": ["A", "B", "C"],
            "series": [{"name": "S1", "values": [10, 20, 30]}],
            "left_in": 1,
            "top_in": 1,
            "width_in": 6,
            "height_in": 4,
            "title": "T",
            "show_data_labels": True,
        },
    )
    assert ch["chart_type"] == chart_type
    upd = catalog.run(
        "ppt_update_chart_data",
        {
            "deck_id": deck_id,
            "slide_index": 1,
            "shape_name": ch["shape_name"],
            "categories": ["A", "B"],
            "series": [{"name": "S1", "values": [5, 15]}],
        },
    )
    assert upd["category_count"] == 2


def test_tables_and_semantic_builders(catalog, deck_id):
    catalog.run(
        "ppt_build_hero_slide",
        {"deck_id": deck_id, "title": "Hero", "dark": True, "eyebrow": "E", "subtitle": "S"},
    )
    catalog.run("ppt_build_hero_slide", {"deck_id": deck_id, "title": "Hero Light", "dark": False})
    catalog.run(
        "ppt_build_kpi_slide",
        {
            "deck_id": deck_id,
            "title": "KPI",
            "metrics": [{"value": "99%", "label": "Up", "delta": "+2%"}],
        },
    )
    catalog.run(
        "ppt_build_cards_slide",
        {
            "deck_id": deck_id,
            "title": "Cards",
            "cards": [{"heading": "A", "body": "B"}, {"heading": "C", "body": "D"}],
        },
    )
    catalog.run(
        "ppt_build_two_column_slide",
        {
            "deck_id": deck_id,
            "title": "Compare",
            "left_heading": "L",
            "left_bullets": ["1"],
            "right_heading": "R",
            "right_bullets": ["2"],
        },
    )
    catalog.run(
        "ppt_build_timeline_slide",
        {
            "deck_id": deck_id,
            "title": "Road",
            "steps": [
                {"label": "Q1", "heading": "H1", "detail": "D1"},
                {"label": "Q2", "heading": "H2", "detail": "D2"},
            ],
        },
    )
    catalog.run(
        "ppt_build_chart_slide",
        {
            "deck_id": deck_id,
            "title": "Chart",
            "chart_type": "line",
            "categories": ["X", "Y"],
            "series": [{"name": "V", "values": [1, 3]}],
            "takeaway": "Up",
        },
    )
    tb = catalog.run(
        "ppt_build_table_slide",
        {"deck_id": deck_id, "title": "Table", "rows": [["H1", "H2"], ["A", "B"], ["C", "D"]]},
    )
    assert tb["rows"] == 3
    catalog.run(
        "ppt_build_quote_slide",
        {"deck_id": deck_id, "quote": "Quote", "attribution": "Attr", "dark": False},
    )

    # Edit cell & merge on table slide (index 8)
    shapes = catalog.run("ppt_list_shapes", {"deck_id": deck_id, "slide_index": 8})["shapes"]
    tname = next(s["name"] for s in shapes if "TABLE" in s["type"])
    assert (
        catalog.run(
            "ppt_update_table_cell",
            {
                "deck_id": deck_id,
                "slide_index": 8,
                "shape_name": tname,
                "row_index": 1,
                "col_index": 0,
                "text": "Z",
                "bold": True,
            },
        )["text"]
        == "Z"
    )
    assert catalog.run(
        "ppt_merge_table_cells",
        {
            "deck_id": deck_id,
            "slide_index": 8,
            "shape_name": tname,
            "start_row": 2,
            "start_col": 0,
            "end_row": 2,
            "end_col": 1,
        },
    )["merged"] == [2, 0, 2, 1]
