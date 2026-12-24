"""Tests for slidegen_mcp.qa (metrics, layout checks, and auto_fix)."""

from __future__ import annotations

from slidegen_mcp.qa.metrics import (
    estimate_text_height_pt,
    measure_text_width_pt,
    wrap_text_lines,
)


def test_font_metrics_and_wrapping():
    w_reg = measure_text_width_pt("Hello world", "Arial", 14.0)
    w_bold = measure_text_width_pt("Hello world", "Arial", 14.0, bold=True)
    w_cjk = measure_text_width_pt("日本語テスト", "Arial", 14.0)
    assert w_reg > 0
    assert w_bold >= w_reg
    assert w_cjk > w_reg * 0.8

    lines = wrap_text_lines("one two three four five six seven", 80.0, "Arial", 14.0)
    assert len(lines) >= 2
    est_h, wrapped = estimate_text_height_pt("one two three four five", 80.0, "Arial", 14.0)
    assert est_h > 14.0 and len(wrapped) >= 2


def test_layout_qa_detects_all_issue_types(catalog, deck_id):
    catalog.run("ppt_add_slide", {"deck_id": deck_id, "background_color": "#FFFFFF"})
    catalog.run(
        "ppt_add_textbox",
        {
            "deck_id": deck_id,
            "slide_index": 1,
            "text": "Lorem ipsum your title here and some extra words that definitely overflow this tiny box a",
            "left_in": 12.6,
            "top_in": 1.0,
            "width_in": 2.0,
            "height_in": 0.3,
            "color": "#EEEEEE",
            "font_size_pt": 14,
            "name": "BadBox",
        },
    )
    catalog.run(
        "ppt_add_textbox",
        {
            "deck_id": deck_id,
            "slide_index": 1,
            "text": "Tiny",
            "left_in": 1.0,
            "top_in": 1.0,
            "width_in": 1.0,
            "height_in": 0.3,
            "font_size_pt": 7,
            "name": "SmallText",
        },
    )
    catalog.run(
        "ppt_add_textbox",
        {
            "deck_id": deck_id,
            "slide_index": 1,
            "text": "Overlap target",
            "left_in": 1.1,
            "top_in": 1.05,
            "width_in": 2.0,
            "height_in": 0.5,
            "name": "Overlapper",
        },
    )
    qa = catalog.run("ppt_check_layout", {"deck_id": deck_id, "slide_index": 1})
    types = {i["type"] for i in qa["issues"]}
    assert "off_slide" in types
    assert "sample_text" in types
    assert "low_contrast" in types
    assert "text_overflow" in types
    assert "small_text" in types
    assert "text_overlap" in types

    fix = catalog.run("ppt_auto_fix_layout", {"deck_id": deck_id, "slide_index": 1})
    assert fix["fixed_count"] >= 1
    assert fix["remaining_issues"] <= fix["before_issues"]


def test_gradient_hero_and_quote_have_zero_qa_warnings(catalog, deck_id):
    catalog.run(
        "ppt_build_hero_slide",
        {
            "deck_id": deck_id,
            "title": "Clean Hero",
            "subtitle": "Readable",
            "eyebrow": "Tag",
            "dark": True,
        },
    )
    catalog.run(
        "ppt_build_quote_slide",
        {"deck_id": deck_id, "quote": "Clean quote.", "attribution": "Author", "dark": True},
    )
    qa = catalog.run("ppt_check_layout", {"deck_id": deck_id})
    assert qa["counts"]["error"] == 0
    assert qa["counts"]["warning"] == 0
