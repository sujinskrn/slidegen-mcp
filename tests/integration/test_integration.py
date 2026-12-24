"""Integration tests: catalog mode, full server mode, showcase deck, benchmark & Quick Look."""

from __future__ import annotations

import time
from pathlib import Path

from conftest import assert_qlmanage_ok
from pptx import Presentation

from slidegen_mcp.core.atomic import validate_pptx_bytes
from slidegen_mcp.server import create_server


def test_catalog_mode_and_full_mode_server(catalog, monkeypatch):
    summary = catalog.describe()
    assert summary["tool_count"] >= 50
    detail = catalog.describe(["ppt_build_hero_slide", "ppt_nonexistent"])
    assert "ppt_build_hero_slide" in detail["tools"]
    assert "ppt_nonexistent" in detail["unknown"]

    res = catalog.run_steps(
        [
            {"tool": "ppt_create_presentation", "params": {"deck_id": "ref_int"}},
            {"tool": "ppt_add_slide", "params": {"deck_id": "$prev.deck_id"}},
            {"tool": "ppt_unknown", "params": {}},
        ]
    )
    assert res["ok"] is False and res["failed_step"] == 3 and res["resume_from"] == 3
    catalog.run("ppt_close_presentation", {"deck_id": "ref_int"})

    monkeypatch.setenv("SLIDEGEN_TOOL_MODE", "catalog")
    assert create_server() is not None
    monkeypatch.setenv("SLIDEGEN_TOOL_MODE", "full")
    assert create_server() is not None


def test_full_showcase_deck_speed_ooxml_and_qlmanage(catalog, tmp_path: Path):
    out_file = tmp_path / "showcase.pptx"
    t0 = time.perf_counter()
    res = catalog.run_steps(
        [
            {
                "tool": "ppt_create_presentation",
                "params": {
                    "deck_id": "show",
                    "theme": "corporate_blue",
                    "title": "Showcase — Ümlauts & 日本語 🚀",
                },
            },
            {
                "tool": "ppt_build_hero_slide",
                "params": {
                    "title": "SlideGen",
                    "subtitle": "Pure OOXML",
                    "eyebrow": "Demo",
                    "dark": True,
                    "notes": "Opening notes",
                },
            },
            {
                "tool": "ppt_build_kpi_slide",
                "params": {
                    "title": "KPIs",
                    "metrics": [
                        {"value": "<60ms", "label": "Speed"},
                        {"value": "0", "label": "Office"},
                    ],
                },
            },
            {
                "tool": "ppt_build_cards_slide",
                "params": {
                    "title": "Cards",
                    "cards": [
                        {"heading": "A", "body": "1"},
                        {"heading": "B", "body": "2"},
                        {"heading": "C", "body": "3"},
                        {"heading": "D", "body": "4"},
                    ],
                },
            },
            {
                "tool": "ppt_build_two_column_slide",
                "params": {
                    "title": "Vs",
                    "left_heading": "Old",
                    "left_bullets": ["Slow"],
                    "right_heading": "New",
                    "right_bullets": ["Fast"],
                },
            },
            {
                "tool": "ppt_build_timeline_slide",
                "params": {
                    "title": "Plan",
                    "steps": [
                        {"label": "M1", "heading": "Core", "detail": "OK"},
                        {"label": "M2", "heading": "QA", "detail": "OK"},
                    ],
                },
            },
            {
                "tool": "ppt_build_chart_slide",
                "params": {
                    "title": "Growth",
                    "chart_type": "column",
                    "categories": ["Q1", "Q2"],
                    "series": [{"name": "Users", "values": [10, 40]}],
                    "takeaway": "4x",
                },
            },
            {
                "tool": "ppt_build_table_slide",
                "params": {
                    "title": "Matrix",
                    "rows": [["Feature", "Mac", "Win"], ["Charts", "Yes", "Yes"]],
                },
            },
            {
                "tool": "ppt_build_quote_slide",
                "params": {"quote": "Fast and portable.", "attribution": "Team", "dark": True},
            },
            {
                "tool": "ppt_set_transition",
                "params": {"slide_index": 2, "transition": "morph", "duration_ms": 600},
            },
            {
                "tool": "ppt_add_comment",
                "params": {"slide_index": 1, "text": "Great!", "x_pt": 80, "y_pt": 50},
            },
            {"tool": "ppt_add_section", "params": {"name": "Main", "slide_indices": [1, 2, 3, 4]}},
            {"tool": "ppt_save_presentation", "params": {"path": str(out_file)}},
        ],
        defaults={"deck_id": "show"},
    )
    elapsed_ms = (time.perf_counter() - t0) * 1000.0

    assert res["ok"] is True, res
    assert elapsed_ms < 2000.0, f"Too slow: {elapsed_ms:.1f}ms"
    assert validate_pptx_bytes(out_file.read_bytes())["slide_count"] == 8

    qa = catalog.run("ppt_check_layout", {"deck_id": "show"})
    assert qa["counts"]["error"] == 0 and qa["counts"]["warning"] == 0, qa["issues"]

    prs = Presentation(str(out_file))
    assert len(prs.slides) == 8
    assert prs.core_properties.title == "Showcase — Ümlauts & 日本語 🚀"

    assert_qlmanage_ok(out_file, tmp_path)
    catalog.run("ppt_close_presentation", {"deck_id": "show"})


def test_bundled_skills(catalog):
    listing = catalog.run("ppt_read_skill")
    assert "slide-design" in listing["skills"]
    assert "deck-storytelling" in listing["skills"]
    guide = catalog.run("ppt_read_skill", {"name": "slide-design"})
    assert "13.333" in guide["content"]
    missing = catalog.run("ppt_read_skill", {"name": "unknown-skill"})
    assert "error" in missing
