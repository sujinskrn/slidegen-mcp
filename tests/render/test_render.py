"""Tests for slidegen_mcp.render (capabilities, wireframe SVG, LibreOffice graceful error)."""

from __future__ import annotations

from pathlib import Path


def test_capabilities_detection(catalog):
    caps = catalog.run("ppt_get_capabilities")
    assert caps["engine"] == "pure_ooxml"
    assert caps["requires_office"] is False
    assert caps["available"]["wireframe_svg"] is True
    assert caps["safe_fonts_count"] >= 10


def test_wireframe_svg_inline_and_file(catalog, deck_id, tmp_path: Path):
    catalog.run(
        "ppt_build_kpi_slide",
        {"deck_id": deck_id, "title": "Metrics", "metrics": [{"value": "42", "label": "Score"}]},
    )
    inline = catalog.run("ppt_render_wireframe_svg", {"deck_id": deck_id, "slide_index": 1})
    assert "<svg" in inline["svg"] and "Metrics" in inline["svg"]

    svg_path = tmp_path / "slide1.svg"
    written = catalog.run(
        "ppt_render_wireframe_svg",
        {"deck_id": deck_id, "slide_index": 1, "output_path": str(svg_path)},
    )
    assert svg_path.exists() and written["bytes"] > 100


def test_safe_fonts_tool(catalog):
    res = catalog.run("ppt_list_safe_fonts")
    names = {f["name"] for f in res["fonts"]}
    assert "Arial" in names and "Calibri" in names


def test_render_auto_falls_back_cleanly(catalog, deck_id, tmp_path: Path):
    catalog.run("ppt_build_hero_slide", {"deck_id": deck_id, "title": "Hello"})
    catalog.run(
        "ppt_build_quote_slide", {"deck_id": deck_id, "quote": "World", "attribution": "Me"}
    )
    res = catalog.run("ppt_render_auto", {"deck_id": deck_id, "output_dir": str(tmp_path / "auto")})
    assert res["slide_count"] == 2
    assert len(res["paths"]) == 2
    assert all(Path(p).exists() for p in res["paths"])


def test_render_explicit_wireframe_preference(catalog, deck_id, tmp_path: Path):
    catalog.run("ppt_build_hero_slide", {"deck_id": deck_id, "title": "Pref"})
    res = catalog.run(
        "ppt_render_auto",
        {"deck_id": deck_id, "output_dir": str(tmp_path / "wf"), "prefer": "wireframe_svg"},
    )
    assert res["renderer"] == "wireframe_svg"
    assert res["paths"][0].endswith("slide_01.svg")


def test_native_renderers_graceful_when_missing(catalog, deck_id, tmp_path: Path):
    catalog.run("ppt_add_slide", {"deck_id": deck_id})
    win_res = catalog.run(
        "ppt_render_native_win", {"deck_id": deck_id, "output_dir": str(tmp_path / "win")}
    )
    assert "error" in win_res
    mac_res = catalog.run(
        "ppt_render_native_mac", {"deck_id": deck_id, "output_dir": str(tmp_path / "mac")}
    )
    assert "error" in mac_res or mac_res["renderer"] == "mac_powerpoint_ae"
    lo_res = catalog.run(
        "ppt_render_deck_pngs", {"deck_id": deck_id, "output_dir": str(tmp_path / "lo")}
    )
    assert "error" in lo_res or lo_res["renderer"] == "libreoffice_pymupdf"
