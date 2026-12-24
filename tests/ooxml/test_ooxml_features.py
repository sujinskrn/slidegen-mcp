"""Tests for OOXML fills, effects, transitions, animations, comments, tags, hyperlinks, sections."""

from __future__ import annotations

import pytest


def test_fills_and_effects(catalog, deck_id):
    catalog.run("ppt_add_slide", {"deck_id": deck_id})
    res = catalog.run(
        "ppt_set_slide_background",
        {
            "deck_id": deck_id,
            "slide_index": 1,
            "gradient_stops": [{"pos": 0.0, "color": "dk2"}, {"pos": 1.0, "color": "accent1"}],
            "gradient_type": "linear",
        },
    )
    assert res["type"] == "gradient"

    sh = catalog.run(
        "ppt_add_shape",
        {
            "deck_id": deck_id,
            "slide_index": 1,
            "shape_type": "rounded_rectangle",
            "left_in": 1,
            "top_in": 1,
            "width_in": 3,
            "height_in": 1.5,
            "gradient_stops": [{"pos": 0.0, "color": "#1D4ED8"}, {"pos": 1.0, "color": "#0D9488"}],
            "corner_radius": 0.15,
            "rotation": 10.0,
            "shadow": True,
            "name": "Card",
        },
    )
    assert sh["shape_name"] == "Card"

    for eff in ("shadow", "inner_shadow", "glow", "reflection", "soft_edge"):
        out = catalog.run(
            "ppt_apply_effect",
            {"deck_id": deck_id, "slide_index": 1, "shape_name": "Card", "effect": eff},
        )
        assert "error" not in out, (eff, out)


@pytest.mark.parametrize(
    "transition",
    ["none", "fade", "push", "wipe", "split", "cover", "uncover", "zoom", "cut", "morph"],
)
def test_all_transitions(catalog, deck_id, transition):
    catalog.run("ppt_add_slide", {"deck_id": deck_id})
    res = catalog.run(
        "ppt_set_transition",
        {"deck_id": deck_id, "slide_index": 1, "transition": transition, "duration_ms": 400},
    )
    assert res["transition"] == transition


@pytest.mark.parametrize(
    "effect",
    ["fade_in", "appear", "fly_in", "wipe_in", "zoom_in", "fade_out", "disappear", "pulse"],
)
def test_all_animations_and_clear(catalog, deck_id, effect):
    catalog.run("ppt_add_slide", {"deck_id": deck_id})
    catalog.run(
        "ppt_add_textbox",
        {
            "deck_id": deck_id,
            "slide_index": 1,
            "text": "Anim",
            "left_in": 1,
            "top_in": 1,
            "width_in": 2,
            "height_in": 0.5,
            "name": "T",
        },
    )
    res = catalog.run(
        "ppt_add_animation",
        {"deck_id": deck_id, "slide_index": 1, "shape_name": "T", "effect": effect},
    )
    assert res["effect"] == effect
    assert (
        catalog.run("ppt_clear_animations", {"deck_id": deck_id, "slide_index": 1})["cleared"] == 1
    )


def test_comments_tags_hyperlinks_sections(catalog, deck_id):
    catalog.run("ppt_add_slide", {"deck_id": deck_id})
    catalog.run("ppt_add_slide", {"deck_id": deck_id})
    catalog.run(
        "ppt_add_textbox",
        {
            "deck_id": deck_id,
            "slide_index": 1,
            "text": "Link me",
            "left_in": 1,
            "top_in": 1,
            "width_in": 2,
            "height_in": 0.5,
            "name": "L",
        },
    )

    # Comments with XY coords
    cm = catalog.run(
        "ppt_add_comment",
        {"deck_id": deck_id, "slide_index": 1, "text": "Check", "x_pt": 110, "y_pt": 75},
    )
    listed = catalog.run("ppt_list_comments", {"deck_id": deck_id, "slide_index": 1})["comments"]
    assert len(listed) == 1 and listed[0]["x_pt"] == 110.0
    assert (
        catalog.run("ppt_delete_comment", {"deck_id": deck_id, "slide_index": 1, "idx": cm["idx"]})[
            "deleted"
        ]
        is True
    )

    # Custom tags
    assert catalog.run(
        "ppt_tag_shape",
        {"deck_id": deck_id, "slide_index": 1, "shape_name": "L", "key": "owner", "value": "qa"},
    )["tag"] == {"owner": "qa"}
    shapes = catalog.run("ppt_list_shapes", {"deck_id": deck_id, "slide_index": 1})["shapes"]
    assert shapes[0]["tags"]["owner"] == "qa"

    # Hyperlinks
    assert (
        catalog.run(
            "ppt_add_hyperlink",
            {
                "deck_id": deck_id,
                "slide_index": 1,
                "shape_name": "L",
                "url": "https://example.com",
                "tooltip": "Go",
            },
        )["url"]
        == "https://example.com"
    )
    assert (
        len(catalog.run("ppt_get_hyperlinks", {"deck_id": deck_id, "slide_index": 1})["hyperlinks"])
        == 1
    )
    assert (
        catalog.run(
            "ppt_remove_hyperlink", {"deck_id": deck_id, "slide_index": 1, "shape_name": "L"}
        )["removed"]
        is True
    )

    # Sections
    assert (
        catalog.run(
            "ppt_add_section", {"deck_id": deck_id, "name": "Part 1", "slide_indices": [1, 2]}
        )["slide_count"]
        == 2
    )
    assert catalog.run("ppt_list_sections", {"deck_id": deck_id})["sections"][0]["name"] == "Part 1"


def test_inline_rich_markup_runs(catalog):
    from slidegen_mcp.core.store import STORE

    deck_id = "rich_markup_test"
    catalog.run("ppt_create_presentation", {"deck_id": deck_id})
    catalog.run("ppt_add_slide", {"deck_id": deck_id})
    catalog.run(
        "ppt_add_textbox",
        {
            "deck_id": deck_id,
            "slide_index": 1,
            "name": "RichTB",
            "text": "Normal <b>Bold</b> <i>Italic</i> <u>Under</u> <color=#D00000>Red</color> Done",
            "left_in": 1.0,
            "top_in": 1.0,
            "width_in": 8.0,
            "height_in": 1.0,
        },
    )
    sess = STORE.get(deck_id)
    tb = next(sh for sh in sess.prs.slides[0].shapes if sh.name == "RichTB")
    runs = tb.text_frame.paragraphs[0].runs
    assert any(r.text == "Bold" and r.font.bold for r in runs)
    assert any(r.text == "Italic" and r.font.italic for r in runs)
    assert any(r.text == "Under" and r.font.underline for r in runs)
    assert any(r.text == "Red" and str(r.font.color.rgb) == "D00000" for r in runs)


def test_line_dash_and_arrowheads(catalog):
    from slidegen_mcp.core.store import STORE
    from slidegen_mcp.ooxml.namespaces import qn

    deck_id = "line_style_test"
    catalog.run("ppt_create_presentation", {"deck_id": deck_id})
    catalog.run("ppt_add_slide", {"deck_id": deck_id})
    res = catalog.run(
        "ppt_add_line",
        {
            "deck_id": deck_id,
            "slide_index": 1,
            "x1_in": 1.0,
            "y1_in": 2.0,
            "x2_in": 6.0,
            "y2_in": 2.0,
            "dash_style": "dash",
            "arrow_start": "oval",
            "arrow_end": "triangle",
            "name": "StyledArrow",
        },
    )
    assert res["dash_style"] == "dash"
    assert res["arrow_end"] == "triangle"
    sess = STORE.get(deck_id)
    conn = next(sh for sh in sess.prs.slides[0].shapes if sh.name == "StyledArrow")
    ln = conn._element.spPr.find(qn("a:ln"))
    assert ln.find(qn("a:prstDash")).get("val") == "dash"
    assert ln.find(qn("a:headEnd")).get("type") == "oval"
    assert ln.find(qn("a:tailEnd")).get("type") == "triangle"


def test_scatter_bubble_area_stacked_charts(catalog):
    deck_id = "new_charts_test"
    catalog.run("ppt_create_presentation", {"deck_id": deck_id})
    catalog.run("ppt_add_slide", {"deck_id": deck_id})
    r1 = catalog.run(
        "ppt_add_chart",
        {
            "deck_id": deck_id,
            "slide_index": 1,
            "chart_type": "scatter",
            "categories": [],
            "series": [{"name": "Points", "x_values": [1, 2, 3], "values": [2, 5, 4]}],
            "left_in": 0.5,
            "top_in": 0.5,
            "width_in": 4.0,
            "height_in": 3.0,
        },
    )
    assert "error" not in r1
    r2 = catalog.run(
        "ppt_add_chart",
        {
            "deck_id": deck_id,
            "slide_index": 1,
            "chart_type": "bubble",
            "categories": [],
            "series": [
                {"name": "Bubbles", "x_values": [1, 2], "values": [3, 6], "sizes": [10, 25]}
            ],
            "left_in": 5.0,
            "top_in": 0.5,
            "width_in": 4.0,
            "height_in": 3.0,
        },
    )
    assert "error" not in r2
    r3 = catalog.run(
        "ppt_add_chart",
        {
            "deck_id": deck_id,
            "slide_index": 1,
            "chart_type": "area_stacked",
            "categories": ["Q1", "Q2"],
            "series": [{"name": "A", "values": [10, 20]}, {"name": "B", "values": [5, 15]}],
            "left_in": 0.5,
            "top_in": 3.8,
            "width_in": 4.0,
            "height_in": 3.0,
        },
    )
    assert "error" not in r3


def test_morph_to_fade_removes_alternate_content_and_single_undo(catalog):
    from slidegen_mcp.core.store import STORE
    from slidegen_mcp.ooxml.namespaces import qn

    deck_id = "regressions_test"
    catalog.run("ppt_create_presentation", {"deck_id": deck_id, "primary_color": "#0F4C81"})
    catalog.run(
        "ppt_build_chart_slide",
        {
            "deck_id": deck_id,
            "title": "Chart",
            "chart_type": "bar",
            "categories": ["A", "B"],
            "series": [{"name": "S", "values": [1, 2]}],
        },
    )
    assert catalog.run("ppt_list_slides", {"deck_id": deck_id})["slide_count"] == 1
    catalog.run("ppt_undo", {"deck_id": deck_id})
    assert catalog.run("ppt_list_slides", {"deck_id": deck_id})["slide_count"] == 0

    catalog.run("ppt_add_slide", {"deck_id": deck_id})
    catalog.run("ppt_set_transition", {"deck_id": deck_id, "slide_index": 1, "transition": "morph"})
    catalog.run("ppt_set_transition", {"deck_id": deck_id, "slide_index": 1, "transition": "fade"})
    sld = STORE.get(deck_id).prs.slides[0]._element
    assert len(sld.findall(qn("mc:AlternateContent"))) == 0
    assert len(sld.findall(qn("p:transition"))) == 1


def test_add_table_redo_and_dual_svg_blip(catalog):
    import io
    import zipfile

    from PIL import Image
    from pptx.util import Inches

    from slidegen_mcp.core.atomic import presentation_to_bytes, validate_pptx_bytes
    from slidegen_mcp.core.store import STORE
    from slidegen_mcp.ooxml.icons import _attach_svg_blip

    deck_id = "smoke_coverage_test"
    catalog.run("ppt_create_presentation", {"deck_id": deck_id})
    catalog.run("ppt_add_slide", {"deck_id": deck_id})

    r_tbl = catalog.run(
        "ppt_add_table",
        {
            "deck_id": deck_id,
            "slide_index": 1,
            "rows": [["A", "B"], ["1", "2"]],
            "left_in": 1.0,
            "top_in": 1.0,
            "width_in": 4.0,
            "height_in": 1.5,
        },
    )
    assert "error" not in r_tbl
    assert catalog.run("ppt_undo", {"deck_id": deck_id})["undone"] is True
    assert catalog.run("ppt_redo", {"deck_id": deck_id})["redone"] is True
    assert (
        len(catalog.run("ppt_list_shapes", {"deck_id": deck_id, "slide_index": 1})["shapes"]) == 1
    )

    sess = STORE.get(deck_id)
    slide = sess.prs.slides[0]
    img = Image.new("RGBA", (64, 64), (29, 78, 216, 255))
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    buf.seek(0)
    pic = slide.shapes.add_picture(buf, Inches(6), Inches(1), width=Inches(0.6), height=Inches(0.6))
    svg = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24"><circle cx="12" cy="12" r="10" fill="#1D4ED8"/></svg>'
    assert _attach_svg_blip(slide, pic, svg) is True

    data = presentation_to_bytes(sess.prs)
    assert validate_pptx_bytes(data)["valid"] is True
    with zipfile.ZipFile(io.BytesIO(data)) as zf:
        svgs = [n for n in zf.namelist() if n.endswith(".svg")]
        assert len(svgs) == 1
        assert "svgBlip" in zf.read("ppt/slides/slide1.xml").decode("utf-8")
