"""Tests for slidegen_mcp.core.fonts and slidegen_mcp.core.units."""

from __future__ import annotations

import pytest

from slidegen_mcp.core.fonts import (
    check_font_compatibility,
    discover_system_fonts,
    list_safe_fonts,
)
from slidegen_mcp.core.units import (
    emu_to_cm,
    emu_to_in,
    emu_to_pt,
    in_to_pt,
    pt_to_emu,
    pt_to_in,
    rect_intersection_area,
    rects_overlap,
    to_emu,
)


def test_font_compatibility():
    assert check_font_compatibility("Arial")["safe"] is True
    sf = check_font_compatibility("SF Pro")
    assert sf["safe"] is False and sf["warning"] is not None
    sub = check_font_compatibility("Helvetica Neue", auto_substitute=True)
    assert sub["substituted"] is True and sub["font"] == "Arial"
    assert len(list_safe_fonts()) >= 10
    assert isinstance(discover_system_fonts(), dict)


def test_unit_conversions_and_geometry():
    assert emu_to_in(to_emu(2.0, "in")) == pytest.approx(2.0, rel=1e-3)
    assert emu_to_pt(to_emu(12.0, "pt")) == pytest.approx(12.0, rel=1e-3)
    assert emu_to_cm(to_emu(5.0, "cm")) == pytest.approx(5.0, rel=1e-3)
    assert pt_to_emu(1.0) == 12700
    assert in_to_pt(1.0) == 72.0
    assert pt_to_in(72.0) == 1.0
    with pytest.raises(ValueError):
        to_emu(1.0, "px")

    assert rects_overlap((0, 0, 100, 100), (50, 50, 100, 100)) is True
    assert rects_overlap((0, 0, 50, 50), (100, 100, 50, 50)) is False
    assert rect_intersection_area((0, 0, 10, 10), (5, 5, 10, 10)) == 25.0
