"""Tests for slidegen_mcp.core.colors."""

from __future__ import annotations

import pytest

from slidegen_mcp.core.colors import (
    THEME_PRESETS,
    contrast_ratio,
    ensure_min_contrast,
    generate_harmony_palette,
    hex_to_rgb,
    normalize_hex,
    relative_luminance,
    resolve_color,
    rgb_to_hex,
)


def test_all_17_presets_accessible():
    assert len(THEME_PRESETS) == 17
    for name, pal in THEME_PRESETS.items():
        assert len(pal) == 12, name
        assert contrast_ratio(pal["dk1"], pal["lt1"]) >= 7.0, name


def test_normalize_and_convert():
    assert normalize_hex("#abc") == "#AABBCC"
    assert normalize_hex("1d4ed8") == "#1D4ED8"
    assert hex_to_rgb("#FFFFFF") == (255, 255, 255)
    assert rgb_to_hex((0, 128, 255)) == "#0080FF"
    assert relative_luminance("#FFFFFF") > relative_luminance("#000000")
    with pytest.raises(ValueError):
        normalize_hex("not-a-color")


def test_contrast_and_fallback():
    assert contrast_ratio("#000000", "#FFFFFF") == 21.0
    assert ensure_min_contrast("#FFFFFF", "#111827", 4.5) == "#FFFFFF"
    assert ensure_min_contrast("#EEEEEE", "#FFFFFF", 4.5) == "#1F2937"


def test_harmony_palette_and_resolve():
    pal = generate_harmony_palette("#2563EB")
    assert len(pal) == 12
    assert contrast_ratio(pal["accent1"], "#FFFFFF") >= 3.0
    hx, slot = resolve_color("accent1", pal)
    assert slot == "accent1" and hx == pal["accent1"]
    hx2, slot2 = resolve_color("#123456", pal)
    assert slot2 is None and hx2 == "#123456"
