"""Color utilities, theme color slots, WCAG AA contrast, and 17 curated presets."""

from __future__ import annotations

import colorsys
import re
from typing import Any

from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_THEME_COLOR

THEME_SLOTS = (
    "dk1",
    "lt1",
    "dk2",
    "lt2",
    "accent1",
    "accent2",
    "accent3",
    "accent4",
    "accent5",
    "accent6",
    "hlink",
    "folHlink",
)

THEME_ENUM_MAP: dict[str, MSO_THEME_COLOR] = {
    "dk1": MSO_THEME_COLOR.DARK_1,
    "lt1": MSO_THEME_COLOR.LIGHT_1,
    "dk2": MSO_THEME_COLOR.DARK_2,
    "lt2": MSO_THEME_COLOR.LIGHT_2,
    "accent1": MSO_THEME_COLOR.ACCENT_1,
    "accent2": MSO_THEME_COLOR.ACCENT_2,
    "accent3": MSO_THEME_COLOR.ACCENT_3,
    "accent4": MSO_THEME_COLOR.ACCENT_4,
    "accent5": MSO_THEME_COLOR.ACCENT_5,
    "accent6": MSO_THEME_COLOR.ACCENT_6,
    "hlink": MSO_THEME_COLOR.HYPERLINK,
    "folHlink": MSO_THEME_COLOR.FOLLOWED_HYPERLINK,
    # Friendly aliases
    "dark1": MSO_THEME_COLOR.DARK_1,
    "light1": MSO_THEME_COLOR.LIGHT_1,
    "dark2": MSO_THEME_COLOR.DARK_2,
    "light2": MSO_THEME_COLOR.LIGHT_2,
    "background": MSO_THEME_COLOR.LIGHT_1,
    "bg": MSO_THEME_COLOR.LIGHT_1,
    "text": MSO_THEME_COLOR.DARK_1,
    "hyperlink": MSO_THEME_COLOR.HYPERLINK,
}

# 17 curated WCAG AA-accessible palettes (matches and extends ykuwai/ppt-mcp)
THEME_PRESETS: dict[str, dict[str, str]] = {
    # Classic
    "corporate_blue": {
        "dk1": "#111827",
        "lt1": "#FFFFFF",
        "dk2": "#1E3A5F",
        "lt2": "#F1F5F9",
        "accent1": "#1D4ED8",
        "accent2": "#0E7490",
        "accent3": "#047857",
        "accent4": "#B45309",
        "accent5": "#4338CA",
        "accent6": "#475569",
        "hlink": "#1D4ED8",
        "folHlink": "#6D28D9",
    },
    "executive": {
        "dk1": "#0F172A",
        "lt1": "#FFFFFF",
        "dk2": "#1E293B",
        "lt2": "#F8FAFC",
        "accent1": "#0F4C81",
        "accent2": "#8C6D1F",
        "accent3": "#2F6F4E",
        "accent4": "#8B2635",
        "accent5": "#3D5A80",
        "accent6": "#64748B",
        "hlink": "#0F4C81",
        "folHlink": "#5B4B8A",
    },
    "consulting": {
        "dk1": "#1A1A1A",
        "lt1": "#FFFFFF",
        "dk2": "#002B49",
        "lt2": "#F4F6F8",
        "accent1": "#005587",
        "accent2": "#007A78",
        "accent3": "#D45D00",
        "accent4": "#4B6584",
        "accent5": "#6A4C93",
        "accent6": "#596275",
        "hlink": "#005587",
        "folHlink": "#6A4C93",
    },
    # Design Systems
    "tailwind": {
        "dk1": "#0F172A",
        "lt1": "#FFFFFF",
        "dk2": "#334155",
        "lt2": "#F8FAFC",
        "accent1": "#2563EB",
        "accent2": "#0D9488",
        "accent3": "#7C3AED",
        "accent4": "#D97706",
        "accent5": "#DC2626",
        "accent6": "#059669",
        "hlink": "#2563EB",
        "folHlink": "#7C3AED",
    },
    "chakra": {
        "dk1": "#1A202C",
        "lt1": "#FFFFFF",
        "dk2": "#2D3748",
        "lt2": "#F7FAFC",
        "accent1": "#2B6CB0",
        "accent2": "#2C7A7B",
        "accent3": "#6B46C1",
        "accent4": "#C05621",
        "accent5": "#C53030",
        "accent6": "#2F855A",
        "hlink": "#2B6CB0",
        "folHlink": "#6B46C1",
    },
    "open_color": {
        "dk1": "#212529",
        "lt1": "#FFFFFF",
        "dk2": "#343A40",
        "lt2": "#F8F9FA",
        "accent1": "#1971C2",
        "accent2": "#099268",
        "accent3": "#E8590C",
        "accent4": "#6741D9",
        "accent5": "#C92A2A",
        "accent6": "#0B7285",
        "hlink": "#1971C2",
        "folHlink": "#6741D9",
    },
    "radix": {
        "dk1": "#1C2024",
        "lt1": "#FFFFFF",
        "dk2": "#3A3F45",
        "lt2": "#F9F9FB",
        "accent1": "#0055CC",
        "accent2": "#007A5A",
        "accent3": "#6E56CF",
        "accent4": "#C44D1B",
        "accent5": "#CE2C31",
        "accent6": "#00749E",
        "hlink": "#0055CC",
        "folHlink": "#6E56CF",
    },
    # Nature
    "ocean": {
        "dk1": "#0B2545",
        "lt1": "#FFFFFF",
        "dk2": "#134074",
        "lt2": "#F0F7FA",
        "accent1": "#006994",
        "accent2": "#008B8B",
        "accent3": "#1D6FA5",
        "accent4": "#2E8B57",
        "accent5": "#B86B21",
        "accent6": "#4F6D7A",
        "hlink": "#006994",
        "folHlink": "#4A4E69",
    },
    "forest": {
        "dk1": "#1B2A22",
        "lt1": "#FFFFFF",
        "dk2": "#2D4739",
        "lt2": "#F2F7F4",
        "accent1": "#1F6F50",
        "accent2": "#3A7D44",
        "accent3": "#8C5E2A",
        "accent4": "#4E6E58",
        "accent5": "#2C6E7F",
        "accent6": "#6B705C",
        "hlink": "#1F6F50",
        "folHlink": "#5C4B51",
    },
    "sunset": {
        "dk1": "#2B1B17",
        "lt1": "#FFFFFF",
        "dk2": "#4A2C2A",
        "lt2": "#FDF6F2",
        "accent1": "#C2410C",
        "accent2": "#B91C1C",
        "accent3": "#B45309",
        "accent4": "#7E22CE",
        "accent5": "#0F766E",
        "accent6": "#6D4C41",
        "hlink": "#C2410C",
        "folHlink": "#7E22CE",
    },
    "sage": {
        "dk1": "#222B26",
        "lt1": "#FFFFFF",
        "dk2": "#3E4E45",
        "lt2": "#F5F7F5",
        "accent1": "#4B6F5C",
        "accent2": "#5A7D7C",
        "accent3": "#9C6B43",
        "accent4": "#6C757D",
        "accent5": "#7B5E7B",
        "accent6": "#4F6272",
        "hlink": "#4B6F5C",
        "folHlink": "#7B5E7B",
    },
    # Modern
    "nord_light": {
        "dk1": "#2E3440",
        "lt1": "#FFFFFF",
        "dk2": "#3B4252",
        "lt2": "#ECEFF4",
        "accent1": "#4C6A92",
        "accent2": "#3F7D8C",
        "accent3": "#6D8359",
        "accent4": "#B05A3D",
        "accent5": "#8E5B7B",
        "accent6": "#4C566A",
        "hlink": "#4C6A92",
        "folHlink": "#8E5B7B",
    },
    "pastel_deep": {
        "dk1": "#24243E",
        "lt1": "#FFFFFF",
        "dk2": "#302B63",
        "lt2": "#F7F6FC",
        "accent1": "#5B4B9E",
        "accent2": "#2A7B88",
        "accent3": "#B84A62",
        "accent4": "#C0712B",
        "accent5": "#3D7A5A",
        "accent6": "#5C6378",
        "hlink": "#5B4B9E",
        "folHlink": "#B84A62",
    },
    "swiss": {
        "dk1": "#111111",
        "lt1": "#FFFFFF",
        "dk2": "#2B2B2B",
        "lt2": "#F4F4F4",
        "accent1": "#D00000",
        "accent2": "#111111",
        "accent3": "#4A4A4A",
        "accent4": "#0055A4",
        "accent5": "#7A7A7A",
        "accent6": "#2E6F40",
        "hlink": "#D00000",
        "folHlink": "#4A4A4A",
    },
    # Vibrant
    "vivid": {
        "dk1": "#14141F",
        "lt1": "#FFFFFF",
        "dk2": "#27273D",
        "lt2": "#F6F6FB",
        "accent1": "#3B38F5",
        "accent2": "#007F91",
        "accent3": "#C81E6B",
        "accent4": "#C25900",
        "accent5": "#047857",
        "accent6": "#6D28D9",
        "hlink": "#3B38F5",
        "folHlink": "#6D28D9",
    },
    "rainbow": {
        "dk1": "#1F2937",
        "lt1": "#FFFFFF",
        "dk2": "#374151",
        "lt2": "#F9FAFB",
        "accent1": "#DC2626",
        "accent2": "#C2410C",
        "accent3": "#15803D",
        "accent4": "#1D4ED8",
        "accent5": "#7E22CE",
        "accent6": "#BE185D",
        "hlink": "#1D4ED8",
        "folHlink": "#7E22CE",
    },
    "neon_safe": {
        "dk1": "#0D1117",
        "lt1": "#FFFFFF",
        "dk2": "#161B22",
        "lt2": "#F3F4F6",
        "accent1": "#0066CC",
        "accent2": "#008060",
        "accent3": "#8A2BE2",
        "accent4": "#C71585",
        "accent5": "#B84A00",
        "accent6": "#00728C",
        "hlink": "#0066CC",
        "folHlink": "#8A2BE2",
    },
}

_HEX_RE = re.compile(r"^#?([0-9a-fA-F]{6}|[0-9a-fA-F]{3})$")


def normalize_hex(color: str) -> str:
    """Normalize '#rgb' or 'rrggbb' to uppercase '#RRGGBB'."""
    s = color.strip()
    m = _HEX_RE.match(s)
    if not m:
        raise ValueError(f"Invalid hex color: {color!r}")
    h = m.group(1)
    if len(h) == 3:
        h = "".join(ch * 2 for ch in h)
    return f"#{h.upper()}"


def hex_to_rgb(color: str) -> tuple[int, int, int]:
    h = normalize_hex(color)[1:]
    return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)


def rgb_to_hex(rgb: tuple[int, int, int]) -> str:
    r, g, b = (max(0, min(255, int(v))) for v in rgb)
    return f"#{r:02X}{g:02X}{b:02X}"


def hex_to_rgbcolor(color: str) -> RGBColor:
    r, g, b = hex_to_rgb(color)
    return RGBColor(r, g, b)


def _linearize(channel: int) -> float:
    c = channel / 255.0
    return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4


def relative_luminance(hex_color: str) -> float:
    r, g, b = hex_to_rgb(hex_color)
    return 0.2126 * _linearize(r) + 0.7152 * _linearize(g) + 0.0722 * _linearize(b)


def contrast_ratio(fg_hex: str, bg_hex: str) -> float:
    """WCAG 2.1 contrast ratio between two hex colors (1.0 to 21.0)."""
    l1 = relative_luminance(fg_hex)
    l2 = relative_luminance(bg_hex)
    lighter, darker = max(l1, l2), min(l1, l2)
    return round((lighter + 0.05) / (darker + 0.05), 2)


def ensure_min_contrast(fg_hex: str, bg_hex: str, min_ratio: float = 4.5) -> str:
    """Return fg_hex if contrast meets min_ratio, otherwise pick a high-contrast fallback."""
    if contrast_ratio(fg_hex, bg_hex) >= min_ratio:
        return normalize_hex(fg_hex)
    dark = "#1F2937"
    light = "#FFFFFF"
    return dark if contrast_ratio(dark, bg_hex) >= contrast_ratio(light, bg_hex) else light


def _ensure_on_white(hex_color: str, min_ratio: float = 3.0) -> str:
    h, l, s = colorsys.rgb_to_hls(*(c / 255.0 for c in hex_to_rgb(hex_color)))
    while (
        contrast_ratio(
            rgb_to_hex(tuple(round(c * 255) for c in colorsys.hls_to_rgb(h, l, s))), "#FFFFFF"
        )
        < min_ratio
        and l > 0.08
    ):
        l = max(0.08, l - 0.03)
    return rgb_to_hex(tuple(round(c * 255) for c in colorsys.hls_to_rgb(h, l, s)))


def generate_harmony_palette(primary_hex: str) -> dict[str, str]:
    """Generate a full 12-slot WCAG AA theme palette from a single brand color."""
    p_hex = normalize_hex(primary_hex)
    h, l, s = colorsys.rgb_to_hls(*(c / 255.0 for c in hex_to_rgb(p_hex)))
    sat = max(0.35, min(0.85, s))
    base_l = max(0.28, min(0.45, l))

    def mk(hue_offset: float, lig: float = base_l, saturation: float = sat) -> str:
        rgb = colorsys.hls_to_rgb((h + hue_offset) % 1.0, lig, saturation)
        return _ensure_on_white(rgb_to_hex(tuple(round(c * 255) for c in rgb)), 4.6)

    dk2_rgb = colorsys.hls_to_rgb(h, 0.18, max(0.2, sat * 0.6))
    lt2_rgb = colorsys.hls_to_rgb(h, 0.96, min(0.25, sat * 0.3))
    a1 = _ensure_on_white(p_hex, 4.6)
    return {
        "dk1": "#111827",
        "lt1": "#FFFFFF",
        "dk2": rgb_to_hex(tuple(round(c * 255) for c in dk2_rgb)),
        "lt2": rgb_to_hex(tuple(round(c * 255) for c in lt2_rgb)),
        "accent1": a1,
        "accent2": mk(0.42),  # split-complementary A
        "accent3": mk(0.58),  # split-complementary B
        "accent4": mk(0.08),  # analogous warm
        "accent5": mk(-0.08),  # analogous cool
        "accent6": mk(0.0, 0.42, 0.18),  # neutral muted accent
        "hlink": a1,
        "folHlink": mk(0.75),
    }


def resolve_color(color: str, theme_colors: dict[str, str] | None = None) -> tuple[str, str | None]:
    """Resolve a hex color or theme slot name -> (hex_rgb, theme_slot_or_None)."""
    if not color:
        return "#111827", None
    s = color.strip()
    lower = s.lower()
    # Map friendly aliases
    alias_to_slot = {
        "dark1": "dk1",
        "light1": "lt1",
        "dark2": "dk2",
        "light2": "lt2",
        "background": "lt1",
        "bg": "lt1",
        "text": "dk1",
        "hyperlink": "hlink",
        "folhlink": "folHlink",
    }
    slot = alias_to_slot.get(
        lower, s if s in THEME_SLOTS else lower if lower in THEME_SLOTS else None
    )
    if slot:
        palette = theme_colors or THEME_PRESETS["corporate_blue"]
        return palette.get(slot, "#111827"), slot
    return normalize_hex(s), None


def apply_color_format(
    color_format: Any,
    color: str,
    theme_colors: dict[str, str] | None = None,
) -> str:
    """Apply either a theme color slot or explicit RGB hex to a python-pptx ColorFormat."""
    hex_val, slot = resolve_color(color, theme_colors)
    if slot and slot in THEME_ENUM_MAP:
        color_format.theme_color = THEME_ENUM_MAP[slot]
    else:
        color_format.rgb = hex_to_rgbcolor(hex_val)
    return hex_val
