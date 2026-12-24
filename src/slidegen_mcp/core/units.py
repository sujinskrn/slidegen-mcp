"""Unit conversion helpers (EMU, inches, points, centimeters)."""

from __future__ import annotations

from pptx.util import Cm, Emu, Inches, Pt

EMU_PER_INCH = 914400
EMU_PER_POINT = 12700
EMU_PER_CM = 360000
POINTS_PER_INCH = 72.0

# Standard widescreen 16:9 (13.333 in x 7.5 in) and 4:3 (10 in x 7.5 in)
SLIDE_WIDTH_16_9_IN = 13.333333
SLIDE_HEIGHT_16_9_IN = 7.5
SLIDE_WIDTH_4_3_IN = 10.0
SLIDE_HEIGHT_4_3_IN = 7.5


def to_emu(value: float, unit: str = "in") -> Emu:
    """Convert a numeric value in 'in', 'pt', 'cm', or 'emu' to EMU."""
    u = unit.lower().strip()
    if u in ("in", "inch", "inches"):
        return Inches(value)
    if u in ("pt", "point", "points"):
        return Pt(value)
    if u in ("cm", "centimeter", "centimeters"):
        return Cm(value)
    if u == "emu":
        return Emu(round(value))
    raise ValueError(f"Unsupported unit: {unit!r}. Use 'in', 'pt', 'cm', or 'emu'.")


def emu_to_in(emu: int | Emu) -> float:
    return round(int(emu) / EMU_PER_INCH, 4)


def emu_to_pt(emu: int | Emu) -> float:
    return round(int(emu) / EMU_PER_POINT, 2)


def emu_to_cm(emu: int | Emu) -> float:
    return round(int(emu) / EMU_PER_CM, 3)


def pt_to_emu(pt: float) -> int:
    return round(pt * EMU_PER_POINT)


def in_to_pt(inches: float) -> float:
    return inches * POINTS_PER_INCH


def pt_to_in(pt: float) -> float:
    return pt / POINTS_PER_INCH


def rects_overlap(
    a: tuple[float, float, float, float],
    b: tuple[float, float, float, float],
    tolerance_pt: float = 1.0,
) -> bool:
    """Check if two (left, top, width, height) rects in points overlap beyond tolerance."""
    al, at, aw, ah = a
    bl, bt, bw, bh = b
    x_overlap = min(al + aw, bl + bw) - max(al, bl)
    y_overlap = min(at + ah, bt + bh) - max(at, bt)
    return x_overlap > tolerance_pt and y_overlap > tolerance_pt


def rect_intersection_area(
    a: tuple[float, float, float, float],
    b: tuple[float, float, float, float],
) -> float:
    al, at, aw, ah = a
    bl, bt, bw, bh = b
    x = max(0.0, min(al + aw, bl + bw) - max(al, bl))
    y = max(0.0, min(at + ah, bt + bh) - max(at, bt))
    return x * y
