"""Cross-platform font compatibility guard and system font discovery."""

from __future__ import annotations

import os
import sys
from functools import lru_cache
from pathlib import Path
from typing import Any

# Fonts universally available (or metric-compatible) across macOS and Windows
SAFE_CROSS_PLATFORM_FONTS: dict[str, dict[str, Any]] = {
    "Arial": {
        "category": "sans",
        "mac": True,
        "win": True,
        "office_cloud": False,
        "width_scale": 1.0,
    },
    "Calibri": {
        "category": "sans",
        "mac": True,
        "win": True,
        "office_cloud": True,
        "width_scale": 0.91,
    },
    "Aptos": {
        "category": "sans",
        "mac": True,
        "win": True,
        "office_cloud": True,
        "width_scale": 0.92,
    },
    "Segoe UI": {
        "category": "sans",
        "mac": False,
        "win": True,
        "office_cloud": True,
        "width_scale": 0.94,
        "fallback": "Arial",
    },
    "Verdana": {
        "category": "sans",
        "mac": True,
        "win": True,
        "office_cloud": False,
        "width_scale": 1.08,
    },
    "Tahoma": {
        "category": "sans",
        "mac": True,
        "win": True,
        "office_cloud": False,
        "width_scale": 0.96,
    },
    "Trebuchet MS": {
        "category": "sans",
        "mac": True,
        "win": True,
        "office_cloud": False,
        "width_scale": 0.93,
    },
    "Georgia": {
        "category": "serif",
        "mac": True,
        "win": True,
        "office_cloud": False,
        "width_scale": 1.02,
    },
    "Times New Roman": {
        "category": "serif",
        "mac": True,
        "win": True,
        "office_cloud": False,
        "width_scale": 0.90,
    },
    "Cambria": {
        "category": "serif",
        "mac": True,
        "win": True,
        "office_cloud": True,
        "width_scale": 0.95,
    },
    "Courier New": {
        "category": "mono",
        "mac": True,
        "win": True,
        "office_cloud": False,
        "width_scale": 1.15,
    },
    "Consolas": {
        "category": "mono",
        "mac": False,
        "win": True,
        "office_cloud": True,
        "width_scale": 1.05,
        "fallback": "Courier New",
    },
}

# Common single-OS fonts -> closest cross-platform replacement
CROSS_PLATFORM_SUBSTITUTIONS: dict[str, str] = {
    "sf pro": "Arial",
    "sf pro display": "Arial",
    "sf pro text": "Arial",
    "san francisco": "Arial",
    "helvetica neue": "Arial",
    "helvetica": "Arial",
    "avenir": "Calibri",
    "avenir next": "Calibri",
    "menlo": "Courier New",
    "monaco": "Courier New",
    "pingfang sc": "Microsoft YaHei",
    "hiragino sans": "Meiryo",
    "bahnschrift": "Arial",
    "candara": "Calibri",
    "corbel": "Calibri",
    "constantia": "Georgia",
}


def font_search_dirs() -> list[Path]:
    """Return standard font directories for the current OS."""
    dirs: list[Path] = []
    if sys.platform == "darwin":
        dirs.extend(
            [
                Path("/System/Library/Fonts"),
                Path("/System/Library/Fonts/Supplemental"),
                Path("/Library/Fonts"),
                Path.home() / "Library/Fonts",
                Path("/Applications/Microsoft PowerPoint.app/Contents/Resources/DFonts"),
            ]
        )
    elif sys.platform == "win32":
        windir = os.environ.get("WINDIR", r"C:\Windows")
        local = os.environ.get("LOCALAPPDATA", "")
        dirs.append(Path(windir) / "Fonts")
        if local:
            dirs.append(Path(local) / "Microsoft/Windows/Fonts")
    else:
        dirs.extend(
            [
                Path("/usr/share/fonts"),
                Path("/usr/local/share/fonts"),
                Path.home() / ".local/share/fonts",
                Path.home() / ".fonts",
            ]
        )
    return [d for d in dirs if d.exists()]


@lru_cache(maxsize=1)
def discover_system_fonts() -> dict[str, Path]:
    """Index installed .ttf/.otf/.ttc font files by lowercased stem/name."""
    found: dict[str, Path] = {}
    for root in font_search_dirs():
        try:
            for ext in ("*.ttf", "*.otf", "*.ttc", "*.TTF", "*.OTF"):
                for p in root.rglob(ext):
                    stem = p.stem.lower()
                    if stem not in found:
                        found[stem] = p
        except OSError:
            continue
    return found


def find_font_file(font_name: str, bold: bool = False, italic: bool = False) -> Path | None:
    """Best-effort lookup of a TTF/OTF file matching font_name + style."""
    if not font_name:
        return None
    fonts = discover_system_fonts()
    base = font_name.strip().lower().replace(" ", "")
    raw = font_name.strip().lower()

    candidates: list[str] = []
    if bold and italic:
        candidates.extend([f"{raw} bold italic", f"{base}bi", f"{base}-bolditalic", f"{base}z"])
    elif bold:
        candidates.extend([f"{raw} bold", f"{base}bd", f"{base}b", f"{base}-bold"])
    elif italic:
        candidates.extend([f"{raw} italic", f"{base}i", f"{base}-italic"])
    candidates.extend([raw, base, f"{base}-regular"])

    for c in candidates:
        if c in fonts:
            return fonts[c]
    # Prefix fallback
    for key, path in fonts.items():
        if key.startswith(raw) or key.replace(" ", "").startswith(base):
            return path
    return None


def check_font_compatibility(font_name: str, *, auto_substitute: bool = False) -> dict[str, Any]:
    """Check whether a font is safe across macOS and Windows PowerPoint."""
    name = (font_name or "").strip()
    if not name:
        return {"font": "Arial", "safe": True, "warning": None, "substituted": False}

    # Exact safe match (case-insensitive)
    for safe_name, meta in SAFE_CROSS_PLATFORM_FONTS.items():
        if safe_name.lower() == name.lower():
            if meta["mac"] and meta["win"]:
                return {"font": safe_name, "safe": True, "warning": None, "substituted": False}
            fb = meta.get("fallback", "Arial")
            if auto_substitute:
                return {
                    "font": fb,
                    "safe": False,
                    "warning": f"'{name}' is not installed by default on all OSes; substituted '{fb}'.",
                    "substituted": True,
                }
            return {
                "font": safe_name,
                "safe": False,
                "warning": (
                    f"'{name}' may not be installed on both macOS and Windows "
                    f"(cloud-synced in M365). Safer alternative: '{fb}'."
                ),
                "substituted": False,
            }

    lower = name.lower()
    if lower in CROSS_PLATFORM_SUBSTITUTIONS:
        sub = CROSS_PLATFORM_SUBSTITUTIONS[lower]
        if auto_substitute:
            return {
                "font": sub,
                "safe": False,
                "warning": f"'{name}' is OS-specific; substituted cross-platform font '{sub}'.",
                "substituted": True,
            }
        return {
            "font": name,
            "safe": False,
            "warning": (
                f"'{name}' may render differently on Mac vs Windows. "
                f"Recommended cross-platform equivalent: '{sub}'."
            ),
            "substituted": False,
        }

    installed = find_font_file(name) is not None
    return {
        "font": name,
        "safe": installed,
        "warning": (
            None
            if installed
            else f"Font '{name}' was not found on this machine and may substitute on Windows/macOS."
        ),
        "substituted": False,
    }


def list_safe_fonts() -> list[dict[str, Any]]:
    return [{"name": k, **v} for k, v in SAFE_CROSS_PLATFORM_FONTS.items()]
