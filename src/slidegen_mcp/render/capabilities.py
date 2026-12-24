"""OS-aware capability detection for optional renderers and font tools."""

from __future__ import annotations

import importlib.util
import shutil
import sys
from pathlib import Path
from typing import Any

from slidegen_mcp.core.fonts import list_safe_fonts


def detect_capabilities() -> dict[str, Any]:
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    has_pymupdf = importlib.util.find_spec("fitz") is not None
    has_cairosvg = importlib.util.find_spec("cairosvg") is not None
    has_appscript = importlib.util.find_spec("appscript") is not None
    has_pywin32 = importlib.util.find_spec("win32com") is not None
    has_mac_ppt = (
        sys.platform == "darwin" and Path("/Applications/Microsoft PowerPoint.app").exists()
    )

    if sys.platform == "win32" and has_pywin32:
        active_renderer = "windows_powerpoint_com"
    elif sys.platform == "darwin" and has_mac_ppt and has_appscript:
        active_renderer = "mac_powerpoint_ae"
    elif soffice and has_pymupdf:
        active_renderer = "libreoffice_pymupdf"
    else:
        active_renderer = "wireframe_svg"

    return {
        "platform": sys.platform,
        "engine": "pure_ooxml",
        "requires_office": False,
        "active_renderer": active_renderer,
        "available": {
            "libreoffice": bool(soffice),
            "pymupdf": has_pymupdf,
            "cairosvg": has_cairosvg,
            "mac_powerpoint_app": has_mac_ppt,
            "appscript": has_appscript,
            "pywin32": has_pywin32,
            "wireframe_svg": True,
        },
        "safe_fonts_count": len(list_safe_fonts()),
    }
