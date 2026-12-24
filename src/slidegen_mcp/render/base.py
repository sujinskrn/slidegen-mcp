"""Renderer protocol and OS-aware auto-selection dispatcher."""

from __future__ import annotations

from pathlib import Path
from typing import Any

from slidegen_mcp.config import get_config
from slidegen_mcp.render.capabilities import detect_capabilities
from slidegen_mcp.render.lo_renderer import render_deck_pngs, render_slide_wireframe_svg
from slidegen_mcp.render.mac_ppt import render_deck_mac_powerpoint
from slidegen_mcp.render.win_ppt import render_deck_win_powerpoint


def render_deck_auto(
    output_dir: str,
    *,
    dpi: int = 150,
    prefer: str | None = None,
    deck_id: str | None = None,
) -> dict[str, Any]:
    """Render a deck using the highest-fidelity renderer available on this OS.

    Priority when prefer='auto':
      1. Windows Microsoft PowerPoint COM (pixel-exact)
      2. macOS Microsoft PowerPoint Apple Events -> PDF -> Quartz PNG (no VBA add-in)
      3. LibreOffice headless + PyMuPDF PNG
      4. Pure-Python wireframe SVG (zero external dependencies, always available)
    """
    choice = (prefer or get_config().prefer_renderer or "auto").strip().lower()
    caps = detect_capabilities()
    avail = caps["available"]

    if choice in ("win", "windows", "windows_powerpoint", "windows_powerpoint_com"):
        return render_deck_win_powerpoint(output_dir, dpi=dpi, deck_id=deck_id)
    if choice in ("mac", "macos", "mac_powerpoint", "mac_powerpoint_ae"):
        return render_deck_mac_powerpoint(output_dir, dpi=dpi, deck_id=deck_id)
    if choice in ("lo", "libreoffice", "libreoffice_pymupdf"):
        return render_deck_pngs(output_dir, dpi=dpi, deck_id=deck_id)
    if choice in ("wireframe", "svg", "wireframe_svg"):
        return _render_all_wireframes(output_dir, deck_id=deck_id)

    # Auto-select highest-fidelity renderer installed
    active = caps["active_renderer"]
    if active == "windows_powerpoint_com":
        res = render_deck_win_powerpoint(output_dir, dpi=dpi, deck_id=deck_id)
        if "error" not in res:
            return res
    if active == "mac_powerpoint_ae" or (avail["mac_powerpoint_app"] and avail["appscript"]):
        res = render_deck_mac_powerpoint(output_dir, dpi=dpi, deck_id=deck_id)
        if "error" not in res:
            return res
    if avail["libreoffice"] and avail["pymupdf"]:
        res = render_deck_pngs(output_dir, dpi=dpi, deck_id=deck_id)
        if "error" not in res:
            return res

    out = _render_all_wireframes(output_dir, deck_id=deck_id)
    out["fallback_reason"] = (
        "Neither Microsoft PowerPoint (+ native bridge) nor LibreOffice + PyMuPDF is installed."
    )
    return out


def _render_all_wireframes(output_dir: str, *, deck_id: str | None = None) -> dict[str, Any]:
    from slidegen_mcp.core.store import STORE

    session = STORE.get(deck_id)
    out_dir = Path(output_dir).expanduser().resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    paths: list[str] = []
    for idx in range(1, len(session.prs.slides) + 1):
        res = render_slide_wireframe_svg(
            idx, output_path=str(out_dir / f"slide_{idx:02d}.svg"), deck_id=deck_id
        )
        paths.append(res["path"])
    return {
        "renderer": "wireframe_svg",
        "slide_count": len(paths),
        "paths": paths,
    }
