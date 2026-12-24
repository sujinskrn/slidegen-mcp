"""Optional Windows native PowerPoint renderer (COM -> pixel-exact PNG)."""

from __future__ import annotations

import sys
import tempfile
from pathlib import Path
from typing import Any

from slidegen_mcp.core.atomic import atomic_save_presentation
from slidegen_mcp.core.store import STORE


def render_deck_win_powerpoint(
    output_dir: str,
    *,
    dpi: int = 150,
    deck_id: str | None = None,
) -> dict[str, Any]:
    """Export pixel-exact PNGs using Microsoft PowerPoint COM on Windows."""
    if sys.platform != "win32":
        return {"error": "windows_powerpoint_com renderer is only available on Windows."}
    try:
        import win32com.client  # type: ignore
    except ImportError:
        return {
            "error": "Optional dependency 'pywin32' is not installed.",
            "hint": "Install with: uv pip install 'slidegen-mcp[native-win]'",
        }

    session = STORE.get(deck_id)
    out_dir = Path(output_dir).expanduser().resolve()
    out_dir.mkdir(parents=True, exist_ok=True)

    with tempfile.TemporaryDirectory() as tmp:
        tmp_pptx = Path(tmp) / "deck.pptx"
        with session.lock:
            atomic_save_presentation(session.prs, tmp_pptx)
            width_px = round(session.prs.slide_width.inches * dpi)
            height_px = round(session.prs.slide_height.inches * dpi)

        app = win32com.client.Dispatch("PowerPoint.Application")
        pres = app.Presentations.Open(
            str(tmp_pptx), ReadOnly=True, Untitled=False, WithWindow=False
        )
        paths: list[str] = []
        try:
            for i in range(1, pres.Slides.Count + 1):
                png_path = out_dir / f"slide_{i:02d}.png"
                pres.Slides(i).Export(str(png_path), "PNG", width_px, height_px)
                paths.append(str(png_path))
        finally:
            pres.Close()

    return {
        "renderer": "windows_powerpoint_com",
        "dpi": dpi,
        "slide_count": len(paths),
        "paths": paths,
    }
