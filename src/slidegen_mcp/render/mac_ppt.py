"""Optional macOS native PowerPoint renderer (Apple Events -> PDF -> Quartz PNG, no VBA)."""

from __future__ import annotations

import shutil
import sys
import tempfile
from pathlib import Path
from typing import Any

from slidegen_mcp.core.atomic import atomic_save_presentation
from slidegen_mcp.core.store import STORE


def render_deck_mac_powerpoint(
    output_dir: str,
    *,
    dpi: int = 150,
    deck_id: str | None = None,
) -> dict[str, Any]:
    """Export pixel-exact PNGs using Microsoft PowerPoint for Mac (no VBA add-in required)."""
    if sys.platform != "darwin":
        return {"error": "mac_powerpoint_ae renderer is only available on macOS."}
    if not Path("/Applications/Microsoft PowerPoint.app").exists():
        return {
            "error": "Microsoft PowerPoint for Mac is not installed.",
            "hint": "Use ppt_render_auto (falls back to LibreOffice or zero-dependency wireframe SVGs).",
        }
    try:
        from appscript import app, k, mactypes  # type: ignore
    except ImportError:
        return {
            "error": "Optional dependency 'appscript' is not installed.",
            "hint": "Install with: uv pip install 'slidegen-mcp[native-mac]'",
        }

    session = STORE.get(deck_id)
    out_dir = Path(output_dir).expanduser().resolve()
    out_dir.mkdir(parents=True, exist_ok=True)

    # Stage inside PowerPoint's sandboxed Group Container to avoid macOS permission hangs
    container = (
        Path.home() / "Library/Group Containers/UBF8T346G9.Office/TemporaryItems/slidegen_render"
    )
    container.mkdir(parents=True, exist_ok=True)

    with tempfile.TemporaryDirectory(dir=str(container)) as tmp:
        tmp_pptx = Path(tmp) / "deck.pptx"
        tmp_pdf = Path(tmp) / "deck.pdf"
        with session.lock:
            atomic_save_presentation(session.prs, tmp_pptx)

        pp = app(id="com.microsoft.Powerpoint", terms="sdef")
        pres = pp.open(mactypes.File(str(tmp_pptx)))
        try:
            pres.save(in_=mactypes.File(str(tmp_pdf)), as_=k.save_as_PDF)
        finally:
            pres.close(saving=k.no)

        if not tmp_pdf.exists():
            return {"error": "PowerPoint for Mac did not produce a PDF export."}

        # Render PDF pages to PNG using PyMuPDF if available, else copy the PDF
        try:
            import fitz  # type: ignore

            doc = fitz.open(str(tmp_pdf))
            paths: list[str] = []
            mat = fitz.Matrix(dpi / 72.0, dpi / 72.0)
            for i, page in enumerate(doc, start=1):
                png_path = out_dir / f"slide_{i:02d}.png"
                page.get_pixmap(matrix=mat).save(str(png_path))
                paths.append(str(png_path))
            doc.close()
            return {
                "renderer": "mac_powerpoint_ae",
                "dpi": dpi,
                "slide_count": len(paths),
                "paths": paths,
            }
        except ImportError:
            dest_pdf = out_dir / "deck.pdf"
            shutil.copy2(tmp_pdf, dest_pdf)
            return {
                "renderer": "mac_powerpoint_ae",
                "format": "pdf",
                "paths": [str(dest_pdf)],
                "hint": "Install 'slidegen-mcp[render]' (PyMuPDF) to split the PDF into per-slide PNGs.",
            }
