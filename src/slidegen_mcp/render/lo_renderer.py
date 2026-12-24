"""Zero-dependency SVG wireframe renderer + optional LibreOffice PDF->PNG renderer."""

from __future__ import annotations

import contextlib
import html
import shutil
import subprocess
import tempfile
from pathlib import Path
from typing import Any

from slidegen_mcp.builders.slides import get_slide
from slidegen_mcp.core.atomic import atomic_save_presentation
from slidegen_mcp.core.colors import resolve_color
from slidegen_mcp.core.store import STORE
from slidegen_mcp.core.units import emu_to_pt


def render_slide_wireframe_svg(
    slide_index: int, *, output_path: str | None = None, deck_id: str | None = None
) -> dict[str, Any]:
    """Render an instant, zero-dependency SVG wireframe preview of any slide."""
    session = STORE.get(deck_id)
    slide = get_slide(session, slide_index)
    w_pt = emu_to_pt(session.prs.slide_width)
    h_pt = emu_to_pt(session.prs.slide_height)

    from slidegen_mcp.ooxml.namespaces import qn

    bg = resolve_color("lt1", session.theme_colors)[0]
    defs: list[str] = []
    bg_fill_attr = bg
    with contextlib.suppress(AttributeError, KeyError, TypeError, ValueError):
        if slide.background.fill.type == 1:
            bg_fill_attr = f"#{slide.background.fill.fore_color.rgb}"
        else:
            grad_stops = slide._element.findall(
                f".//{qn('p:bg')}/{qn('p:bgPr')}/{qn('a:gradFill')}/{qn('a:gsLst')}/{qn('a:gs')}"
            )
            if len(grad_stops) >= 2:
                stops_svg = []
                for gs in grad_stops:
                    pos = int(gs.get("pos", "0")) / 1000.0
                    srgb = gs.find(qn("a:srgbClr"))
                    if srgb is not None and srgb.get("val"):
                        stops_svg.append(
                            f'<stop offset="{pos:.1f}%" stop-color="#{srgb.get("val").upper()}"/>'
                        )
                if stops_svg:
                    defs.append(
                        f'<linearGradient id="bg_grad" x1="0%" y1="0%" x2="100%" y2="100%">{"".join(stops_svg)}</linearGradient>'
                    )
                    bg_fill_attr = "url(#bg_grad)"

    body: list[str] = []
    for s_idx, sh in enumerate(slide.shapes):
        l, t, w, h = (
            emu_to_pt(sh.left),
            emu_to_pt(sh.top),
            emu_to_pt(sh.width),
            emu_to_pt(sh.height),
        )
        fill = "none"
        stroke = "#94A3B8"
        rx = "0"
        with contextlib.suppress(AttributeError, KeyError, TypeError, ValueError):
            if sh.fill.type == 1:
                fill = f"#{sh.fill.fore_color.rgb}"
            else:
                sp_pr = sh._element.find(qn("p:spPr"))
                if sp_pr is not None:
                    gs_list = sp_pr.findall(f"{qn('a:gradFill')}/{qn('a:gsLst')}/{qn('a:gs')}")
                    if len(gs_list) >= 2:
                        gid = f"sg_{s_idx}"
                        st_svg = []
                        for gs in gs_list:
                            pos = int(gs.get("pos", "0")) / 1000.0
                            srgb = gs.find(qn("a:srgbClr"))
                            if srgb is not None and srgb.get("val"):
                                st_svg.append(
                                    f'<stop offset="{pos:.1f}%" stop-color="#{srgb.get("val").upper()}"/>'
                                )
                        if st_svg:
                            defs.append(
                                f'<linearGradient id="{gid}" x1="0%" y1="0%" x2="100%" y2="100%">{"".join(st_svg)}</linearGradient>'
                            )
                            fill = f"url(#{gid})"
                    prst = sp_pr.find(qn("a:prstGeom"))
                    if prst is not None and prst.get("prst") == "roundRect":
                        rx = f"{min(w, h) * 0.08:.1f}"
        body.append(
            f'<rect x="{l:.1f}" y="{t:.1f}" width="{w:.1f}" height="{h:.1f}" rx="{rx}" fill="{fill}" stroke="{stroke}" stroke-dasharray="3,2" stroke-width="0.6"/>'
        )
        if sh.has_text_frame and sh.text_frame.text.strip():
            label = html.escape(sh.text_frame.text.strip().splitlines()[0][:60])
            text_color = "#334155"
            with contextlib.suppress(AttributeError, IndexError, TypeError, ValueError):
                r0 = sh.text_frame.paragraphs[0].runs[0]
                text_color = f"#{r0.font.color.rgb}"
            body.append(
                f'<text x="{l + 4:.1f}" y="{t + min(h - 4, 16):.1f}" font-family="Arial, sans-serif" font-size="11" fill="{text_color}">{label}</text>'
            )

    defs_block = f"<defs>{''.join(defs)}</defs>" if defs else ""
    parts = [
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {w_pt:.1f} {h_pt:.1f}" width="{w_pt:.0f}" height="{h_pt:.0f}">',
        defs_block,
        f'<rect x="0" y="0" width="{w_pt:.1f}" height="{h_pt:.1f}" fill="{bg_fill_attr}" stroke="#CBD5E1" stroke-width="1"/>',
        *body,
        "</svg>",
    ]
    svg = "\n".join(p for p in parts if p)

    if output_path:
        dest = Path(output_path).expanduser().resolve()
        dest.parent.mkdir(parents=True, exist_ok=True)
        dest.write_text(svg, encoding="utf-8")
        return {
            "slide_index": slide_index,
            "renderer": "wireframe_svg",
            "path": str(dest),
            "bytes": len(svg),
        }
    return {"slide_index": slide_index, "renderer": "wireframe_svg", "svg": svg}


def render_deck_pngs(
    output_dir: str, *, dpi: int = 150, deck_id: str | None = None
) -> dict[str, Any]:
    """Render all slides to PNG using LibreOffice headless + PyMuPDF when available."""
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        return {
            "error": "LibreOffice ('soffice') is not installed.",
            "hint": "Install LibreOffice (e.g. `brew install --cask libreoffice`) or use ppt_render_wireframe_svg for zero-dependency previews.",
        }
    try:
        import fitz  # type: ignore
    except ImportError:
        return {
            "error": "PyMuPDF ('fitz') is not installed.",
            "hint": "Install optional extra: `pip install 'slidegen-mcp[render]'`.",
        }

    session = STORE.get(deck_id)
    out_dir = Path(output_dir).expanduser().resolve()
    out_dir.mkdir(parents=True, exist_ok=True)

    with tempfile.TemporaryDirectory() as tmp:
        tmp_pptx = Path(tmp) / "deck.pptx"
        with session.lock:
            atomic_save_presentation(session.prs, tmp_pptx)
        subprocess.run(
            [soffice, "--headless", "--convert-to", "pdf", "--outdir", tmp, str(tmp_pptx)],
            check=True,
            capture_output=True,
            text=True,
            timeout=120,
        )
        pdf_path = Path(tmp) / "deck.pdf"
        doc = fitz.open(str(pdf_path))
        paths: list[str] = []
        zoom = dpi / 72.0
        mat = fitz.Matrix(zoom, zoom)
        for i, page in enumerate(doc, start=1):
            pix = page.get_pixmap(matrix=mat)
            png_path = out_dir / f"slide_{i:02d}.png"
            pix.save(str(png_path))
            paths.append(str(png_path))
        doc.close()

    return {
        "renderer": "libreoffice_pymupdf",
        "dpi": dpi,
        "slide_count": len(paths),
        "paths": paths,
    }
