"""Google Material Symbols icon search & dual SVG+PNG fallback OOXML embedding."""

from __future__ import annotations

import io
import json
import re
import urllib.error
import urllib.request
from functools import lru_cache
from typing import Any

from PIL import Image, ImageDraw
from pptx.util import Inches

from slidegen_mcp.config import get_config
from slidegen_mcp.core.colors import hex_to_rgb, resolve_color


@lru_cache(maxsize=4)
def _fetch_icon_metadata(url: str, timeout: float) -> list[dict[str, Any]]:
    req = urllib.request.Request(url, headers={"User-Agent": "slidegen-mcp/0.1"})
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        raw = resp.read().decode("utf-8", errors="replace")
    # Google metadata JSON starts with an anti-XSSI prefix ")]}'\n"
    if raw.startswith(")]}'"):
        raw = raw.split("\n", 1)[1]
    data = json.loads(raw)
    return data.get("icons", [])


def search_icons(query: str, *, limit: int = 15) -> list[dict[str, Any]]:
    """Search Google Material Symbols icons by keyword."""
    cfg = get_config()
    q = query.strip().lower()
    try:
        icons = _fetch_icon_metadata(cfg.icon_metadata_url, cfg.download_timeout)
    except Exception as exc:
        raise RuntimeError(
            f"Could not reach icon metadata ({cfg.icon_metadata_url}): {exc}"
        ) from exc

    scored: list[tuple[int, dict[str, Any]]] = []
    for ic in icons:
        name = ic.get("name", "")
        tags = ic.get("tags", [])
        cats = ic.get("categories", [])
        score = 0
        if q == name:
            score = 100
        elif q in name:
            score = 70
        elif any(q in t.lower() for t in tags):
            score = 40
        elif any(q in c.lower() for c in cats):
            score = 20
        if score > 0:
            scored.append((score, {"name": name, "tags": tags[:6], "categories": cats}))
    scored.sort(key=lambda x: (-x[0], x[1]["name"]))
    return [item for _, item in scored[:limit]]


def download_icon_svg(icon_name: str, *, style: str = "outlined", filled: bool = False) -> str:
    cfg = get_config()
    suffix = "-fill" if filled else ""
    url = f"{cfg.icon_base_url}/{style}/{icon_name}{suffix}.svg"
    req = urllib.request.Request(url, headers={"User-Agent": "slidegen-mcp/0.1"})
    with urllib.request.urlopen(req, timeout=cfg.download_timeout) as resp:
        return resp.read().decode("utf-8", errors="replace")


def colorize_svg(svg_text: str, hex_color: str) -> str:
    if 'fill="' in svg_text:
        return re.sub(r'fill="(?!none)[^"]*"', f'fill="{hex_color}"', svg_text)
    return svg_text.replace("<svg ", f'<svg fill="{hex_color}" ', 1)


def svg_to_png_bytes(svg_text: str, *, size_px: int = 256, fallback_hex: str = "#1D4ED8") -> bytes:
    """Convert SVG to PNG using cairosvg if installed, otherwise draw a crisp fallback badge."""
    try:
        import cairosvg  # type: ignore

        return cairosvg.svg2png(
            bytestring=svg_text.encode("utf-8"), output_width=size_px, output_height=size_px
        )
    except (ImportError, OSError, ValueError, RuntimeError):
        img = Image.new("RGBA", (size_px, size_px), (0, 0, 0, 0))
        draw = ImageDraw.Draw(img)
        r, g, b = hex_to_rgb(fallback_hex)
        pad = size_px // 10
        draw.ellipse((pad, pad, size_px - pad, size_px - pad), fill=(r, g, b, 255))
        buf = io.BytesIO()
        img.save(buf, format="PNG")
        return buf.getvalue()


def _attach_svg_blip(slide: Any, pic: Any, svg_text: str) -> bool:
    """Attach a real <asvg:svgBlip> vector SVG relationship alongside the PNG fallback."""
    from lxml import etree
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT
    from pptx.opc.package import Part
    from pptx.opc.packuri import PackURI

    from slidegen_mcp.ooxml.namespaces import NS, qn

    try:
        existing = {str(p.partname) for p in slide.part.package.iter_parts()}
        n = 1
        while f"/ppt/media/slidegen_icon_{n}.svg" in existing:
            n += 1
        svg_part = Part(
            PackURI(f"/ppt/media/slidegen_icon_{n}.svg"),
            "image/svg+xml",
            slide.part.package,
            svg_text.encode("utf-8"),
        )
        r_id = slide.part.relate_to(svg_part, RT.IMAGE)

        blip = pic._element.find(f".//{qn('a:blip')}")
        if blip is None:
            return False
        ext_lst = blip.find(qn("a:extLst"))
        if ext_lst is None:
            ext_lst = etree.SubElement(blip, qn("a:extLst"))
        ext = etree.SubElement(ext_lst, qn("a:ext"), uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}")
        etree.SubElement(
            ext,
            qn("asvg:svgBlip"),
            nsmap={"asvg": NS["asvg"]},
            **{qn("r:embed"): r_id},
        )
        return True
    except (AttributeError, KeyError, TypeError, ValueError):
        return False


def add_svg_icon_to_slide(
    slide: Any,
    icon_name: str,
    left_in: float,
    top_in: float,
    size_in: float = 0.6,
    *,
    color: str = "accent1",
    style: str = "outlined",
    filled: bool = False,
    alt_text: str | None = None,
    theme_colors: dict[str, str] | None = None,
) -> dict[str, Any]:
    """Insert a Material Symbols icon as dual vector SVG (<asvg:svgBlip>) + crisp PNG fallback."""
    hex_val, _ = resolve_color(color, theme_colors)
    svg_text = colorize_svg(download_icon_svg(icon_name, style=style, filled=filled), hex_val)
    png_bytes = svg_to_png_bytes(svg_text, size_px=256, fallback_hex=hex_val)

    pic = slide.shapes.add_picture(
        io.BytesIO(png_bytes),
        Inches(left_in),
        Inches(top_in),
        width=Inches(size_in),
        height=Inches(size_in),
    )
    pic.name = f"Icon_{icon_name}"
    if alt_text:
        c_nv_pr = pic._element.nvPicPr.cNvPr
        c_nv_pr.set("descr", alt_text)
    svg_embedded = _attach_svg_blip(slide, pic, svg_text)
    return {
        "shape_name": pic.name,
        "shape_id": pic.shape_id,
        "icon": icon_name,
        "color": hex_val,
        "size_in": size_in,
        "svg_embedded": svg_embedded,
    }
