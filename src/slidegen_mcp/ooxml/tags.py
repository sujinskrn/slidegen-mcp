"""OOXML custom tags stored on shapes/slides/presentations (works identically on Mac & Win)."""

from __future__ import annotations

from typing import Any

from lxml import etree

from slidegen_mcp.ooxml.namespaces import qn, sub_el

# Uses standard DrawingML a:extLst custom data on shapes (no VBA required!)
_TAG_URI = "{C0E6B2D8-7E4A-4B21-9A55-51DECAFE0001}"
_TAG_NS = "http://slidegen.dev/ooxml/tags/2026"
_TAG_QNAME = f"{{{_TAG_NS}}}tag"


def set_shape_tag(shape: Any, key: str, value: str) -> dict[str, str]:
    """Attach a namespaced key/value tag directly inside a shape's OOXML element."""
    nv = shape._element.find(f".//{qn('p:cNvPr')}")
    if nv is None:
        raise ValueError("Shape has no p:cNvPr element to store tags.")
    ext_lst = nv.find(qn("a:extLst"))
    if ext_lst is None:
        ext_lst = sub_el(nv, "a:extLst")
    ext = None
    for candidate in ext_lst.findall(qn("a:ext")):
        if candidate.get("uri") == _TAG_URI:
            ext = candidate
            break
    if ext is None:
        ext = sub_el(ext_lst, "a:ext", uri=_TAG_URI)
    # Remove existing key if present (matches both namespaced and legacy unqualified tags)
    for child in list(ext):
        if child.get("name") == key:
            ext.remove(child)
    etree.SubElement(ext, _TAG_QNAME, nsmap={"sc": _TAG_NS}, name=key, val=value)
    return {key: value}


def get_shape_tags(shape: Any) -> dict[str, str]:
    nv = shape._element.find(f".//{qn('p:cNvPr')}")
    if nv is None:
        return {}
    ext_lst = nv.find(qn("a:extLst"))
    if ext_lst is None:
        return {}
    tags: dict[str, str] = {}
    for ext in ext_lst.findall(qn("a:ext")):
        if ext.get("uri") == _TAG_URI:
            for child in ext:
                name = child.get("name")
                if name is not None:
                    tags[name] = child.get("val", "")
    return tags
