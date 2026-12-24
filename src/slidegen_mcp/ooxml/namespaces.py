"""ECMA-376 / OpenXML namespace URIs and lxml helper builders."""

from __future__ import annotations

from lxml import etree

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "dgm": "http://schemas.openxmlformats.org/drawingml/2006/diagram",
    "p14": "http://schemas.microsoft.com/office/powerpoint/2010/main",
    "p15": "http://schemas.microsoft.com/office/powerpoint/2012/main",
    "p159": "http://schemas.microsoft.com/office/powerpoint/2015/09/main",
    "a14": "http://schemas.microsoft.com/office/drawing/2010/main",
    "asvg": "http://schemas.microsoft.com/office/drawing/2016/SVG/main",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
}


def qn(tag: str) -> str:
    """Expand 'p:transition' into Clark notation '{uri}transition'."""
    prefix, local = tag.split(":", 1)
    return f"{{{NS[prefix]}}}{local}"


def make_el(tag: str, attrib: dict[str, str] | None = None, **kwargs: str) -> etree._Element:
    """Create an lxml element with namespace prefix expansion."""
    merged = {}
    if attrib:
        merged.update(attrib)
    merged.update(kwargs)
    return etree.Element(qn(tag), merged)


def sub_el(
    parent: etree._Element,
    tag: str,
    attrib: dict[str, str] | None = None,
    **kwargs: str,
) -> etree._Element:
    """Append a namespaced child element."""
    merged = {}
    if attrib:
        merged.update(attrib)
    merged.update(kwargs)
    return etree.SubElement(parent, qn(tag), merged)


def remove_children(parent: etree._Element, *tags: str) -> None:
    """Remove all direct children matching any of the given prefixed tags."""
    targets = {qn(t) for t in tags}
    for child in list(parent):
        if child.tag in targets:
            parent.remove(child)
