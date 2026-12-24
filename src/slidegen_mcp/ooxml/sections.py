"""OOXML presentation sections (p14:sectionLst) — works identically on Mac & Windows."""

from __future__ import annotations

import uuid
from typing import Any

from lxml import etree

from slidegen_mcp.core.store import STORE
from slidegen_mcp.ooxml.namespaces import NS, qn, sub_el

_SECTION_URI = "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"


def _get_or_create_section_lst(prs: Any) -> etree._Element:
    p_el = prs._element
    ext_lst = p_el.find(qn("p:extLst"))
    if ext_lst is None:
        ext_lst = sub_el(p_el, "p:extLst")
    for ext in ext_lst.findall(qn("p:ext")):
        if ext.get("uri") == _SECTION_URI:
            sec_lst = ext.find(qn("p14:sectionLst"))
            if sec_lst is not None:
                return sec_lst
    ext = sub_el(ext_lst, "p:ext", uri=_SECTION_URI)
    return etree.SubElement(ext, qn("p14:sectionLst"), nsmap={"p14": NS["p14"]})


def add_section(
    name: str,
    slide_indices: list[int],
    *,
    deck_id: str | None = None,
) -> dict[str, Any]:
    """Create a named section grouping the given 1-based slide indices."""
    session = STORE.get(deck_id)
    with session.lock:
        session.snapshot()
        sld_ids = list(session.prs.slides._sldIdLst)
        sec_lst = _get_or_create_section_lst(session.prs)
        sec_id = "{" + str(uuid.uuid4()).upper() + "}"
        sec = sub_el(sec_lst, "p14:section", name=name, id=sec_id)
        id_lst = sub_el(sec, "p14:sldIdLst")
        added = 0
        for idx in slide_indices:
            if 1 <= idx <= len(sld_ids):
                sub_el(id_lst, "p14:sldId", id=str(sld_ids[idx - 1].id))
                added += 1
        return {"name": name, "id": sec_id, "slide_count": added}


def list_sections(*, deck_id: str | None = None) -> dict[str, Any]:
    session = STORE.get(deck_id)
    p_el = session.prs._element
    ext_lst = p_el.find(qn("p:extLst"))
    if ext_lst is None:
        return {"sections": []}
    id_to_idx = {str(el.id): i + 1 for i, el in enumerate(session.prs.slides._sldIdLst)}
    sections: list[dict[str, Any]] = []
    for ext in ext_lst.findall(qn("p:ext")):
        if ext.get("uri") == _SECTION_URI:
            sec_lst = ext.find(qn("p14:sectionLst"))
            if sec_lst is None:
                continue
            for sec in sec_lst.findall(qn("p14:section")):
                id_lst = sec.find(qn("p14:sldIdLst"))
                indices = []
                if id_lst is not None:
                    for sid in id_lst.findall(qn("p14:sldId")):
                        val = sid.get("id")
                        if val in id_to_idx:
                            indices.append(id_to_idx[val])
                sections.append(
                    {"name": sec.get("name", ""), "id": sec.get("id", ""), "slide_indices": indices}
                )
    return {"sections": sections}
