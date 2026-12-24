"""OOXML slide comments with exact XY coordinates on both macOS and Windows."""

from __future__ import annotations

from datetime import UTC, datetime
from typing import Any

from lxml import etree
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.package import Part
from pptx.opc.packuri import PackURI

from slidegen_mcp.ooxml.namespaces import NS

_CM_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
_CM_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.presentationml.comments+xml"
_CM_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
_AUTHORS_CONTENT_TYPE = (
    "application/vnd.openxmlformats-officedocument.presentationml.commentAuthors+xml"
)
_AUTHORS_REL_TYPE = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/commentAuthors"
)


def _get_or_create_authors_part(prs: Any) -> tuple[Part, etree._Element]:
    prs_part = prs.part
    for rel in prs_part.rels.values():
        if rel.reltype == _AUTHORS_REL_TYPE:
            part = rel.target_part
            return part, etree.fromstring(part.blob)
    root = etree.Element(f"{{{_CM_NS}}}cmAuthorLst", nsmap={"p": _CM_NS})
    part = Part(
        PackURI("/ppt/commentAuthors.xml"),
        _AUTHORS_CONTENT_TYPE,
        prs_part.package,
        etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True),
    )
    prs_part.relate_to(part, _AUTHORS_REL_TYPE)
    return part, root


def _ensure_author(prs: Any, author_name: str, initials: str) -> int:
    part, root = _get_or_create_authors_part(prs)
    for au in root.findall(f"{{{_CM_NS}}}cmAuthor"):
        if au.get("name") == author_name:
            return int(au.get("id"))
    existing = [int(a.get("id", 0)) for a in root.findall(f"{{{_CM_NS}}}cmAuthor")]
    new_id = max(existing, default=0) + 1
    etree.SubElement(
        root,
        f"{{{_CM_NS}}}cmAuthor",
        id=str(new_id),
        name=author_name,
        initials=initials,
        lastIdx="0",
        clrIdx=str(new_id % 9),
    )
    part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    return new_id


def _get_comments_part(slide: Any) -> tuple[Part | None, etree._Element | None]:
    for rel in slide.part.rels.values():
        if rel.reltype == _CM_REL_TYPE:
            part = rel.target_part
            return part, etree.fromstring(part.blob)
    return None, None


def _next_comment_packuri(slide: Any) -> PackURI:
    """Pick a collision-free /ppt/comments/commentN.xml PackURI across the package."""
    existing = {str(part.partname) for part in slide.part.package.iter_parts()}
    n = 1
    while f"/ppt/comments/comment{n}.xml" in existing:
        n += 1
    return PackURI(f"/ppt/comments/comment{n}.xml")


def add_comment(
    prs: Any,
    slide: Any,
    slide_index: int,
    text: str,
    *,
    author: str = "SlideGen",
    initials: str = "SC",
    x_pt: float = 40.0,
    y_pt: float = 40.0,
) -> dict[str, Any]:
    """Add a comment with exact XY coordinates directly in OOXML (no PowerPoint/VBA needed)."""
    author_id = _ensure_author(prs, author, initials)
    part, root = _get_comments_part(slide)
    if part is None or root is None:
        root = etree.Element(f"{{{_CM_NS}}}cmLst", nsmap={"p": _CM_NS})
        part = Part(
            _next_comment_packuri(slide),
            _CM_CONTENT_TYPE,
            slide.part.package,
            b"",
        )
        slide.part.relate_to(part, _CM_REL_TYPE)

    existing_idx = [int(cm.get("idx", 0)) for cm in root.findall(f"{{{_CM_NS}}}cm")]
    idx = max(existing_idx, default=0) + 1
    dt = datetime.now(UTC).strftime("%Y-%m-%dT%H:%M:%S.000")
    cm = etree.SubElement(root, f"{{{_CM_NS}}}cm", authorId=str(author_id), dt=dt, idx=str(idx))
    etree.SubElement(cm, f"{{{_CM_NS}}}pos", x=str(round(x_pt * 8)), y=str(round(y_pt * 8)))
    etree.SubElement(cm, f"{{{_CM_NS}}}text").text = text
    part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    _ = (RT, NS)
    return {"idx": idx, "author": author, "text": text, "x_pt": x_pt, "y_pt": y_pt, "dt": dt}


def list_comments(slide: Any) -> list[dict[str, Any]]:
    _, root = _get_comments_part(slide)
    if root is None:
        return []
    out: list[dict[str, Any]] = []
    for cm in root.findall(f"{{{_CM_NS}}}cm"):
        pos = cm.find(f"{{{_CM_NS}}}pos")
        txt = cm.find(f"{{{_CM_NS}}}text")
        out.append(
            {
                "idx": int(cm.get("idx", 0)),
                "author_id": int(cm.get("authorId", 0)),
                "dt": cm.get("dt"),
                "text": txt.text if txt is not None and txt.text else "",
                "x_pt": round(int(pos.get("x", 0)) / 8, 1) if pos is not None else 0.0,
                "y_pt": round(int(pos.get("y", 0)) / 8, 1) if pos is not None else 0.0,
            }
        )
    return out


def delete_comment(slide: Any, idx: int) -> bool:
    part, root = _get_comments_part(slide)
    if part is None or root is None:
        return False
    for cm in list(root.findall(f"{{{_CM_NS}}}cm")):
        if int(cm.get("idx", -1)) == idx:
            root.remove(cm)
            part._blob = etree.tostring(
                root, xml_declaration=True, encoding="UTF-8", standalone=True
            )
            return True
    return False
