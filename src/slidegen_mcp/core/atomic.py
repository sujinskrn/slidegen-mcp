"""Atomic file persistence so failed calls never corrupt a .pptx file."""

from __future__ import annotations

import io
import os
import tempfile
import zipfile
from pathlib import Path
from typing import Any

from pptx.presentation import Presentation as PresentationType

from slidegen_mcp.core.errors import ValidationError


def validate_pptx_bytes(data: bytes) -> dict[str, Any]:
    """Validate that a byte buffer is a structurally valid OOXML .pptx archive."""
    from lxml import etree

    buf = io.BytesIO(data)
    if not zipfile.is_zipfile(buf):
        raise ValidationError("Generated buffer is not a valid ZIP/OOXML archive.")
    buf.seek(0)
    mc_choice_tag = "{http://schemas.openxmlformats.org/markup-compatibility/2006}Choice"
    with zipfile.ZipFile(buf, "r") as zf:
        bad = zf.testzip()
        if bad is not None:
            raise ValidationError(f"Corrupt ZIP entry in presentation: {bad}")
        names = set(zf.namelist())
        required = {"[Content_Types].xml", "ppt/presentation.xml"}
        missing = required - names
        if missing:
            raise ValidationError(f"Missing required OOXML parts: {sorted(missing)}")
        for name in names:
            if name.endswith((".xml", ".rels")):
                try:
                    root = etree.fromstring(zf.read(name))
                except etree.XMLSyntaxError as exc:
                    raise ValidationError(f"Malformed XML in {name}: {exc}") from exc
                for ch in root.iter(mc_choice_tag):
                    for req in (ch.get("Requires") or "").split():
                        if req not in (ch.nsmap or {}):
                            raise ValidationError(
                                f"Undeclared Markup Compatibility prefix {req!r} in {name}"
                            )
        slide_parts = sorted(
            n for n in names if n.startswith("ppt/slides/slide") and n.endswith(".xml")
        )
        return {
            "valid": True,
            "size_bytes": len(data),
            "part_count": len(names),
            "slide_count": len(slide_parts),
        }


def repair_notes_master_and_slide_size(prs: PresentationType) -> None:
    """Fix two known python-pptx 1.0.2 bugs that break macOS Keynote & Quick Look:

    1. Ensure <p:notesMasterIdLst> is declared in presentation.xml whenever a
       notesMaster relationship exists in presentation.xml.rels.
    2. Remove misleading type='screen4x3' when slide dimensions are widescreen (16:9).
    """
    from slidegen_mcp.ooxml.namespaces import qn, sub_el

    p_el = prs._element
    # 1. Fix notesMasterIdLst (missing in python-pptx when notes_slide is created)
    nm_rel_type = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster"
    nm_rid = None
    for rel in prs.part.rels.values():
        if rel.reltype == nm_rel_type:
            nm_rid = rel.rId
            break
    if nm_rid and p_el.find(qn("p:notesMasterIdLst")) is None:
        sld_master_lst = p_el.find(qn("p:sldMasterIdLst"))
        nm_lst = sub_el(p_el, "p:notesMasterIdLst")
        sub_el(nm_lst, "p:notesMasterId", **{qn("r:id"): nm_rid})
        p_el.remove(nm_lst)
        insert_at = (list(p_el).index(sld_master_lst) + 1) if sld_master_lst is not None else 0
        p_el.insert(insert_at, nm_lst)

    # 2. Fix misleading screen4x3 type on widescreen slides
    sld_sz = p_el.find(qn("p:sldSz"))
    if sld_sz is not None:
        cx = int(sld_sz.get("cx", "0") or "0")
        cy = int(sld_sz.get("cy", "1") or "1")
        if cy > 0 and abs((cx / cy) - (16.0 / 9.0)) < 0.05 and sld_sz.get("type") == "screen4x3":
            sld_sz.set("type", "custom")


def presentation_to_bytes(prs: PresentationType) -> bytes:
    """Repair known python-pptx OOXML bugs and serialize into an in-memory bytes buffer."""
    repair_notes_master_and_slide_size(prs)
    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()


def atomic_write_bytes(target_path: str | Path, data: bytes) -> Path:
    """Atomically write bytes to target_path via temp file + fsync + os.replace."""
    dest = Path(target_path).expanduser().resolve()
    dest.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(prefix=f".{dest.stem}.", suffix=".tmp", dir=str(dest.parent))
    tmp_path = Path(tmp_name)
    try:
        with os.fdopen(fd, "wb") as f:
            f.write(data)
            f.flush()
            os.fsync(f.fileno())
        os.replace(tmp_path, dest)
    except Exception:
        try:
            tmp_path.unlink(missing_ok=True)
        except OSError:
            pass
        raise
    return dest


def atomic_save_presentation(prs: PresentationType, target_path: str | Path) -> dict[str, Any]:
    """Serialize, validate OOXML integrity, and atomically write a presentation."""
    data = presentation_to_bytes(prs)
    report = validate_pptx_bytes(data)
    dest = atomic_write_bytes(target_path, data)
    return {
        "path": str(dest),
        **report,
    }
