"""Tests for slidegen_mcp.core.atomic."""

from __future__ import annotations

import io
import zipfile
from pathlib import Path

import pytest
from pptx import Presentation
from pptx.util import Inches

from slidegen_mcp.core.atomic import (
    atomic_save_presentation,
    atomic_write_bytes,
    presentation_to_bytes,
    validate_pptx_bytes,
)
from slidegen_mcp.core.errors import ValidationError
from slidegen_mcp.ooxml.namespaces import qn


def test_atomic_write_and_validate(tmp_path: Path):
    prs = Presentation()
    prs.slide_width = Inches(13.333333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.notes_slide.notes_text_frame.text = "Hello notes"

    out = tmp_path / "deck.pptx"
    res = atomic_save_presentation(prs, out)
    assert res["valid"] is True
    assert out.exists()

    # Check notesMasterIdLst repair & widescreen sldSz repair
    data = out.read_bytes()
    assert validate_pptx_bytes(data)["slide_count"] == 1
    with zipfile.ZipFile(io.BytesIO(data)) as zf:
        pres_xml = zf.read("ppt/presentation.xml").decode("utf-8")
        assert "notesMasterIdLst" in pres_xml
        assert 'type="screen4x3"' not in pres_xml

    # No leftover .tmp files
    assert not list(tmp_path.glob("*.tmp"))


def test_validate_rejects_corrupt_zip():
    with pytest.raises(ValidationError):
        validate_pptx_bytes(b"not a zip file")


def test_validate_rejects_undeclared_mc_prefix():
    prs = Presentation()
    raw = presentation_to_bytes(prs)
    buf = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(raw), "r") as zin, zipfile.ZipFile(buf, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "ppt/presentation.xml":
                data = data.replace(
                    b"</p:presentation>",
                    b'<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
                    b'<mc:Choice Requires="p999"/></mc:AlternateContent></p:presentation>',
                )
            zout.writestr(item, data)
    with pytest.raises(ValidationError, match="p999"):
        validate_pptx_bytes(buf.getvalue())


def test_atomic_write_bytes_replaces_existing(tmp_path: Path):
    p = tmp_path / "data.bin"
    atomic_write_bytes(p, b"first")
    atomic_write_bytes(p, b"second")
    assert p.read_bytes() == b"second"
    _ = qn
