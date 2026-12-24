"""Shared pytest fixtures mirroring src/slidegen_mcp/."""

from __future__ import annotations

import shutil
import subprocess
import sys
import uuid
from pathlib import Path

import pytest
from PIL import Image

from slidegen_mcp.core.store import STORE
from slidegen_mcp.server import build_catalog


@pytest.fixture
def catalog():
    return build_catalog()


@pytest.fixture
def deck_id(catalog):
    """Create a fresh isolated deck per test and always close it after."""
    did = f"test_{uuid.uuid4().hex[:8]}"
    catalog.run("ppt_create_presentation", {"deck_id": did, "theme": "corporate_blue"})
    yield did
    STORE.close(did)


@pytest.fixture
def sample_png(tmp_path: Path) -> Path:
    p = tmp_path / "swatch.png"
    Image.new("RGBA", (240, 120), (29, 78, 216, 255)).save(p)
    return p


def assert_qlmanage_ok(pptx_path: Path, out_dir: Path) -> None:
    """Assert macOS Quick Look accepts the generated .pptx when running on macOS."""
    if sys.platform == "darwin" and shutil.which("qlmanage"):
        res = subprocess.run(
            ["qlmanage", "-p", "-o", str(out_dir), str(pptx_path)],
            capture_output=True,
            text=True,
            timeout=15,
            check=False,
        )
        assert "produced a preview" in (res.stdout + res.stderr), res.stdout + res.stderr
