"""Layout geometry operations: align, distribute, z-order, and duplicate shape."""

from __future__ import annotations

from copy import deepcopy
from typing import Any

from pptx.util import Inches

from slidegen_mcp.builders.slides import find_shape, get_slide
from slidegen_mcp.core.store import STORE


def align_shapes(
    slide_index: int,
    shape_names: list[str],
    alignment: str,
    *,
    deck_id: str | None = None,
) -> dict[str, Any]:
    """Align multiple shapes (left, right, center, top, bottom, middle)."""
    if len(shape_names) < 2:
        raise ValueError("Provide at least 2 shape names to align.")
    mode = alignment.strip().lower()
    session = STORE.get(deck_id)
    with session.lock:
        slide = get_slide(session, slide_index)
        targets = [find_shape(slide, n, slide_index) for n in shape_names]
        session.snapshot()
        if mode == "left":
            ref = min(s.left for s in targets)
            for s in targets:
                s.left = ref
        elif mode == "right":
            ref = max(s.left + s.width for s in targets)
            for s in targets:
                s.left = ref - s.width
        elif mode in ("center", "center_h"):
            ref = int(sum(s.left + s.width / 2 for s in targets) / len(targets))
            for s in targets:
                s.left = ref - int(s.width / 2)
        elif mode == "top":
            ref = min(s.top for s in targets)
            for s in targets:
                s.top = ref
        elif mode == "bottom":
            ref = max(s.top + s.height for s in targets)
            for s in targets:
                s.top = ref - s.height
        elif mode in ("middle", "center_v"):
            ref = int(sum(s.top + s.height / 2 for s in targets) / len(targets))
            for s in targets:
                s.top = ref - int(s.height / 2)
        else:
            raise ValueError(
                f"Unsupported alignment {alignment!r}. Use left, right, center, top, bottom, or middle."
            )
        return {"aligned": [s.name for s in targets], "mode": mode}


def distribute_shapes(
    slide_index: int,
    shape_names: list[str],
    direction: str = "horizontal",
    *,
    deck_id: str | None = None,
) -> dict[str, Any]:
    """Evenly distribute 3+ shapes horizontally or vertically."""
    if len(shape_names) < 3:
        raise ValueError("Provide at least 3 shape names to distribute.")
    dir_norm = direction.strip().lower()
    session = STORE.get(deck_id)
    with session.lock:
        slide = get_slide(session, slide_index)
        targets = [find_shape(slide, n, slide_index) for n in shape_names]
        session.snapshot()
        if dir_norm.startswith("h"):
            targets.sort(key=lambda s: s.left)
            span = (targets[-1].left + targets[-1].width) - targets[0].left
            total_w = sum(s.width for s in targets)
            gap = (span - total_w) / (len(targets) - 1)
            cursor = float(targets[0].left)
            for s in targets:
                s.left = round(cursor)
                cursor += s.width + gap
        elif dir_norm.startswith("v"):
            targets.sort(key=lambda s: s.top)
            span = (targets[-1].top + targets[-1].height) - targets[0].top
            total_h = sum(s.height for s in targets)
            gap = (span - total_h) / (len(targets) - 1)
            cursor = float(targets[0].top)
            for s in targets:
                s.top = round(cursor)
                cursor += s.height + gap
        else:
            raise ValueError(
                f"Unsupported direction {direction!r}. Use 'horizontal' or 'vertical'."
            )
        return {"distributed": [s.name for s in targets], "direction": dir_norm}


def set_z_order(
    slide_index: int,
    shape_name: str,
    position: str = "front",
    *,
    deck_id: str | None = None,
) -> dict[str, Any]:
    """Move a shape to the front or back of its slide's stacking order."""
    session = STORE.get(deck_id)
    pos = position.strip().lower()
    with session.lock:
        slide = get_slide(session, slide_index)
        sh = find_shape(slide, shape_name, slide_index)
        session.snapshot()
        sp_tree = slide.shapes._spTree
        el = sh._element
        sp_tree.remove(el)
        if pos == "front":
            sp_tree.append(el)
        elif pos == "back":
            # Keep nvGrpSpPr and grpSpPr as the first two children
            sp_tree.insert(2, el)
        else:
            raise ValueError(f"Unsupported z-order position {position!r}. Use 'front' or 'back'.")
        return {"shape_name": sh.name, "position": pos}


def duplicate_shape(
    slide_index: int,
    shape_name: str,
    *,
    offset_x_in: float = 0.25,
    offset_y_in: float = 0.25,
    new_name: str | None = None,
    deck_id: str | None = None,
) -> dict[str, Any]:
    """Duplicate a shape on the same slide with an optional offset."""
    session = STORE.get(deck_id)
    with session.lock:
        slide = get_slide(session, slide_index)
        src = find_shape(slide, shape_name, slide_index)
        session.snapshot()
        el = deepcopy(src._element)
        # Assign unique shape id
        max_id = max((s.shape_id for s in slide.shapes), default=1)
        c_nv = el.find(".//{http://schemas.openxmlformats.org/presentationml/2006/main}cNvPr")
        created_name = new_name or f"{src.name} Copy"
        if c_nv is not None:
            c_nv.set("id", str(max_id + 1))
            c_nv.set("name", created_name)
        slide.shapes._spTree.append(el)
        dup = slide.shapes[-1]
        dup.left = src.left + Inches(offset_x_in)
        dup.top = src.top + Inches(offset_y_in)
        return {"source": src.name, "shape_name": dup.name, "shape_id": dup.shape_id}
