"""Automatic safe layout fixer — resolves off-slide bounds and text overflow in place."""

from __future__ import annotations

from typing import Any

from pptx.util import Inches

from slidegen_mcp.core.store import STORE
from slidegen_mcp.core.units import emu_to_pt
from slidegen_mcp.qa.layout import check_layout


def auto_fix_layout(
    *,
    slide_index: int | None = None,
    margin_in: float = 0.4,
    deck_id: str | None = None,
) -> dict[str, Any]:
    """Safely auto-fix off_slide and text_overflow issues detected by check_layout."""
    session = STORE.get(deck_id)
    report_before = check_layout(slide_index=slide_index, deck_id=deck_id)
    fixes: list[dict[str, Any]] = []

    with session.lock:
        if report_before["issue_count"] == 0:
            return {"fixed_count": 0, "fixes": [], "remaining_issues": 0}
        session.snapshot()
        w_in = session.prs.slide_width.inches
        h_in = session.prs.slide_height.inches

        for issue in report_before["issues"]:
            s_idx = issue.get("slide_index")
            sh_name = issue.get("shape")
            if not s_idx or not sh_name:
                continue
            slide = session.prs.slides[s_idx - 1]
            sh = next((x for x in slide.shapes if x.name == sh_name), None)
            if sh is None:
                continue

            if issue["type"] == "off_slide":
                l = sh.left.inches
                t = sh.top.inches
                w = sh.width.inches
                h = sh.height.inches
                new_w = min(w, w_in - 2 * margin_in)
                new_h = min(h, h_in - 2 * margin_in)
                new_l = max(margin_in, min(l, w_in - margin_in - new_w))
                new_t = max(margin_in, min(t, h_in - margin_in - new_h))
                sh.width = Inches(new_w)
                sh.height = Inches(new_h)
                sh.left = Inches(new_l)
                sh.top = Inches(new_t)
                fixes.append({"slide_index": s_idx, "shape": sh_name, "action": "clamped_to_slide"})

            elif issue["type"] == "text_overflow" and "suggested_height_in" in issue:
                sugg = float(issue["suggested_height_in"])
                max_h = max(0.3, h_in - margin_in - emu_to_pt(sh.top) / 72.0)
                sh.height = Inches(min(sugg, max_h))
                fixes.append(
                    {
                        "slide_index": s_idx,
                        "shape": sh_name,
                        "action": "expanded_height",
                        "height_in": round(min(sugg, max_h), 2),
                    }
                )

    report_after = check_layout(slide_index=slide_index, deck_id=deck_id)
    return {
        "fixed_count": len(fixes),
        "fixes": fixes,
        "before_issues": report_before["issue_count"],
        "remaining_issues": report_after["issue_count"],
    }
