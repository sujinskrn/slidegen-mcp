---
name: slide-design
description: Practical visual design system for clean, cross-platform PowerPoint slides built with slidegen-mcp.
---

# Slide Design Guide (`slidegen-mcp`)

## 1. Canvas & Margins
- Standard widescreen 16:9 canvas: **13.333 in × 7.5 in**.
- Keep outer margins at **0.65 in** left/right and **0.45 in** top/bottom.
- Never place text or key visuals outside the safe zone unless intentionally decorative.

## 2. Visual Hierarchy
- **One message per slide:** short title (max 1 line, 24–28 pt bold), concise subtitle/lead (12–14 pt), clean visual proof area.
- **Cover/Hero slides:** 40–44 pt bold title, high contrast on dark gradient (`dark=True`) or clean light background.
- **Minimum body text:** **11 pt** for body/tables, **9 pt** for footers/page numbers. Never drop below 9 pt.

## 3. Color & Contrast
- Use **one primary accent** (`accent1`) and muted neutrals (`dk1`, `dk2`, `lt1`, `lt2`).
- Maintain **WCAG AA contrast**: ≥ 4.5:1 for normal text, ≥ 3.0:1 for large/bold text (≥ 18 pt or bold ≥ 14 pt).
- Prefer theme color slots (`accent1`..`accent6`, `dk1`, `lt1`) over hardcoded hex codes so re-theming works instantly.

## 4. Cross-Platform Fonts (Mac ↔ Windows)
- Stick to **Calibri**, **Aptos**, **Arial**, **Georgia**, **Verdana**, or **Courier New**.
- Avoid macOS-only fonts (`SF Pro`, `Helvetica Neue`, `Avenir`) unless substituting automatically.

## 5. Quality Gate
- Always call `ppt_check_layout` before `ppt_save_presentation`.
- Run `ppt_auto_fix_layout` to resolve any `off_slide` or `text_overflow` warnings.
- Batch related slide calls with `ppt_run_steps` for maximum speed and consistency.
