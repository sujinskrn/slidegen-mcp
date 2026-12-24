---
name: deck-storytelling
description: Narrative structure and slide sequencing guide for pitch decks, proposals, reports, and technical reviews.
---

# Deck Storytelling Guide (`slidegen-mcp`)

## 1. Plan Before Building
Outline the deck as a sequence of **one-sentence takeaways** before calling builders:
- **Title / Hero:** Who this is for and the core promise (`ppt_build_hero_slide`).
- **Context / Problem:** Why now? Use a clean comparison or KPI row (`ppt_build_kpi_slide` / `ppt_build_two_column_slide`).
- **Solution / Architecture:** 3–4 scannable cards (`ppt_build_cards_slide`).
- **Proof / Data:** Native editable chart with a short takeaway callout (`ppt_build_chart_slide`).
- **Matrix / Details:** Clean striped table (`ppt_build_table_slide`).
- **Roadmap / Next Steps:** 3–5 milestone timeline (`ppt_build_timeline_slide`).
- **Closing:** Memorable pull-quote or clear call-to-action (`ppt_build_quote_slide`).

## 2. Density Discipline
- Aim for **15–40 words per slide** in presentation decks; put detailed prose in **speaker notes** (`notes=...`).
- Vary slide layouts so no two consecutive slides look identical.
- Prefer **3–4 cards** or **3–4 KPIs** per row rather than crowding 6+ items.
