# Design Contract: `lecture_editorial`

**Applies to:** University lectures, technical workshops, and classroom slide decks compiled via `src/ppt_engine/lecture/`.  
**Overrides:** Consulting read-ahead defaults (`10.5 pt` body, mandatory action titles, mandatory takeaway bars, max 2 bullets/card).

---

## Core Invariants

1. **Projector Readability Floor (`>= 12.0 pt`):**
   - No text anywhere (body, table cells, captions, footer, page numbers, chart axes) may drop below `12.0 pt`.
   - Preferred classroom body range: `12.5–16.0 pt`; display/divider titles: `30–42 pt`.
2. **Paired Monospace Typography:**
   - Code blocks, terminal output, and Excel formulas render in `theme.ppt_font_family_mono` (`Consolas` / `Courier New` / `Aptos Mono`), never proportional sans-serif.
3. **Open-Editorial Pacing (Week 13 Capstone Aesthetic):**
   - Alternate light canvas slides with full-bleed brand Cobalt (`#1B4EC4`) `section_divider` or `open_statement` breathers every 4–6 slides.
   - Use borderless `open_concept` splits with thin vertical accent rules instead of heavy card grids whenever teaching concepts or definitions.
   - Omit takeaway bars unless a slide genuinely warrants a closing synthesis—reclaim vertical height automatically via `CanvasSlot`.
4. **Hybrid Visual & Chart Routing:**
   - Pass through prepared statistical plots (`matplotlib` PNGs) when provided via `image:`.
   - Default to native PowerPoint OOXML `chart:` blocks for simple bar/column/line comparisons so lecturers can edit numbers directly in PowerPoint.
5. **Locked Brand Master & Exclusion Zones:**
   - Institutional logos, backgrounds, and cropped corner motifs live on locked Slide Master layouts (`Lecture Cover`, `Lecture Content`, `Lecture Dark`).
   - Foreground content must never intersect declared Brand Pack `exclusion_zones` or sibling foreground bounding boxes (`LECT003`, `LECT004`).
6. **Consulting Rules Explicitly Disabled Under This Contract:**
   - `LINT002_ACTION_TITLE` (short provocative titles like `"Why Order Matters"` are encouraged)
   - `LINT008_TAKEAWAY_DISCIPLINE` (takeaway bars are opt-in, not required)
   - `LINT003_BULLET_LENGTH` / max-2-bullet card cap (5-step CRISP-DM objectives and 14-line code labs are valid)
   - `LINT009_EMPIRICAL_KPI` (classroom illustrative examples and synthetic datasets are valid)
