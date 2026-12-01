# AGENTS.md — Lecture Bench (`src/ppt_engine/lecture/`)

> [!IMPORTANT]
> **Decoupled Classroom Engine:** This subsystem is deliberately decoupled from consulting deck defaults (`ConsultingDeckBuilder`, `10.5 pt` read-ahead density, mandatory action titles/takeaways). When authoring or modifying lecture slides or lecture archetypes, **these rules win over consulting-oriented slide rules**.

---

## 1. Non-Negotiable Architecture & Export Boundaries

1. **Zero `src.core` / `src.cli` Leakage:** Files inside `src/ppt_engine/lecture/` may ONLY import from Python stdlib, pure-Python dependencies (`python-pptx`, `pyyaml`, `pillow`), and a tight slice of `src/ppt_engine/` (`theme_engine`, `text_formatting`, `icon_engine`, `image_engine`, `diagram_v2`). Never import `src.core.*` or `src.cli.*`—this guarantees 1-command portable ZIP export (`exporter.py`).
2. **Project & Institution Neutrality:** Never hardcode university names, course codes, lecturer names, or logo paths inside `src/ppt_engine/lecture/`. All institutional identity lives in an external **Brand Pack** (`brand.yaml` + locked `master.pptx` + `assets/`) injected at compile or ZIP-export time.
3. **Locked Slide Master First:** Prefer `BrandPack.master_pptx` (10 locked pure-vector clipped layouts: `Lecture Cover`, `Lecture Content Open Banner`, `Lecture Content Hex-Top Banner`, `Lecture Cobalt Statement`, `Lecture Cobalt Split`, `Lecture Navy Dark`, `Lecture Navy Closing`, etc.) so background fills, institutional logos, clipped vector hex motifs, and Cobalt trapezoid banners live on the Slide Master rather than ~230 loose foreground shapes.
4. **CanvasSlot Decoupling:** Every content archetype receives a single `CanvasSlot(x, y, w, h)` from `apply_content_chrome()`. Never hardcode `top`/`bottom` takeaway reclamation math inside individual archetype renderers.

---

## 2. Classroom Visual & Typographic Invariants (`lecture_editorial`)

1. **Projector Font Floor (`>= 12.0 pt`):** Every rendered text run—including table cells, captions, footnotes, page numbers, and chart axis ticks—MUST be `>= 12.0 pt`. Never drop to consulting `8–10 pt` footnotes.
2. **Paired Monospace Token (`font_family_mono`):** All Python/SQL code blocks, terminal outputs, and Excel formulas MUST render in `theme.ppt_font_family_mono` (e.g., `Consolas` / `Courier New` / `Aptos Mono`), never proportional body fonts. Python code blocks use stdlib `tokenize` syntax highlighting (zero external `pygments` dependency).
3. **Hybrid Chart Routing:**
   - **Prepared statistical/lab plots** (ACF/PACF, seasonal decomposition, custom `matplotlib` figures): pass through via `image:` with aspect-ratio-safe framing.
   - **Simple series & classroom comparisons** (bar, column, line comparisons): default to native `python-pptx` OOXML `chart:` blocks so lecturers can edit values directly in PowerPoint with zero `matplotlib` dependency in the portable ZIP.
4. **Structured Lecture Rhythm (Cards + Cobalt Breathers):**
   - **Default to structured archetypes:** Use `three_cards`, `two_cards`, `numbered_rows`, `kpi_and_two_cards`, `two_tables`, `table_and_formula`, `formula_and_cards`, `code_and_note`, `plot_and_table`, and `dark_wrapup` on the locked `Lecture Content Open Banner` master.
   - **Team & Open-Canvas Archetypes:** Use `photo_grid` (alias `team_grid`) for 2–4 column team/instructor profiles, and `title_only` or `blank` when an open branded canvas is needed for live whiteboard/diagram slides. 30 pure-vector monochrome icons are available in `vector_geom.AVAILABLE_ICONS`.
   - **Avoid bare borderless layouts as default:** Do NOT default to borderless `editorial_*`, `icon_*`, or `open_concept` slides on dense technical lectures—they strip card containment and read as washed-out white space unless explicitly requested.
   - **Module Pacing:** Break long sections every 5–7 slides with full-bleed Cobalt `#1B4EC4` `section_divider` (or `cobalt_split`) breathers, and close decks with `navy_closing` (`#183883`).
   - **Optional Takeaway Bars:** Omit takeaway bars when not needed so vertical space is reclaimed automatically by `CanvasSlot`.
5. **Presenter Cues:** Preserve and author concise teaching prompts in each slide's `notes:` YAML field (written to native PowerPoint `notes_slide`).
6. **Native Editable Tables:** All lecture tables must use `build_clean_native_table()` (strips PowerPoint's default `tableStyleId`, enforces `0.75 pt` horizontal hairlines, auto-estimates row heights with `15%` cross-renderer drift buffer).

---

## 3. Preflight Verification Gate

Every compilation runs `validate_lecture_presentation()` in pure Python checking:
- `LECT001_PROJECTOR_FONT_FLOOR` (`>= 12.0 pt` everywhere)
- `LECT002_CANVAS_MARGIN` (within `13.333" × 7.5"`)
- `LECT003_EXCLUSION_ZONE` (zero overlap with Brand Pack decorative corners/motifs)
- `LECT004_TEXT_COLLISION` (zero pairwise 2D overlap between sibling foreground shapes)
- `LECT005_TEXT_OVERFLOW` (15% cross-renderer drift buffer warning)

Zero `ERROR` issues are permitted before exporting a portable ZIP (`lecture_bench_portable_v<X.Y>_<TIMESTAMP>.zip`).
