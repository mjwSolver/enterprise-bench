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
4. **Editorial Lecture Rhythm (`open` Default + `wireframe` Toggle):**
   - **Default to `style: open`:** Content archetypes default to open editorial layouts (generous `0.80"` negative-space gutters on 2-column layouts without vertical dividers, centered content-aware vertical rules on `three_cards`, borderless tonal KPI tiles, zero top/left accent stripes, and zero header tracker eyebrows) on `Lecture Content Hex-Top Banner` (`content_hex_top`) or `Lecture Content Open Banner`. Pass `style: wireframe` at deck or slide level when boxed cards are desired.
   - **Team & Open-Canvas Archetypes:** Use `photo_grid` (alias `team_grid`) for 2–4 column team/instructor profiles, and `title_only` or `blank` when an open branded canvas is needed for live whiteboard/diagram slides. 30 pure-vector monochrome icons are available in `vector_geom.AVAILABLE_ICONS`.
   - **Module Pacing:** Break long sections every 5–7 slides with full-bleed Cobalt `#1B4EC4` `section_divider` (or `cobalt_split`) breathers, and close decks with `navy_closing` (`#183883`).
   - **Takeaway Bars Off by Default:** `show_takeaway: false` by default so bottom takeaway strips do not clutter lecture slides; vertical space is reclaimed automatically by `CanvasSlot`.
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
- `LECT006_AI_TELL_GUARDRAIL` (warns on em-dashes `\u2014`, `*_stripe` accent shapes, and `chrome_tracker` eyebrows)
- `LECT007_DARK_LOGO_CONTRAST` (warns when any `brand.logos_dark` asset is MD5-identical to `brand.logos_light`)

Zero `ERROR` issues are permitted before exporting a portable ZIP (`lecture_bench_portable_v<X.Y>_<TIMESTAMP>.zip`).
