# Lecture Bench — Version Log (`VERSION_LOG.md`)

> Strictly maintained for semver tracking of portable ZIP distributions (`lecture_bench_portable_v<X.Y>_<TIMESTAMP>.zip`).

## v1.0.0 — 2026-12-01 (Official Production Release — Full Capstone Parity)
- **Complete Capstone Template Parity (33 Archetype Keys + 30 Pure-Vector Icons):** Added `photo_grid` (alias `team_grid`, Capstone `S13` 2–4 column cropped photo + name/role grid with graceful auto-initial placeholders), `title_only` (`S04` bottom-left hex title canvas), and `blank` (`S10` open branded canvas), plus expanded `vector_geom.py` from 12 to **30 zero-dependency pure-vector monochrome icons** (`S21` Resource Page parity).
- **Verified Brand-Pack Resolution & Master Lock:** `compiler.py` resolves `brand:` and `brand_pack:` cleanly; all 10 pure-vector clipped master layouts apply with zero raster hex bloat (`master.pptx` = `226.8 KB`).
- **Standalone Portable Distribution (`lecture_bench_portable_v1.0_<TIMESTAMP>.zip`):** Ships `compile.py`, `ingest.py`, `brand/`, `engine/`, `my_lectures/sample_lecture.yaml` (8-slide showcase including `photo_grid`, `chart_and_note`, `code_and_note`, `section_divider`, `dark_wrapup`, and `navy_closing`), `README.md`, and `VERSION_LOG.md` with zero `src.core`/`src.cli` imports.

## v0.3.0 — 2026-12-01 (CLI Integration, PPTX Draft Ingestor & Polished Structured Baseline)
- **Unified Bench CLI (`src/cli/lecture.py`):** Mounted `uv run bench lecture compile | validate | ingest-pptx | export-zip` while keeping `src/ppt_engine/lecture/` 100% free of `src.cli`/`src.core` imports.
- **Heuristic PPTX-to-YAML Ingestor (`ingestor.py` + `ingest.py` in portable ZIP):** Extracts titles, bullets, native tables, speaker notes, and deduplicated plot/diagram PNGs from messy existing `.pptx` decks into editable structured Lecture Bench YAML specs.
- **Layout & Typography Bug Fixes:** Fixed double-buffered title wrap estimation in `typography.py` (eliminating awkward gaps under single-line Aptos titles) and vertically centered Slide 1 `cover_callout_text` against its dynamically sized Cobalt bar.
- **Approved Classroom Default:** Locked `AGENTS.md` and portable ZIP drafting prompts to structured card/table/code archetypes + Capstone Cobalt `section_divider` chapter breaks + `navy_closing` (retiring bare borderless open-editorial defaults).

## v0.2.0 — 2026-12-01 (Open-Editorial Capstone Parity & Pure-Vector 10-Layout Master)
- **Canvas-Clipped Native Vector Geometry (`vector_geom.py`):** Replaced raster hex PNGs and off-canvas shapes with Sutherland-Hodgman canvas-clipped DrawingML `<a:custGeom>` polygons strictly bounded to `[0, 13.333"] x [0, 7.5"]`, eliminating raster hex bloat and keeping edges razor-sharp at 4K.
- **10-Layout Locked Slide Master (`master.pptx`):** Expanded from 3 to 10 studio layouts covering all Week 13 Capstone chrome states (`Lecture Cover`, `Lecture Content Hex-Top Banner`, `Lecture Content Open Banner`, `Lecture Content Hex-BL Footer`, `Lecture Content Minimal Footer`, `Lecture Content Hex-Top Footer`, `Lecture Cobalt Split`, `Lecture Cobalt Statement`, `Lecture Navy Dark`, `Lecture Navy Closing`) with configurable `footer_banner_text` and `cover_wedge_text` in `brand.yaml`.
- **10 New Open-Editorial Archetypes (Zero Consulting Boxes):** `editorial_bullets`, `editorial_columns` (2/3-col with `#6F8FE1` periwinkle rules), `hex_quadrant`, `hex_stack`, `icon_pillars`, `icon_stack` (with 12 zero-dependency pure-vector monochrome classroom icons), `kpi_stack`, `cobalt_split` (with edge-to-edge OOXML `object-fit: cover` crop), `navy_stack`, and `navy_closing`.
- **Pure-White Canvas & Adaptive 2-Line Titles:** Switched `blue_lecture.yaml` to pure `#FFFFFF` canvas + Aptos all the way (`>= 12.0 pt` floor) and added pre-render title height estimation in `chrome.py`, clearing all 4 `LECT005` warnings on the 29-slide Week 12 deck (`0 errors, 0 warnings`).

## v0.1.0 — 2026-12-01 (Initial Modular Baseline & Portable ZIP)
- **Brand Pack + Locked Slide Master (`brand.py`):** 3-layout `master.pptx` (`Lecture Cover`, `Lecture Content`, `Lecture Dark`), canvas-cropped edge motifs, verified `on_light`/`on_dark` logo pairs, dynamic `logo_strip_end_x` tracker alignment, relative asset paths, and declared `exclusion_zones`.
- **Decoupled `CanvasSlot` Chrome (`chrome.py`):** Master-aware slide creation, automatic `0.78"` vertical reclamation when takeaway bar is omitted, and native PowerPoint `notes:` speaker notes.
- **Rich Typography & Syntax Highlighting (`typography.py`):** Reused `text_formatting.py` (`**bold**`, `` `code` ``, auto `Term: definition`), paired `font_family_mono` for code/formulas, stdlib `tokenize` Python syntax highlighting (zero `pygments` dependency), and `15%` cross-renderer text height estimator.
- **Native OOXML Tables & Hybrid Charts (`ooxml_helpers.py`):** Strips PowerPoint's default `tableStyleId` with crisp `0.75 pt` hairlines + auto-sized rows; hybrid PNG pass-through OR editable native `python-pptx` OOXML charts (`column`, `bar`, `line`).
- **19 Lecture Archetypes (`archetypes.py`):** 100% parity on the 14 golden Week 12 baseline archetypes plus 5 Week 13 open-editorial/pacing archetypes (`section_divider`, `open_concept`, `open_statement`, `chart_full`, `chart_and_note`).
- **Deterministic Preflight Validator (`validator.py`):** Pure-Python 2D pairwise bounding-box collision detection, Brand Pack `exclusion_zones` check, `>= 12.0 pt` projector floor, and text overflow estimation.
- **Portable ZIP Exporter (`exporter.py`):** 1-command 4-zone distribution (`my_lectures/`, `my_output/`, `brand/`, `engine/`, `compile.py`, `README.md`, `VERSION_LOG.md`) with zero `src.core`/`src.cli` leakage.
