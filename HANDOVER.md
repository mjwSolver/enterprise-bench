# AGENT HANDOVER & ACTIVE STATE POINTER

> **Repository:** `enterprise-bench` | **Branch:** `main`  
> **Mission:** Universal multi-engine enterprise automation workbench (DOCX, PPTX, XLSX, Draw.io, Lecture Bench).  
> **Architecture Ledger:** [`docs/CHANGELOG.md`](docs/CHANGELOG.md) | **Index:** [`docs/INDEX.md`](docs/INDEX.md) | **Feature Backlog:** [`FEATURE_BACKLOG.md`](FEATURE_BACKLOG.md)  
> **Operating Guardrails:** [`AGENTS.md`](AGENTS.md) (Strict ZERO INTERMEDIATE UNIT TESTING) | **Lecture Bench Rules:** [`src/ppt_engine/lecture/AGENTS.md`](src/ppt_engine/lecture/AGENTS.md)  
> **Retention Rule:** Retain strictly the **latest 10 active / legacy handovers** at all times ($\le 80$ lines). Rotate older briefings into [`docs/handovers/handover_archive/`](docs/handovers/handover_archive/README.md).

---

## 1. Active Platform Status & Recent Milestones

Progress: `[██████████] 100%` (Stability hardening `7b7e2de` on `main`; Diagram V3 + V2 native glued connectors + `bench ppt storyboard` staged on `exp/diagram-v3-sandbox`)
- **Latest Work (`exp/diagram-v3-sandbox`, ready to merge into `main`):**
  - **Diagram Engine V3 (`src/ppt_engine/diagram_v3/`, `bench diagram v3`):** ELK-inspired orthogonal trunk merging & obstacle bypass, disciplined 60-30-10 / C4 / Okabe-Ito `--colorblind-safe` color grammars + 3 executive themes (`mckinsey_navy`, `bcg_forest`, `okabe_cud`), footer-safe collision-aware legends, full-bleed Black-out Spotlight (`focus_style: scrim`) vs. Grey-out (`dim`), opt-in OOXML Morph (`default_transition: none`), and Draft-2020-12 JSON Schema export.
  - **V2 Native Editable Connectors Backport (`src/ppt_engine/diagram_v2/connector_builder.py`):** Replaced frozen freeform arrows in `diagram_v2` with 100% native `<p:cxnSp>` connectors featuring Office-verified shape-aware magnetic glue (`rect` & `CAN` cylinders) and draggable `adj1` bend handles; fixed cylinder-lid, kicker-pill, dark-canvas, and container-font hardcodes.
  - **Scoped Visual Storyboard CLI (`src/ppt_engine/storyboard.py`, `bench ppt storyboard`):** Small-scale ($\le 8$ panels) headless before/after PNG contact sheets for rapid visual review without popping PowerPoint.
- **Prior Landed Work (`main`):**
  - **29-File Stability Hardening (`7b7e2de`):** Cross-engine edge-case resilience, ZIP/save integrity, and audit fixes (`123 passed`).
  - **Lecture Bench v1.0.0 (`99e4a3f`):** Decoupled classroom slide engine (`src/ppt_engine/lecture/`), `uv run bench lecture` CLI (`compile`, `validate`, `ingest-pptx`, `export-zip`), `blue_lecture.yaml` theme, and `lecture_editorial.md` contract.
  - **`diagram_v2` `corner_radius` (`d0ee45c`) & Tier 34 Foundations (`6fc0b87`, `1b313de`, `8b64d1f`):** Per-node `corner_radius`, atomic desktop hot-reload (`--target --slide --pop`), 2D constraint auto-layout, Mermaid ingest, remote OCC/CAS lock guard, and WCAG AA QA.

---

## 2. Key Architecture Pointers (`docs/specs/`)

- [**Lecture Bench Subsystem**](src/ppt_engine/lecture/AGENTS.md) & [**Editorial Contract**](docs/specs/contracts/lecture_editorial.md): `>= 12 pt` projector floor, locked 10-layout master, native OOXML charts/tables, and portable ZIP export.
- [**In-Flight Verification & Corridor Geometry**](docs/specs/in_flight_verification_and_corridor_geometry.md): Minimum connector corridor span invariant, Postel's Law constructor aliasing, PKZip central directory validation.
- [**PPTX File Watcher & Geometric Sync**](docs/specs/pptx_file_watcher_and_geometric_reconciliation.md): Real-time file watching, debounce window, lock file filtering & reverse geometric sync.
- [**PPTX Decompiler & YAML Reconciliation**](docs/specs/pptx_decompiler_and_yaml_reconciliation_engine.md): Bidirectional AST diffing, shape taxonomies & 4-way regeneration.
- [**Adaptive Documentation Scout**](docs/specs/adaptive_documentation_scout_protocol.md): Subagent protocol, dynamic topology scouting & 5-stage closeout gate.
- [**PowerPoint Slide Geometry**](docs/specs/powerpoint_slide_geometry.md) & [**Visualization Catalog**](docs/specs/VISUALIZATION_CATALOG.md): Deterministic container geometry, sharp top stripes, and DrawingML visual patterns.
- [**Localization & Bilingual Subsystem**](docs/specs/localization_and_bilingual_subsystem.md): Dual EN/ID catalogs, hybrid phrase translation & localized decks.

---

## 3. Recent Transition Briefings (`docs/handovers/`)

- [`2026-11-24_tier34_backlog_sweep_and_hardening.md`](docs/handovers/2026-11-24_tier34_backlog_sweep_and_hardening.md): Tier 34 backlog sweep (`--target --pop` hot-reload, 2D auto-layout, Mermaid ingest, remote OCC/CAS, WCAG AA QA).
- [`2026-11-06_consulting_deck_visual_density_and_echo_elimination.md`](docs/handovers/2026-11-06_consulting_deck_visual_density_and_echo_elimination.md): Milestone 42 / Tier 33 (Decoupled metric pill geometry, `SHAPE_COLLISION`, takeaway bar, anti-echo invariants).
- [`2026-10-31_ascii_wireframing_and_typographic_density_guardrails.md`](docs/handovers/2026-10-31_ascii_wireframing_and_typographic_density_guardrails.md): Release 6 / v2.3 (ASCII wireframe preamble, Check #16 node density, 11pt floor, headless rasterization).
- [`2026-10-26_declarative_guardrails_and_inspection_engine.md`](docs/handovers/2026-10-26_declarative_guardrails_and_inspection_engine.md): Release 5 / v2.2 (Directive 5 YAML-first architecture, L1 view / L2 patch CLI, 3-Lane Routing Triad).
- [`2026-10-24_desktop_preview_lifecycle_and_diagram_v2_resilience.md`](docs/handovers/2026-10-24_desktop_preview_lifecycle_and_diagram_v2_resilience.md): Release 4 / v2.1 (PowerPoint preview dismissal, multi-line container label headroom, peer collision checks).
- *Full historical handover catalog (25 archived briefs):* [`docs/handovers/handover_archive/README.md`](docs/handovers/handover_archive/README.md).

---

## 4. Immediate Next Backlog

1. **Pillar C — PPTX Accessibility & Visual QA:** Reading-order + alt-text (`cNvPr/@descr`) linter, APCA contrast + Machado CVD simulator, and clearing Pillow 14 `getdata()` deprecation warnings in `visual_verifier.py`.
2. **Pillar F — Deep OOXML Forensic PII Scrubber:** Scan & strip hidden leaks inside Office zips (`ppt/embeddings/*.xlsx`, hidden sheets/pivot caches, image EXIF, `docProps/custom.xml`).
3. **Downstream Mirror (`AIML-DAI`):** Push sanitized mirror when ready per [`docs/backlog/pii_clearing_backlog.md`](docs/backlog/pii_clearing_backlog.md).
