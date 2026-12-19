# AGENT HANDOVER & ACTIVE STATE POINTER

> **Repository:** `enterprise-bench` | **Branch:** `main`  
> **Mission:** Universal multi-engine enterprise automation workbench (DOCX, PPTX, XLSX, Draw.io, Lecture Bench).  
> **Architecture Ledger:** [`docs/CHANGELOG.md`](docs/CHANGELOG.md) | **Index:** [`docs/INDEX.md`](docs/INDEX.md) | **Feature Backlog:** [`FEATURE_BACKLOG.md`](FEATURE_BACKLOG.md)  
> **Operating Guardrails:** [`AGENTS.md`](AGENTS.md) (Strict ZERO INTERMEDIATE UNIT TESTING) | **Lecture Bench Rules:** [`src/ppt_engine/lecture/AGENTS.md`](src/ppt_engine/lecture/AGENTS.md)  
> **Retention Rule:** Retain strictly the **latest 10 active / legacy handovers** at all times ($\le 80$ lines). Rotate older briefings into [`docs/handovers/handover_archive/`](docs/handovers/handover_archive/README.md).

---

## 1. Active Platform Status & Recent Milestones

Progress: `[██████████] 100%` (Remote-VM ready `5e5e8f7` on `main`; Pillars C–F, Lecture Bench editorial redesign, YAML↔DOCX engines, and lifecycle updates all landed)
- **Recent Landed Milestones (`main`):**
  - **Remote-VM Readiness (`5e5e8f7` / `91acf8e`):** Remote-VM boot config and headless Linux preview fallback.
  - **Declarative DOCX Engine (`f71406c`, `e72558f`):** YAML-to-DOCX compiler with starter blueprints plus reverse DOCX-to-YAML decompiler (`bench doc extract-yaml`).
  - **Lifecycle & Lecture Bench Editorial Redesign (`3dec26e`, `7c12e74`):** Registered Enterprise Data Platform Pack, Stage 0 NDA gate, and 4-tranche BAST matrix; switched Lecture Bench default to open editorial style with AI-tell guardrails.
  - **Pillars C–F (`c09a9fe`):**
    - **Pillar C — PPTX Accessibility & Visual QA (`src/ppt_engine/accessibility_qa.py`, `bench ppt a11y`):** Reading-order, alt-text audit + `--auto-alt-text`, dual WCAG 2.1 + APCA SAPC-4G contrast checks, and 2×2 Machado (2009) CVD simulator (`--cvd-preview`).
    - **Pillar D — Lecture Bench Native OMML Math (`src/ppt_engine/lecture/omml_math.py`):** Zero-dependency LaTeX → `<m:oMath>` builder wired into `formula_and_cards` and `table_and_formula` via `formula_latex:`.
    - **Pillar E — XLSX Formula Audit & Word Redlines (`src/xlsx_engine/formula_auditor.py`, `src/docx_engine/redline_generator.py`):** `bench xlsx audit` (headless LibreOffice recalc + formula/override sweep) and `bench doc redline` (native Word `<w:ins>`/`<w:del>` Track Changes).
    - **Pillar F — Deep OOXML Forensic PII Scrubber (`src/core/pii/ooxml_forensics.py`, `bench pii forensic` / `scrub`):** Recursive ZIP scanner & atomic CRC-32-verified scrubber across `docProps`, nested embeddings, hidden sheets, pivot caches, EXIF/PNG text, comments/revisions, and `.rels` paths.
  - **Diagram Engine V3 + V2 Native Connectors + Storyboard (`0286b6f`):** ELK-style edge routing, 60-30-10 / C4 / Okabe-Ito `--colorblind-safe`, footer-safe legends, full-bleed `scrim` spotlight, V2 `<p:cxnSp>` magnetic glue backport, and scoped `bench ppt storyboard` (`131 passed`).
  - **29-File Stability Hardening (`7b7e2de`) & Lecture Bench v1.0.0 (`99e4a3f`):** Cross-engine edge-case resilience, classroom engine (`bench lecture`), and Tier 34 foundations (`d0ee45c`, `6fc0b87`).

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

1. **Downstream Mirror (`AIML-DAI`):** Push sanitized mirror when ready per [`docs/backlog/PII_CLEARING_BACKLOG.md`](docs/backlog/PII_CLEARING_BACKLOG.md).
