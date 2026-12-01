# AGENT HANDOVER & ACTIVE STATE POINTER

> **Repository:** `enterprise-bench` | **Branch:** `main`  
> **Mission:** Universal multi-engine enterprise automation workbench (DOCX, PPTX, XLSX, Draw.io, Lecture Bench).  
> **Architecture Ledger:** [`docs/CHANGELOG.md`](docs/CHANGELOG.md) | **Index:** [`docs/INDEX.md`](docs/INDEX.md) | **Feature Backlog:** [`FEATURE_BACKLOG.md`](FEATURE_BACKLOG.md)  
> **Operating Guardrails:** [`AGENTS.md`](AGENTS.md) (Strict ZERO INTERMEDIATE UNIT TESTING) | **Lecture Bench Rules:** [`src/ppt_engine/lecture/AGENTS.md`](src/ppt_engine/lecture/AGENTS.md)  
> **Retention Rule:** Retain strictly the **latest 10 active / legacy handovers** at all times ($\le 80$ lines). Rotate older briefings into [`docs/handovers/handover_archive/`](docs/handovers/handover_archive/README.md).

---

## 1. Active Platform Status & Recent Milestones

Progress: `[██████████] 100%` (Tier 34, `diagram_v2` `corner_radius`, and Lecture Bench v1.0.0 committed on `main`)
- **Latest Landed Work (`main`):**
  - **Lecture Bench v1.0.0 (`99e4a3f`):** Decoupled classroom slide engine (`src/ppt_engine/lecture/`), `uv run bench lecture` CLI (`compile`, `validate`, `ingest-pptx`, `export-zip`), `blue_lecture.yaml` theme, and `lecture_editorial.md` contract.
  - **`diagram_v2` `corner_radius` (`d0ee45c`):** Optional per-node `corner_radius` parity across PPTX, SVG, and Draw.io compilers.
  - **Tier 34 & Prior Foundations (`6fc0b87`, `1b313de`, `8b64d1f`):** Atomic desktop hot-reload (`--target --slide --pop`), 2D constraint auto-layout (`bench diagram v2 layout`), Mermaid-to-YAML ingest (`bench diagram v2 ingest`), remote OCC/CAS & sidecar lock guard (`bench stage`), WCAG AA + multi-res visual QA, and macOS PowerPoint AppleScript dismissal.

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

1. **Lecture Bench Validation & Export:** Export standalone portable bundle via `uv run bench lecture export-zip` when distributing outside `enterprise-bench`.
2. **Downstream Mirror (`AIML-DAI`):** Push sanitized mirror when ready per [`docs/backlog/pii_clearing_backlog.md`](docs/backlog/pii_clearing_backlog.md).
