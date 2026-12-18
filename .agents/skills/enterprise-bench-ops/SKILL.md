---
name: enterprise-bench-ops
description: >-
  Operational CLI runbook for generating, stamping, and assembling enterprise consulting deliverables, decks, contracts, and spreadsheets using the unified CLI (`uv run bench ...`). Use when tasked with producing client artifacts, running CLI generator commands, validating stage-gate compliance, or filling document payloads; when authoring or revising slide copy, narrative framing, or deck layouts, pair with an active presentation/slidecraft skill if available.
---

# Enterprise Workbench: Operational Runbook (`enterprise-bench-ops`)

> **Role:** Deliverable Producer / Engagement PMO / Solutions Consultant — assemble, stamp, and validate client deliverables via `uv run bench ...` without modifying engine code (`src/`).
> **Slidecraft Pairing:** When authoring or revising slide copy, narrative framing, or layout density, pair with an active presentation skill (e.g., `presentation-maker`).

---

## 1. Operational Pipeline (4 Steps)

1. **Verify Stage-Gate:** Confirm the deliverable is authorized for the current engagement stage in [`LIFECYCLE.md`](../../../LIFECYCLE.md) (never draft TSD or SIT/UAT scripts before PKS sign-off).
2. **Resolve Source / Blueprint:** Pick a clean master template (`uv run bench doc list-templates` / [`CATALOG.md`](../../../CATALOG.md)) or author a declarative `.yaml` blueprint (`specs/`).
3. **Compile / Stamp Headlessly:** Generate into `output/` or `project_outputs/<project_name>/` via `uv run bench ...` (never overwrite `clean_workspace/`, never launch desktop apps unless explicitly requested).
4. **Run Headless QA Gate:** Verify deliverables with `uv run bench doc lint --file <out.docx> --strict`, `uv run bench ppt lint`, or `uv run bench diagram v2 visual-qa` (never run `pytest` during active delivery work).

---

## 2. Method Against the Target & Human Oddity Gate

Before finalizing any client-facing `.docx`, `.pptx`, or `.xlsx`, check the rendered output through a cold stakeholder's eyes:
- **No Unverifiable Asset Leaks:** Reference embedded screenshots and diagrams by visible caption ID (`SS-01`, `Figure 1`, `Lampiran A`) — **never** print raw local filenames (`*_cropped.png`, `evidence/*.jpg`) in prose, captions, or table cells. Keep file paths strictly inside YAML `path:` / `src:` bindings, and enforce with `uv run bench doc lint --file <out.docx> --strict`.
- **No Authoring-Trace Echoes:** Strip internal scratch paths, tool logs, and unrendered `{{tags}}`; lead with the stakeholder decision, verification path, or sign-off criteria.
- **No Synthetic Hero KPIs:** Reserve hero callout numbers for audited telemetry; use semantic status labels (`Locked`, `Pass`) for policies.

---

## 3. Core Command Quick-Start

```bash
# Declarative YAML-first Word blueprints (BAST, NDA, Unit Test/UAT, Technical Spec)
uv run bench doc compile-yaml specs/templates/unit_test_uat_template.yaml -o output/UAT.docx --theme metrodata
uv run bench doc extract-yaml output/existing.docx -o specs/existing.yaml [--doc-type test_plan]
uv run bench doc lint --file output/UAT.docx --strict

# Deterministic template stamping, sanitization & spreadsheets
uv run bench doc stamp --template <Template.docx> --data data/payload.json --output output/Deliverable.docx
uv run bench doc sanitize --input raw_source_files/sample.docx --output clean_workspace/sanitized.docx
uv run bench xlsx calculate --template <Template.xlsx> --data data/input.json --output output/Calculated.xlsx

# Presentations, Diagrams & Scoped Storyboard QA (<= 8 panels)
uv run bench ppt generate --theme brickred --title "<Title>" --output output/Deck.pptx
uv run bench diagram v2 compile specs/my_slide.yaml --target output/Deck.pptx --slide 3
uv run bench ppt storyboard output/after.pptx --before output/before.pptx --slides 2,6,7 -o scratch/compare.png
```

---

## 4. Reference Spokes (Load Only What You Need)

| Spoke | Load When... |
| :--- | :--- |
| [`references/stage_gate_and_cli_recipes.md`](references/stage_gate_and_cli_recipes.md) | Checking the Stage 0–6 compliance matrix, per-stage CLI recipes, Draw.io / Diagram V2 / `bench stage` remote drift commands, or portable bundle export commands. |
| [`references/docx_sanitization_and_yaml_blueprints.md`](references/docx_sanitization_and_yaml_blueprints.md) | Running `compile-yaml` / `extract-yaml`, onboarding raw client `.docx` files (`sanitize` / `purge`), or applying the post-PII OpenXML cleansing protocol. |
| [`references/pptx_live_coediting_sync.md`](references/pptx_live_coediting_sync.md) | Reconciling manual PowerPoint edits back into YAML during live rehearsal (standby freeze, slide-order check, and whitespace-preserving `repr()` diff script). |
