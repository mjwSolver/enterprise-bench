# AGENTS.md — Enterprise Workbench (`enterprise-bench`)

> **Project Neutrality Invariant:** `enterprise-bench` must remain strictly project-neutral. Client/institution schemas and domain names belong in input specs or git-ignored `clean_workspace/projects/`, never in `src/` or this file. See [`CONTEXT.md`](CONTEXT.md) for folder boundaries.

## Critical Directives
1. **Zero Intermediate Unit Testing:** NEVER run `pytest` / `uv run pytest` during active dev, refactoring, or bug fixing; run only when explicitly asked by the user or before an authorized `git push`. Verify via headless CLI dry-runs/audits instead.
2. **Headless-First Verification:** All checks must be headless (`uv run bench ...`). NEVER launch desktop apps (`open -a`, `osascript`) unless explicitly told `"pop it"`, `"show me"`, `"open on desktop"`, or `"open in finder"`.
3. **Line-Targeted Reading:** Never load files >100 lines whole; use `StartLine`/`EndLine` and resolve paths via [`docs/INDEX.md`](docs/INDEX.md).
4. **Environment & Paths:** Run commands via `uv run bench ...`. Use relative paths inside repo files/specs; use `file:///abs/path` links in chat.
5. **Declarative YAML-First:** Never write or patch monolithic imperative layout scripts. Specs live in YAML (`specs/`) and compile via decoupled runners ([ADR](docs/decisions/ADR_DECLARATIVE_YAML_VS_IMPERATIVE_PYTHON.md)).
6. **Version-Stamped Archives:** Stamp semver in export archive filenames and root folders per [`diagram_engine_v2_export_sop.md`](docs/specs/diagram_engine_v2_export_sop.md).
7. **Empirical Metric Integrity:** Never invent synthetic KPI percentages (`100%`, `0%`) as hero callouts; reserve `32–36 pt` hero stats for audited telemetry and use semantic status labels (`Locked`, `Zero-PII`) for policies.

## 3-Lane Request Routing Triad ([ADR](docs/decisions/ADR_OFFICECLI_EVALUATION_AND_NATIVE_ROUTING.md))
- **Lane 1 (Inspection & Audit):** Read-only checks (`bench ppt view`, `bench doc view`, `bench diagram v2 audit <spec.yaml> --strict`, `bench ppt lint`, `bench stage preflight`).
- **Lane 2 (In-Situ Micro-Patch):** Localized text/image edits without changing layout geometry (`bench ppt patch`, `bench ppt replace-image`, `gdrive mutate update`). Dismiss open target presentation window before saving.
- **Lane 3 (Greenfield Architecture):** Author declarative YAML in `specs/` and run `bench diagram v2 audit` *before* `compile`. Modifying `src/ppt_engine/` during slide authoring is forbidden (Engine Code Lock).

## Presentation & Diagram Rules
- **Base Floor & Visual Invariants:** Consulting slides/diagrams MUST follow [`presentation_base_floor.md`](docs/specs/presentation_base_floor.md), [`DIAGRAM_INSTRUCTIONS.md`](docs/specs/DIAGRAM_INSTRUCTIONS.md), and [`VISUALIZATION_CATALOG.md`](docs/specs/VISUALIZATION_CATALOG.md) (Sketch/Image structural graph gate, Single-Slide Ceiling, `>= 8.0 pt` global floor, zero emojis, flat cards, zero drop shadows).
- **Classroom Decoupling:** For Lecture Bench decks (`src/ppt_engine/lecture/`), [`src/ppt_engine/lecture/AGENTS.md`](src/ppt_engine/lecture/AGENTS.md) (`>= 12.0 pt` projector floor) supersedes consulting defaults.
- **Proactive Deliverable Link:** After compiling/modifying a slide or diagram, append a clickable link to the deliverable and `open <path>`.
- **Scoped Storyboard Previews (No Abuse):** For small-scale visual iterations or before/after comparisons ($\le 8$ slides, e.g. diagram tweaks or targeted slide edits), emit a headless contact-sheet PNG (`uv run bench ppt storyboard <deck.pptx> [--before <base.pptx>] --slides <slice>` or `bench diagram v3` storyboard) so the user can review visually without opening PowerPoint. NEVER blast storyboards on full large decks ($> 8$ slides without `--slides`), trivial text-only patches, or automated lint loops.

## Docs, Subagents & Skills
- **Hub-and-Spoke State:** [`HANDOVER.md`](HANDOVER.md) and [`FEATURE_BACKLOG.md`](FEATURE_BACKLOG.md) stay $\le 80$ lines; `CONTEXT.md` $\le 30$ lines; `docs/INDEX.md` $\le 40$ lines.
- **Subagent 3-Line Handover:** Append completion contract to `invoke_subagent`; subagents return ONLY `Status`, `Deliverable Link`, and `Core Change`.
- **Skills:** [`enterprise-bench-ops`](skills/enterprise-bench-ops/SKILL.md) (CLI/templates), [`enterprise-bench-dev`](skills/enterprise-bench-dev/SKILL.md) (engines), [`local-app-preview`](skills/local-app-preview/SKILL.md) (on-demand desktop preview).
