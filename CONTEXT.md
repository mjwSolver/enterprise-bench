# Workspace Context & Folder Boundaries

> **Master Docs Hub:** [`docs/INDEX.md`](docs/INDEX.md) | **Active State:** [`HANDOVER.md`](HANDOVER.md) | **Rules:** [`AGENTS.md`](AGENTS.md)

## Tracked Code, Specs & Assets
- `src/` & `tests/`: Core engines (`cli`, `core`, `docx_engine`, `ppt_engine`, `xlsx_engine`, `vision`).
- [`src/ppt_engine/lecture/`](src/ppt_engine/lecture/AGENTS.md): Decoupled Lecture Bench engine (`12 pt` projector floor, portable ZIP export; institution-neutral).
- `specs/`, `presets/`, `assets/`, `scripts/`, `vendor_packs/`: Declarative YAML specs, themes/locales, icons/logos, helper scripts, vendor catalogs.
- `docs/`: Documentation hub ([`INDEX.md`](docs/INDEX.md)) routing `docs/specs/`, `docs/decisions/`, `docs/backlog/`, and `docs/handovers/`.

## Git-Ignored Local Boundaries (Never Commit Binaries)
- `clean_workspace/projects/`: Local, project- or institution-specific workspaces (e.g., `lecture-slides`, sanitized client templates). Keep client/school assets here—not in `src/`.
- `raw_source_files` & `work_archive`: Unbacked-up local intake sources and legacy deliverable archives; never delete without explicit confirmation.
- `output`, `doc_output`, `project_outputs`, `TEMP`: Ephemeral runtime outputs and caches; keep legacy binaries protected outside `output`.
