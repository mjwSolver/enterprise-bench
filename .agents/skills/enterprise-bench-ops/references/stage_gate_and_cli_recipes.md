# Stage-Gate Compliance & CLI Recipes (`enterprise-bench-ops`)

> Back to [`SKILL.md`](../SKILL.md). Consult [`LIFECYCLE.md`](../../../../LIFECYCLE.md) and [`CATALOG.md`](../../../../CATALOG.md) for authoritative stage definitions and template discovery (`uv run bench doc list-templates`).

---

## 1. Stage-Gate Compliance Matrix

Before generating any deliverable, verify the engagement's current lifecycle stage authorizes it:

| Project Stage | Active Deliverables Allowed | Prohibited Deliverables (Out-of-Order) |
| :--- | :--- | :--- |
| **Stage 0: Presales & Sizing** | Pitch Decks, Sizing Calculators, Manday Matrices, POC Scopes, PKS Contracts | Project Charters, PMP, FSD, TSD, SIT/UAT, BAST |
| **Stage 1: Initiation & Kick-Off** | Kick-off Decks, Project Charter, Stakeholder Register, Baseline Schedules | FSD, TSD, Test Scenarios, BAST Certificates |
| **Stage 2: Assessment & Design** | PMP Master Blueprint, FSD Module Specs, Architecture Diagrams | TSD, SIT/UAT Test Scripts, Cutover Plans |
| **Gate 1 Milestone** | **BAST Milestone 1** (Formal Sign-Off on Architecture/FSD) | Cannot proceed to build without signed BAST M1 |
| **Stage 3: Sprints & Executing** | Weekly MoM, Weekly Progress Decks, RAID Registers, Change Logs | Final BAST Milestone 2 |
| **Stage 4: Verification (SIT/UAT)** | SIT Scenarios (Backend/Frontend), UAT Briefing, UAT Scenarios, Defect List | Final Closeout Checklist |
| **Stage 5: Cutover & Go-Live** | Deployment Rundown, Admin Guide, User Guide, **BAST Milestone 2** | Premature Closeout |
| **Stage 6: Project Closure** | Project Closing Presentation, Closeout Checklist, CR BAST | - |

> [!WARNING]
> Never generate technical specifications (TSD) or SIT/UAT scripts in Stage 0 or Stage 1. Enterprise governance prohibits drafting execution specs before commercial execution of the PKS agreement.

---

## 2. Template Discovery (Neutral Lookup)

Never hardcode client project paths in specs or scripts. Discover clean master templates dynamically from `clean_workspace/` via CLI:
```bash
# List all cataloged templates or filter by phase / keyword
uv run bench doc list-templates
uv run bench doc list-templates --phase 07 --query bast
```

---

## 3. Per-Stage CLI Operations Runbook

### Project Provisioning
```bash
uv run bench init-project "Project_Alpha" --client "Client Corp" --vendor "Consulting Partner"
```

### Stage 0: Presales & Sizing
```bash
uv run bench xlsx calculate --template Cloud_Sizing_Calculator_Template.xlsx --data data/sizing_input.json --output output/Cloud_Sizing_Calculated.xlsx
uv run bench xlsx calculate --template Timeline_and_Mandays_Estimate_Template.xlsx --data data/mandays_input.json --output output/Timeline_Mandays.xlsx
uv run bench doc stamp --template Perjanjian_Kerjasama_PKS_Template.docx --data data/pks_data.json --output output/PKS_Contract.docx
uv run bench ppt generate --theme brickred --title "Enterprise Architecture Strategy" --output output/Presales_Pitch.pptx
```

### Stage 1: Initiation & Kick-Off
```bash
uv run bench ppt generate --theme brickred --title "Engagement Kick-Off" --output output/Kickoff_Deck.pptx
uv run bench doc stamp --template 1.2_Project_Charter_Template.docx --data data/charter.json --output output/Project_Charter.docx
uv run bench xlsx calculate --template 1.3_Stakeholders_Register_Template.xlsx --data data/stakeholders.json --output output/Stakeholder_Register.xlsx
uv run bench xlsx calculate --template 1.4.1_Project_Timeline_Baseline_Template.xlsx --data data/schedule.json --output output/Timeline_Baseline.xlsx
```

### Stage 2: Assessment & Design
```bash
uv run bench doc stamp --template 2.1_Project_Management_Plan_Template.docx --data data/pmp.json --output output/PMP_Blueprint.docx
uv run bench doc stamp --template 2.3_Functional_Specification_Document_FSD_Template.docx --data data/fsd.json --output output/FSD_Specification.docx
uv run bench doc stamp --template BAST_Milestone_1_Template.docx --data data/bast_m1.json --output output/BAST_Milestone_1.docx
uv run bench doc lint --file output/BAST_Milestone_1.docx --strict
```

### Stage 3: Sprints & Executing
```bash
uv run bench doc stamp --template 4.1_MoM_Minutes_of_Meeting_Template.docx --data data/mom.json --output output/MoM_Week04.docx
uv run bench ppt generate --theme brickred --title "Sprint 4 Progress Review" --output output/Weekly_Status.pptx
uv run bench xlsx calculate --template 4.2_Weekly_Progress_Timeline_Update_Template.xlsx --data data/progress.json --output output/Weekly_Progress.xlsx
uv run bench xlsx calculate --template 4.4_Change_Log_Ledger_Template.xlsx --data data/cr_ledger.json --output output/Change_Log_Ledger.xlsx
uv run bench xlsx calculate --template 4.5_Risk_Register_Template.xlsx --data data/risks.json --output output/Risk_Register.xlsx
uv run bench xlsx calculate --template 4.6_Issue_Log_Template.xlsx --data data/issues.json --output output/Issue_Log.xlsx
```

### Stage 4: Verification (SIT/UAT)
```bash
uv run bench doc stamp --template 3.1_Technical_Specification_Document_TSD_Template.docx --data data/tsd.json --output output/TSD_Specification.docx
uv run bench xlsx calculate --template 3.4_Timeline_UAT_Template.xlsx --data data/uat_schedule.json --output output/Timeline_UAT.xlsx
uv run bench xlsx calculate --template 3.6_Defect_List_Template.xlsx --data data/defects.json --output output/Defect_Tracker.xlsx
```

### Stage 5: Cutover & Go-Live
```bash
uv run bench xlsx calculate --template 3.7_Rundown_Deployment_Template.xlsx --data data/cutover.json --output output/Deployment_Rundown.xlsx
uv run bench doc stamp --template BAST_Milestone_2_Final_Template.docx --data data/bast_m2.json --output output/BAST_Milestone_2_Final.docx
uv run bench doc lint --file output/BAST_Milestone_2_Final.docx --strict
```

### Stage 6: Project Closure
```bash
uv run bench ppt generate --theme brickred --title "Project Closeout & Value Realization" --output output/Project_Closeout.pptx
uv run bench xlsx calculate --template 5.2_Project_Closeout_Checklist_Template.xlsx --data data/closeout.json --output output/Project_Closeout_Checklist.xlsx
uv run bench doc stamp --template BAST_Change_Request_Template.docx --data data/bast_cr.json --output output/BAST_Change_Request.docx
```

---

## 4. Diagrams, V2 Pipeline & Remote Drift Guard

### Draw.io Multi-Page Diagrams (`bench diagram ...`)
```bash
uv run bench diagram list output/project_master.drawio
uv run bench diagram add output/project_master.drawio --page "Ingestion Architecture" --mermaid "graph TD; A[API] --> B[Pipeline]"
uv run bench diagram add output/project_master.drawio --page "Storage Cluster" --file data/storage_flow.mmd --theme corporate_navy
uv run bench diagram export output/project_master.drawio --page "Ingestion Architecture" --output output/diagrams/ingestion.png --white-bg
uv run bench diagram export output/project_master.drawio --page "Ingestion Architecture" --output output/diagrams/ingestion_transparent.png --transparent
uv run bench diagram export output/project_master.drawio --page "Storage Cluster" --output output/diagrams/storage.svg --format svg
```

### Diagram Engine V2 & Remote Cloud Drift Guard (`bench diagram v2 ...`, `bench stage ...`)
```bash
# Auto-layout or ingest Mermaid (.mmd) to YAML
uv run bench diagram v2 layout specs/unpositioned.yaml -o specs/positioned.yaml
uv run bench diagram v2 ingest diagram.mmd -o specs/ingested.yaml

# Atomic slide hot-reload (run pptx_live_coediting_sync.md Diff Gate first if edited in PowerPoint; --pop only on explicit user request)
uv run bench diagram v2 compile specs/my_slide.yaml --target output/deck.pptx --slide 3

# Perceptual Visual QA & scoped side-by-side storyboard bakeoff (<= 8 panels total)
uv run bench diagram v2 visual-qa output/my_slide.pptx
uv run bench ppt storyboard output/after.pptx --before output/before.pptx --slides 2,6,7,13 -o scratch/compare.png

# Remote Cloud Drift & Race Condition Guard (OCC/CAS & sidecar locks)
uv run bench stage preflight --remote-drift
uv run bench stage lock-remote <target>
uv run bench stage push --cas
uv run bench stage pin <target>
uv run bench stage merge-slide <target> --slide 3
uv run bench stage unlock-remote <target>
```

---

## 5. Portable Bundle & Release Packaging

### Diagram Engine V2 Standalone Bundle
```bash
python3 scripts/build_diagram_bundle.py
python3 scripts/build_diagram_bundle.py --version v2.2
```
- **Explicit Version Stamping Mandate:** Archives MUST follow `output/releases/diagram_engine_v2_portable_v<SEMVER>_<TIMESTAMP>.zip` containing `diagram_engine_v2_bundle_v<SEMVER>_<TIMESTAMP>/`.

### Portable Python-Only Distribution Export
```bash
uv run python scripts/export_python_bundle.py
uv run python scripts/export_python_bundle.py --reveal   # Optional: reveal in macOS Finder
```
- Outputs `output/enterprise-bench-python-v<SEMVER>_<TIMESTAMP>.zip` with a bundle-scoped `README.md` (zero dead workspace links, plus `cairo` prerequisite).
