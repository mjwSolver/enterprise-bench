# DOCX Sanitization, OpenXML Purge & Declarative YAML Blueprints

> Back to [`SKILL.md`](../SKILL.md). Use this reference when onboarding raw client `.docx` files, purging review artifacts, or authoring/extracting declarative YAML Word blueprints.

---

## 1. Declarative YAML-First Word Blueprints (`compile-yaml` / `extract-yaml`)

Store Word deliverables (BAST, NDA, NDA Summary, Unit Test/UAT, Technical Specs) as lightweight `.yaml` blueprints + `evidence/*.png` figures instead of committing binary `.docx` files:

```bash
# Compile a declarative YAML blueprint into a styled Word deliverable (.docx)
uv run bench doc compile-yaml specs/templates/unit_test_uat_template.yaml -o output/UAT.docx --theme metrodata [--strict-figures]

# Reverse-decompile an existing .docx into a YAML blueprint + extracted evidence/ images
uv run bench doc extract-yaml output/existing.docx -o specs/existing.yaml [--doc-type test_plan] [--no-images]

# Enforce strict QA linting (unrendered Jinja tags + raw asset filenames in rendered prose/tables)
uv run bench doc lint --file output/UAT.docx --strict
```

### Deliverable Copy Hygiene (No Raw Asset Filenames)
- Reference embedded screenshots, charts, and diagrams strictly by visible caption ID (`SS-01`, `Figure 1`, `Lampiran A`).
- **Never** print raw image filenames (`*.png`, `*.jpg`, `*_cropped.png`) or local file paths in prose, captions, or table cells — keep file paths strictly inside YAML `path:` / `src:` asset bindings.
- `bench doc compile-yaml` automatically surfaces `RAW_ASSET_FILENAME` warnings post-compile, and `bench doc lint --file <out.docx> --strict` fails with exit code `1` if any leak remains.

---

## 2. Security, PII Scrubbing & Post-PII OpenXML Cleansing

When onboarding external raw deliverables or client files into templates:
```bash
# 1. Sanitize raw client documents before cataloging (includes automated post-PII element purge)
uv run bench doc sanitize --input raw_source_files/sample.docx --output clean_workspace/sanitized_sample.docx

# 2. Standalone Element Purge: wipe review comments, author highlights & tracked revisions
uv run bench doc purge --file output/project_deliverable.docx

# 3. Batch Element Purge across an entire project directory
uv run bench doc purge --dir output/project_alpha/documents/
```

### Automated Post-PII OpenXML Element Purge
Raw client deliverables frequently retain internal stakeholder comments, colored text highlights, and residual tracked revisions. Following PII entity substitution, the engine runs an automated purge:
1. **Comments Purge:** Strips `word/comments.xml`, extended comment parts, relationship bindings, and inline `<w:commentRangeStart>`, `<w:commentRangeEnd>`, and `<w:commentReference>` anchors.
2. **Highlights Purge:** Strips `<w:highlight>` formatting across body paragraphs, tables, headers, and footers.
3. **Revisions Purge:** Normalizes `<w:ins>`, removes `<w:del>` markup, and strips editorial change markers (`<w:rPrChange>`, `<w:pPrChange>`).

### Directory Boundaries
- All stamped and compiled client deliverables **MUST** be written to `output/` or `project_outputs/<project_name>/`.
- **NEVER** overwrite files in `clean_workspace/` with generated client deliverables; `clean_workspace/` is strictly for clean golden master templates.
