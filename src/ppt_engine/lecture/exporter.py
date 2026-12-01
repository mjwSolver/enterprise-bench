"""Portable Version-Stamped ZIP Exporter for Lecture Bench (`src/ppt_engine/lecture`).

[MJW/AGY] Follows `docs/specs/diagram_engine_v2_export_sop.md` & Directive #6:
- Produces `lecture_bench_portable_v<SEMVER>_<TIMESTAMP>.zip`
  containing root `lecture_bench_bundle_v<SEMVER>_<TIMESTAMP>/`
- Enforces 4-zone boundary: `my_lectures/`, `my_output/`, `brand/`, `engine/`
- Rewrites `src.ppt_engine.*` -> `engine.*` and asserts zero `src.core`/`src.cli` leakage
- Pure-Python runtime (`python-pptx`, `pyyaml`, `pillow`) with zero LibreOffice/matplotlib requirement
"""

from __future__ import annotations

import shutil
import tempfile
import zipfile
from datetime import datetime
from pathlib import Path
from typing import Optional, Union

_REPO_ROOT = Path(__file__).resolve().parent.parent.parent.parent
_LECTURE_DIR = Path(__file__).resolve().parent
_PPT_ENGINE_DIR = _LECTURE_DIR.parent

_STANDALONE_COMPILE_PY = '''#!/usr/bin/env python3
"""Zero-friction standalone compiler for Lecture Bench portable bundle."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from engine.lecture.compiler import compile_lecture_spec


def main() -> int:
    parser = argparse.ArgumentParser(description="Compile a declarative lecture YAML into a PowerPoint (.pptx) deck.")
    parser.add_argument("spec", nargs="?", default="my_lectures/sample_lecture.yaml", help="Path to lecture YAML spec")
    parser.add_argument("-o", "--output", default=None, help="Optional output .pptx path override")
    parser.add_argument("--brand", default=None, help="Optional brand.yaml path override")
    parser.add_argument("--no-validate", action="store_true", help="Skip preflight geometry & font validation")
    args = parser.parse_args()

    spec_path = Path(args.spec)
    if not spec_path.is_absolute():
        spec_path = (ROOT / spec_path).resolve()

    default_brand = ROOT / "brand" / "brand.yaml"
    brand_arg = args.brand if args.brand else (str(default_brand) if default_brand.exists() else None)

    out_path, report = compile_lecture_spec(
        spec_path,
        output_override=args.output,
        brand_override=brand_arg,
        validate=not args.no_validate,
    )
    print(f"Compiled: {out_path}")
    if report is not None:
        print(report.summary())
        for issue in report.issues:
            print(f"  [{issue.severity}] Slide {issue.slide_number:02d} ({issue.check_id}): {issue.message}")
        if not report.passed:
            return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
'''

_STANDALONE_INGEST_PY = '''#!/usr/bin/env python3
"""Standalone Lecture Bench Draft Ingestor.

Usage:
    python ingest.py path/to/old_lecture.pptx
    python ingest.py path/to/old_lecture.pptx --output my_lectures/week05.yaml
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from engine.lecture.ingestor import ingest_pptx_to_yaml  # noqa: E402


def main() -> int:
    parser = argparse.ArgumentParser(description="Convert an existing .pptx into a Lecture Bench YAML draft.")
    parser.add_argument("pptx", help="Path to existing .pptx deck")
    parser.add_argument("--output", "-o", default=None, help="Output .yaml path (default: my_lectures/<stem>_ingested.yaml)")
    args = parser.parse_args()

    src = Path(args.pptx).resolve()
    out_yaml = Path(args.output) if args.output else (ROOT / "my_lectures" / f"{src.stem}_ingested.yaml")
    brand_yaml = ROOT / "brand" / "brand.yaml"
    yaml_path, summary = ingest_pptx_to_yaml(
        src,
        output_yaml=out_yaml,
        theme="brand/blue_lecture.yaml",
        brand_pack="brand/brand.yaml" if brand_yaml.exists() else None,
    )
    print(f"Ingested: {yaml_path}")
    print(f"Slides: {summary['slide_count']} | Images: {summary['images_extracted']} | Tables: {summary['tables_extracted']}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
'''

_REQUIREMENTS_TXT = """python-pptx>=0.6.23
pyyaml>=6.0.1
pillow>=10.3.0
"""

_SAMPLE_YAML = """theme: brand/blue_lecture.yaml
output_path: my_output/sample_lecture.pptx
auto_dividers: false

slides:
  - id: 1
    archetype: cover
    eyebrow: "LECTURE BENCH  |  PORTABLE DEMO"
    title: "Data-Driven\nClassroom Slides"
    subtitle: "Locked Slide Masters, projector-readable typography, and native PowerPoint charts"
    course_line: "Course Code  |  Subject Name"
    portal_line: "LMS PORTAL"
    callout_eyebrow: "GUIDING QUESTION"
    callout_text: "How do we keep 30-slide lectures clear, editable, and visually consistent?"
    notes: "Welcome students and frame the guiding question before diving into the module."

  - id: 2
    archetype: section_divider
    module_num: "01"
    eyebrow: "MODULE ONE"
    title: "Structured Classroom Concepts"
    subtitle: "Use full-bleed Cobalt dividers every 5-7 slides so students feel clear chapter transitions."
    notes: "Pause 10 seconds here to signal the shift into core concepts."

  - id: 3
    archetype: two_cards
    tracker: "CORE CONCEPTS"
    title: "Structured cards + locked masters keep lectures crisp"
    cards:
      - eyebrow: "DESIGN PRINCIPLE"
        heading: "Built for back-row readability"
        bullets:
          - "Projector floor: Every text run stays `>= 12 pt` in `Aptos`."
          - "Zero loose chrome: Logos, hexes, and banners live on the locked Slide Master."
      - eyebrow: "WORKFLOW"
        heading: "What changes in practice"
        focal: true
        bullets:
          - "Edit YAML, not boxes: Change wording in seconds without breaking alignment."
          - "Native tables & charts: Keep numbers editable inside PowerPoint."
          - "Speaker notes: Move dense script into `notes:` instead of crowding the slide."
    notes: "Demonstrate how the left card frames the principle while the focal right card gives concrete actions."

  - id: 4
    archetype: chart_and_note
    tracker: "HYBRID VISUALS"
    title: "Native OOXML charts stay editable inside PowerPoint"
    subtitle: "Pass a `chart:` block for simple comparisons, or `image:` for prepared statistical plots."
    chart:
      type: column
      title: "Forecast Error by Model (MAPE %)"
      categories: ["Naive", "Moving Avg", "ARIMA", "SARIMA"]
      series:
        - name: "Test MAPE (%)"
          values: [18.4, 14.2, 11.6, 8.1]
    note_eyebrow: "CLASSROOM TAKEAWAY"
    note_heading: "Zero external plot dependencies"
    note_bullets:
      - "Editable data: Right-click the chart in PowerPoint to adjust numbers live."
      - "Theme-locked: Series colors automatically match `blue_lecture.yaml`."
      - "Statistical plots: Use `image:` whenever you have a custom matplotlib figure."
    takeaway: "Use native `chart:` for comparisons and `image:` for custom statistical diagnostics."

  - id: 5
    archetype: code_and_note
    tracker: "PYTHON HANDS-ON"
    title: "Syntax-highlighted monospace code out of the box"
    code_title: "PYTHON  |  CHRONOLOGICAL SPLIT"
    code: |
      # Split chronologically without leakage
      horizon = 28
      train = orders.iloc[:-horizon]
      test  = orders.iloc[-horizon:]

      print(f"Train rows: {len(train)}, Test rows: {len(test)}")
    note_eyebrow: "KEY POINTS"
    output_box: "Train rows: 337, Test rows: 28"
    note_bullets:
      - "Monospace alignment: `train` and `test` stay visually aligned."
      - "Zero extra installs: Highlighting uses Python's built-in `tokenize` module."

  - id: 6
    archetype: photo_grid
    tracker: "TEAMWORK"
    title: "Course teaching team & capstone mentors"
    subtitle: "Drop photo paths into `image:` or leave blank for clean auto-initial placeholders."
    members:
      - name: "Dr. Rina Kusuma"
        role: "Lead Lecturer — Data Analytics"
      - name: "Budi Santoso, M.Kom"
        role: "Lab Coordinator — Python & SQL"
      - name: "Nadia Putri"
        role: "Capstone Industry Mentor"
    notes: "Introduce the teaching team or student capstone group on Day 1."

  - id: 7
    archetype: dark_wrapup
    tracker: "SUMMARY"
    title: "Three habits for every lecture deck"
    rows:
      - num: "01"
        label: "Edit YAML, not boxes"
        desc: "Keep your decks in `my_lectures/` so engine updates never overwrite your work."
      - num: "02"
        label: "Pace with dividers"
        desc: "Insert Cobalt `section_divider` slides between lecture modules."
      - num: "03"
        label: "Trust the preflight gate"
        desc: "Every compile checks `>= 12 pt` fonts, 2D overlaps, and brand clear-zones."
    takeaway: "Run `python compile.py my_lectures/sample_lecture.yaml` to rebuild anytime."

  - id: 8
    archetype: navy_closing
    contact_lines:
      - "Course Code — Subject Name"
      - "Information System for Business  |  Universitas Ciputra"
      - "Thank you — Questions & Discussion"
"""


def _build_readme(version: str, timestamp: str, has_brand_master: bool) -> str:
    master_note = (
        "This bundle includes a locked **Brand Pack (`brand/master.pptx` + `brand/brand.yaml`)** "
        "with 10 pure-vector PowerPoint Slide Master layouts (`Lecture Cover`, `Lecture Content Open Banner`, "
        "`Lecture Content Hex-Top Banner`, `Lecture Content Hex-BL Footer`, `Lecture Cobalt Statement`, "
        "`Lecture Cobalt Split`, `Lecture Navy Dark`, `Lecture Navy Closing`, etc.)."
        if has_brand_master
        else "Drop your institutional `brand.yaml` + `master.pptx` into `brand/` to lock university logos onto the Slide Master."
    )
    return f"""# Lecture Bench Portable Bundle (`v{version}`)

Built: `{timestamp}`

{master_note}

## Quick Start (Zero GitHub / Zero LibreOffice Required)

```bash
pip install -r requirements.txt
python compile.py my_lectures/sample_lecture.yaml
```

Want to modernize an older `.pptx` deck into editable YAML?

```bash
python ingest.py path/to/old_lecture.pptx --output my_lectures/draft.yaml
python compile.py my_lectures/draft.yaml
```

Your compiled PowerPoint deck will appear in `my_output/sample_lecture.pptx` along with a deterministic preflight report (`>= 12 pt` projector floor, 2D collision check, and brand clear-zone check).

## Folder Boundaries (Safe Updates)

- **`my_lectures/` (SAFE ZONE):** Put your `.yaml` lecture specs here. Never overwritten when upgrading to a newer ZIP.
- **`my_output/` (SAFE ZONE):** Compiled `.pptx` deliverables land here.
- **`brand/` (SWAPPABLE):** Theme colors/fonts (`blue_lecture.yaml`), logos, and locked `master.pptx`.
- **`engine/` (REPLACEABLE):** Compiler, archetypes, OOXML table/chart helpers, ingestor, and preflight validator. Replace this folder when you receive a newer version ZIP.

## Available Lecture Archetypes

- **Cover, Dividers & Closing:** `cover`, `section_divider`, `cobalt_split`, `dark_wrapup`, `navy_closing`
- **Structured Content (Default):** `three_cards`, `two_cards`, `numbered_rows`, `kpi_and_two_cards`
- **Data, Tables & Code:** `two_tables`, `table_and_formula`, `formula_and_cards`, `code_and_note`, `split_diagram`
- **Hybrid Visuals (PNG or Native OOXML Chart):** `plot_full`, `plot_and_note`, `plot_and_table`, `chart_full`, `chart_and_note`
- **Team, Open Canvas & Extras:** `photo_grid` (alias `team_grid`, 2–4 cropped photos + captions), `title_only`, `blank`, plus Capstone editorial layouts (`editorial_bullets`, `editorial_columns`, `hex_quadrant`, `hex_stack`, `icon_pillars`, `icon_stack`, `kpi_stack`, `navy_stack`) and 30 built-in pure-vector monochrome icons.

## Copy-Paste AI Drafting Prompt

````text
Draft a declarative YAML lecture spec compatible with `compile.py` (see `my_lectures/sample_lecture.yaml` for exact schema).
Rules:
- Use `theme: brand/blue_lecture.yaml` and output to `my_output/<deck_name>.pptx`.
- Default to structured archetypes (`three_cards`, `two_cards`, `numbered_rows`, `kpi_and_two_cards`, `code_and_note`, `plot_and_table`, `dark_wrapup`). Avoid bare borderless text-only layouts unless explicitly requested.
- Use `photo_grid` for team/instructor intro slides, and `title_only` or `blank` for open whiteboard/diagram canvases.
- Pace the deck with full-bleed Cobalt `section_divider` slides every 5-7 slides, and close with `navy_closing`.
- Use native `chart:` blocks for simple bar/column/line comparisons, and `image:` only for prepared statistical plots.
- Keep all slides concise and classroom-scannable (bold `Term: explanation` lead-ins, `>= 12 pt` Aptos floor, speaker cues in `notes:`).
````
"""


def _rewrite_engine_imports(source_text: str) -> str:
    """Rewrite internal `src.ppt_engine.*` imports to portable `engine.*` imports."""
    rewritten = source_text.replace("from src.ppt_engine.", "from engine.")
    rewritten = rewritten.replace("import src.ppt_engine.", "import engine.")
    return rewritten


def _assert_clean_transitive_closure(engine_dir: Path) -> None:
    """Verify zero `src.core` or `src.cli` leakage inside exported `engine/` files."""
    for py_file in engine_dir.rglob("*.py"):
        text = py_file.read_text(encoding="utf-8")
        # Allow theme_engine's guarded fallback try/except ImportError for src.core.config
        if py_file.name == "theme_engine.py":
            continue
        for forbidden in ("from src.core", "import src.core", "from src.cli", "import src.cli"):
            if forbidden in text:
                raise RuntimeError(
                    f"Export boundary violation in {py_file.name}: found '{forbidden}'. "
                    "Lecture Bench engine must have zero src.core/src.cli dependencies."
                )


def export_portable_zip(
    output_dir: Union[str, Path],
    version: str = "0.1",
    brand_dir: Optional[Union[str, Path]] = None,
    theme_yaml: Optional[Union[str, Path]] = None,
    extra_sample_spec: Optional[Union[str, Path]] = None,
    timestamp: Optional[str] = None,
) -> Path:
    """Build a version-stamped, self-contained `lecture_bench_portable_v<X.Y>_<TS>.zip`."""
    ts = timestamp or datetime.now().strftime("%Y%m%d_%H%M%S")
    out_dir = Path(output_dir).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)

    zip_name = f"lecture_bench_portable_v{version}_{ts}.zip"
    bundle_root_name = f"lecture_bench_bundle_v{version}_{ts}"
    zip_path = out_dir / zip_name

    with tempfile.TemporaryDirectory() as tmp:
        stage_root = Path(tmp) / bundle_root_name
        engine_dir = stage_root / "engine"
        engine_lecture_dir = engine_dir / "lecture"
        brand_stage = stage_root / "brand"
        my_lectures = stage_root / "my_lectures"
        my_output = stage_root / "my_output"

        for d in (engine_lecture_dir, brand_stage, my_lectures, my_output):
            d.mkdir(parents=True, exist_ok=True)

        # 1. Engine Zone: copy tight transitive closure with import rewrites
        (engine_dir / "__init__.py").write_text('"""Portable Lecture Bench Engine."""\n', encoding="utf-8")

        for shared_mod in ("theme_engine.py", "text_formatting.py"):
            src_mod = _PPT_ENGINE_DIR / shared_mod
            dst_mod = engine_dir / shared_mod
            dst_mod.write_text(_rewrite_engine_imports(src_mod.read_text(encoding="utf-8")), encoding="utf-8")

        for py_file in sorted(_LECTURE_DIR.glob("*.py")):
            if py_file.name == "exporter.py":
                continue  # Packager stays inside enterprise-bench dev repo
            dst = engine_lecture_dir / py_file.name
            dst.write_text(_rewrite_engine_imports(py_file.read_text(encoding="utf-8")), encoding="utf-8")

        # Update engine/lecture/__init__.py to remove exporter import if present
        init_file = engine_lecture_dir / "__init__.py"
        if init_file.exists():
            lines = [
                ln for ln in init_file.read_text(encoding="utf-8").splitlines()
                if "export_portable_zip" not in ln and "from .exporter" not in ln
            ]
            init_file.write_text("\n".join(lines) + "\n", encoding="utf-8")

        _assert_clean_transitive_closure(engine_dir)

        # 2. Brand Zone: copy blue_lecture.yaml + optional institutional Brand Pack
        resolved_theme = Path(theme_yaml) if theme_yaml else (_REPO_ROOT / "presets" / "themes" / "blue_lecture.yaml")
        if resolved_theme.exists():
            shutil.copy2(resolved_theme, brand_stage / resolved_theme.name)

        has_brand_master = False
        if brand_dir is not None:
            b_src = Path(brand_dir).resolve()
            if b_src.exists() and b_src.is_dir():
                for item in b_src.iterdir():
                    dst = brand_stage / item.name
                    if item.is_dir():
                        shutil.copytree(item, dst, dirs_exist_ok=True)
                    else:
                        shutil.copy2(item, dst)
                has_brand_master = (brand_stage / "master.pptx").exists()

        # 3. Safe Zones & Root Runner Files
        (my_lectures / "sample_lecture.yaml").write_text(_SAMPLE_YAML, encoding="utf-8")
        if extra_sample_spec is not None and Path(extra_sample_spec).exists():
            shutil.copy2(extra_sample_spec, my_lectures / Path(extra_sample_spec).name)
        (my_output / ".gitkeep").write_text("", encoding="utf-8")

        (stage_root / "compile.py").write_text(_STANDALONE_COMPILE_PY, encoding="utf-8")
        (stage_root / "ingest.py").write_text(_STANDALONE_INGEST_PY, encoding="utf-8")
        (stage_root / "requirements.txt").write_text(_REQUIREMENTS_TXT, encoding="utf-8")
        (stage_root / "README.md").write_text(_build_readme(version, ts, has_brand_master), encoding="utf-8")

        # Mirror VERSION_LOG.md into root and engine/lecture/
        vlog_src = _LECTURE_DIR / "VERSION_LOG.md"
        if vlog_src.exists():
            vlog_text = vlog_src.read_text(encoding="utf-8") + f"\n<!-- Exported: {ts} -->\n"
            (stage_root / "VERSION_LOG.md").write_text(vlog_text, encoding="utf-8")
            (engine_lecture_dir / "VERSION_LOG.md").write_text(vlog_text, encoding="utf-8")

        # Mirror lecture AGENTS.md for AI-assisted drafting
        agents_src = _LECTURE_DIR / "AGENTS.md"
        if agents_src.exists():
            shutil.copy2(agents_src, stage_root / "AGENTS.md")

        # 4. Pack deterministic ZIP archive
        with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            for file_path in sorted(stage_root.rglob("*")):
                if file_path.is_file():
                    arcname = file_path.relative_to(Path(tmp))
                    zf.write(file_path, arcname=str(arcname))

    return zip_path
