"""CLI router for Lecture Bench (`uv run bench lecture ...`).

Thin Typer wrapper around `src/ppt_engine/lecture/`. Keeps all CLI logic inside
`src/cli/` so `src/ppt_engine/lecture/` maintains zero `src.cli` / `src.core`
dependencies for portable ZIP distribution.
"""

from __future__ import annotations

from pathlib import Path
from typing import Optional

import typer
from rich import print as rprint

lecture_app = typer.Typer(
    name="lecture",
    help="Lecture Bench: Compile, validate, ingest, and export classroom slide decks.",
    no_args_is_help=True,
)


@lecture_app.command("compile")
def lecture_compile(
    spec: Path = typer.Argument(..., exists=True, help="Path to declarative lecture YAML spec."),
    output: Optional[Path] = typer.Option(None, "--output", "-o", help="Override output .pptx path."),
    brand: Optional[Path] = typer.Option(None, "--brand", "-b", help="Override Brand Pack directory or brand.yaml."),
    no_validate: bool = typer.Option(False, "--no-validate", help="Skip post-compile preflight validation."),
) -> None:
    """Compile a declarative lecture YAML spec into a `.pptx` deck."""
    from src.ppt_engine.lecture.compiler import compile_lecture_spec

    try:
        out_path, report = compile_lecture_spec(
            spec,
            output_override=output,
            brand_override=brand,
            validate=not no_validate,
        )
    except Exception as exc:
        rprint(f"[red]✗ Lecture compile failed:[/red] {exc}")
        raise typer.Exit(code=1) from None
    rprint(f"[green]✓ Compiled lecture deck:[/green] [bold]{out_path}[/bold] ({out_path.stat().st_size / 1024:.1f} KB)")
    if report is not None:
        color = "green" if report.passed else "red"
        rprint(f"[{color}]{report.summary()}[/{color}]")
        for issue in report.issues:
            sev_color = "red" if issue.severity == "ERROR" else "yellow"
            rprint(f"  [{sev_color}][{issue.severity}][/{sev_color}] S{issue.slide_number:02d} ({issue.check_id}): {issue.message}")
        if not report.passed:
            raise typer.Exit(code=1)


@lecture_app.command("validate")
def lecture_validate(
    pptx: Path = typer.Argument(..., exists=True, help="Path to compiled lecture .pptx deck."),
    brand: Optional[Path] = typer.Option(None, "--brand", "-b", help="Optional Brand Pack directory or brand.yaml."),
    theme: str = typer.Option("blue_lecture", "--theme", "-t", help="Theme name or YAML path."),
) -> None:
    """Run deterministic projector-font, margin, exclusion-zone, and 2D collision checks."""
    from src.ppt_engine.lecture.brand import load_brand_pack
    from src.ppt_engine.lecture.validator import validate_lecture_presentation
    from src.ppt_engine.theme_engine import load_theme

    try:
        resolved_theme = load_theme(theme)
        resolved_brand = load_brand_pack(brand) if brand else None
        report = validate_lecture_presentation(pptx, theme=resolved_theme, brand=resolved_brand)
    except Exception as exc:
        rprint(f"[red]✗ Lecture validation failed:[/red] {exc}")
        raise typer.Exit(code=1) from None
    color = "green" if report.passed else "red"
    rprint(f"[{color}]{report.summary()}[/{color}]")
    for issue in report.issues:
        sev_color = "red" if issue.severity == "ERROR" else "yellow"
        rprint(f"  [{sev_color}][{issue.severity}][/{sev_color}] S{issue.slide_number:02d} ({issue.check_id}): {issue.message}")
    if not report.passed:
        raise typer.Exit(code=1)


@lecture_app.command("ingest-pptx")
def lecture_ingest_pptx(
    pptx: Path = typer.Argument(..., exists=True, help="Existing .pptx deck to convert into a starter YAML spec."),
    output: Optional[Path] = typer.Option(None, "--output", "-o", help="Destination .yaml path."),
    theme: str = typer.Option("blue_lecture", "--theme", "-t", help="Theme name or path to stamp in YAML."),
    brand: Optional[str] = typer.Option(None, "--brand", "-b", help="Optional brand_pack path to stamp in YAML."),
) -> None:
    """Heuristically ingest an existing `.pptx` deck into a structured, editable Lecture Bench YAML spec."""
    from src.ppt_engine.lecture.ingestor import ingest_pptx_to_yaml

    try:
        yaml_path, summary = ingest_pptx_to_yaml(
            pptx,
            output_yaml=output,
            theme=theme,
            brand_pack=brand,
        )
    except Exception as exc:
        rprint(f"[red]✗ Lecture ingest failed:[/red] {exc}")
        raise typer.Exit(code=1) from None
    rprint(f"[green]✓ Ingested PPTX draft:[/green] [bold]{yaml_path}[/bold]")
    rprint(
        f"  Slides: {summary['slide_count']}  |  "
        f"Plots/Images extracted: {summary['images_extracted']}  |  "
        f"Tables extracted: {summary['tables_extracted']}"
    )
    if summary.get("assets_dir"):
        rprint(f"  Assets directory: {summary['assets_dir']}")


@lecture_app.command("export-zip")
def lecture_export_zip(
    output_dir: Path = typer.Option(Path("TEMP/lecture_slide/releases"), "--output-dir", "-o", help="Directory to write version-stamped ZIP."),
    version: str = typer.Option("0.3", "--version", "-v", help="Semver version stamp (e.g. 0.3, 1.0)."),
    brand_dir: Optional[Path] = typer.Option(None, "--brand-dir", "-b", help="Brand Pack directory containing master.pptx, brand.yaml, assets/."),
    theme: Optional[Path] = typer.Option(None, "--theme", "-t", help="Theme YAML to bundle (defaults to presets/themes/blue_lecture.yaml)."),
) -> None:
    """Package a standalone, zero-GitHub, version-stamped portable Lecture Bench ZIP."""
    from src.ppt_engine.lecture.exporter import export_portable_zip

    try:
        zip_path = export_portable_zip(
            output_dir=output_dir,
            version=version,
            brand_dir=brand_dir,
            theme_yaml=theme,
        )
    except Exception as exc:
        rprint(f"[red]✗ Lecture export-zip failed:[/red] {exc}")
        raise typer.Exit(code=1) from None
    rprint(f"[green]✓ Exported portable Lecture Bench ZIP:[/green] [bold]{zip_path}[/bold] ({zip_path.stat().st_size / 1024:.1f} KB)")
