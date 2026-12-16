"""
Universal PII Sanitization & Slug Linter CLI Router (`bench pii ...`)
=====================================================================
Scan generated deliverables (.docx, .pptx, .xlsx) for forbidden legacy
client/vendor entity leaks and un-slugified terms.
"""

from __future__ import annotations

from pathlib import Path
from typing import List, Optional

import typer
from rich import print as rprint
from rich.table import Table

from src.cli.utils import console

pii_app = typer.Typer(
    name="pii",
    help="Universal PII Sanitization & Slug Linter",
    no_args_is_help=True,
)


@pii_app.command("audit")
def audit_pii_cli(
    path: str = typer.Option("output", "--path", "-p", help="Directory or file path to scan for PII leaks"),
    fail_on_findings: bool = typer.Option(False, "--strict", help="Exit with error code 1 if forbidden entities found"),
) -> None:
    """Scan generated deliverables (.docx, .pptx, .xlsx) for forbidden legacy entities."""
    from src.core.slug_registry import PIIAuditReport, audit_directory_pii, audit_pii_in_file

    target = Path(path)
    if not target.exists():
        rprint(f"[red]Error:[/red] Target path not found: {path}")
        raise typer.Exit(code=1)

    if target.is_dir():
        report = audit_directory_pii(target)
    else:
        findings = audit_pii_in_file(target)
        report = PIIAuditReport(total_files_scanned=1, findings=findings)

    if report.passed:
        rprint(f"[green]✓ PII Audit Passed:[/green] Scanned {report.total_files_scanned} files in [bold]{path}[/bold] — 0 forbidden entities found.")
    else:
        rprint(f"[red]✗ PII Audit Failed:[/red] Found {len(report.findings)} potential leaks across {report.total_files_scanned} files scanned:")
        table = Table(title=f"PII Leak Findings in {path}")
        table.add_column("File", style="cyan")
        table.add_column("Location", style="yellow")
        table.add_column("Pattern", style="magenta")
        table.add_column("Matched Snippet", style="bold red")

        for f in report.findings:
            table.add_row(f.file_path.name, f.location, f.pattern, f.match_snippet)

        console.print(table)
        if fail_on_findings:
            raise typer.Exit(code=1)


@pii_app.command("forensic")
def forensic_pii_cli(
    path: str = typer.Argument(..., help="Office file (.pptx/.docx/.xlsx) or directory to deep-scan"),
    pattern: Optional[List[str]] = typer.Option(None, "--pattern", "-P", help="Additional case-insensitive terms to flag inside XML/embeddings"),
    strict: bool = typer.Option(False, "--strict", help="Exit with code 1 if any CRITICAL or WARNING forensic leaks are found"),
    as_json: bool = typer.Option(False, "--json", help="Emit machine-readable JSON report"),
) -> None:
    """Deep OOXML forensic scan: docProps, embedded .xlsx workbooks, hidden sheets, pivot caches, EXIF, and .rels paths."""
    import json
    from src.core.pii.ooxml_forensics import forensic_audit_ooxml

    target = Path(path)
    if not target.exists():
        rprint(f"[red]Error:[/red] Target path not found: {path}")
        raise typer.Exit(code=1)

    report = forensic_audit_ooxml(target, custom_patterns=pattern)
    if as_json:
        print(json.dumps(report.to_dict(), indent=2))
    elif report.passed:
        rprint(f"[green]✓ Deep Forensic Audit Passed:[/green] Scanned {report.files_scanned} Office file(s) — 0 hidden leaks.")
    else:
        rprint(
            f"[yellow]⚠ Deep Forensic Audit:[/yellow] Scanned {report.files_scanned} file(s) | "
            f"Critical: [bold red]{report.critical_count}[/bold red] | Warnings: [yellow]{report.warning_count}[/yellow]"
        )
        tbl = Table(title=f"Deep OOXML Forensic Findings ({target.name})")
        tbl.add_column("File", style="cyan")
        tbl.add_column("Severity", style="magenta", width=9)
        tbl.add_column("Channel", style="yellow")
        tbl.add_column("ZIP Member", style="dim")
        tbl.add_column("Details", style="white")
        for f in report.findings[:50]:
            sev_s = "bold red" if f.severity == "CRITICAL" else "yellow"
            tbl.add_row(f.file_path.name, f"[{sev_s}]{f.severity}[/{sev_s}]", f.channel, f.member, f.detail)
        console.print(tbl)

    if strict and not report.passed:
        raise typer.Exit(code=1)


@pii_app.command("scrub")
def scrub_pii_cli(
    input_file: str = typer.Argument(..., help="Target .pptx, .docx, or .xlsx file to scrub"),
    output: Optional[str] = typer.Option(None, "--output", "-o", help="Output path (default: <stem>_scrubbed.<ext>)"),
    strip_comments: bool = typer.Option(False, "--strip-comments", help="Also clear reviewer comments XML"),
    keep_exif: bool = typer.Option(False, "--keep-exif", help="Skip embedded image EXIF/PNG metadata stripping"),
    keep_properties: bool = typer.Option(False, "--keep-properties", help="Skip docProps author/company/custom scrubbing"),
) -> None:
    """Atomically scrub hidden forensic metadata (docProps, image EXIF, nested embeddings) from an Office file."""
    from src.core.pii.ooxml_forensics import scrub_ooxml_metadata

    try:
        res = scrub_ooxml_metadata(
            input_file,
            output_path=output,
            strip_properties=not keep_properties,
            strip_exif=not keep_exif,
            strip_comments=strip_comments,
        )
    except Exception as ex:
        rprint(f"[bold red]Scrub failed:[/bold red] {ex}")
        raise typer.Exit(code=1)

    rprint(f"[bold green]✓ Forensic scrub complete:[/bold green] {res.output_path}")
    rprint(
        f"  • Properties cleared: {res.properties_cleared} | Images scrubbed: {res.images_scrubbed} "
        f"| Nested archives scrubbed: {res.embedded_archives_scrubbed} | Comments cleared: {res.comments_cleared}"
    )
