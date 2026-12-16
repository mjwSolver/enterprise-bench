"""
Diagram Engine V3 (Sandbox) CLI Sub-Application (`bench diagram v3 ...`)
========================================================================
Isolated experimental CLI for:
  - `bench diagram v3 compile <spec.yaml>` (Morph PPTX + SVG/PNG storyboard)
  - `bench diagram v3 demo` (Generates live interactive Morph + Before/After routing demo)
  - `bench diagram v3 schema` (Exports Draft-2020-12 JSON Schema for VS Code YAML IntelliSense)
"""

from __future__ import annotations

from pathlib import Path
from typing import Optional

from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.util import Inches
import typer
from rich import print as rprint
from rich.table import Table

from src.cli.utils import console

diagram_v3_app = typer.Typer(
    name="v3",
    help="[Sandbox] Diagram Engine V3: Multi-State Morph Scenarios, ELK Orthogonal Routing & JSON Schema",
    no_args_is_help=True,
)


@diagram_v3_app.command("compile")
def compile_v3_cmd(
    spec_file: str = typer.Argument(..., help="Path to Diagram V3 (or V2) YAML specification"),
    output_dir: str = typer.Option("output/diagram_v3", "--output", "-o", help="Output directory"),
    pptx_only: bool = typer.Option(False, "--pptx-only", help="Compile only the .pptx deck"),
    color_mode: Optional[str] = typer.Option(
        None,
        "--color-mode",
        help="Override color grammar: executive | c4_tiered | diagnostic | categorical_cud | legacy",
    ),
    colorblind_safe: bool = typer.Option(
        False,
        "--colorblind-safe",
        help="Accessibility toggle: render with scientifically validated Okabe-Ito Color Universal Design hues",
    ),
    legend_position: Optional[str] = typer.Option(
        None,
        "--legend-position",
        help="Override legend dock: auto | header_strip | above_footer | bottom_right | none",
    ),
) -> None:
    """Compile a Diagram V3 YAML spec into a native editable .pptx deck and optional storyboard."""
    from src.ppt_engine.diagram_v3.morph_compiler import compile_diagram_v3, load_v3_spec

    try:
        spec_obj = load_v3_spec(spec_file)
        if color_mode is not None:
            spec_obj.color_mode = color_mode  # type: ignore[assignment]
        if colorblind_safe:
            spec_obj.colorblind_safe = True
        if legend_position is not None:
            spec_obj.legend_position = legend_position  # type: ignore[assignment]

        res = compile_diagram_v3(
            spec_obj,
            output_dir,
            export_pptx=True,
            export_svg=not pptx_only,
            export_png=not pptx_only,
            export_storyboard=not pptx_only,
        )
    except Exception as exc:
        rprint(f"[red]Diagram V3 compile failed:[/red] {exc}")
        raise typer.Exit(code=1)

    table = Table(title=f"Diagram V3 Build Summary ({res.spec.id})")
    table.add_column("Slide", justify="right", style="cyan")
    table.add_column("Scenario", style="bold")
    table.add_column("Transition", style="magenta")
    table.add_column("Merged Groups", justify="right")
    table.add_column("Merged Edges", justify="right")
    table.add_column("Obstacles Bypassed", justify="right")
    table.add_column("Lanes Separated", justify="right")

    for fr in res.frames:
        m = fr.routing_metrics
        trans_label = "base" if fr.index == 1 else f"{fr.transition.type} ({fr.transition.duration_ms}ms)"
        table.add_row(
            f"{fr.index}/{fr.total}",
            fr.label,
            trans_label,
            str(m.merged_groups),
            str(m.merged_edges),
            str(m.obstacles_bypassed),
            str(m.lanes_separated),
        )
    console.print(table)
    if res.pptx_path:
        rprint(f"[green]Morph PPTX:[/green] {res.pptx_path} ({res.morph_slides_injected} Morph slides, {res.morph_named_shapes} `!!` locked shapes)")
    if res.storyboard_path:
        rprint(f"[green]Storyboard PNG:[/green] {res.storyboard_path}")


@diagram_v3_app.command("schema")
def export_schema_cmd(
    output: str = typer.Option("output/diagram_v3/diagram_v3.schema.json", "--output", "-o", help="Destination .schema.json path"),
    version: str = typer.Option("v3", "--version", help="Target schema version: 'v3' or 'v2'"),
) -> None:
    """Export a Draft-2020-12 JSON Schema for VS Code yaml-language-server IntelliSense."""
    from src.ppt_engine.diagram_v3.schema_exporter import export_json_schema

    out_p = export_json_schema(output, version=version)
    rprint(f"[green]JSON Schema exported:[/green] {out_p}")
    rprint(f"[dim]Add to top of any YAML spec:[/dim] # yaml-language-server: $schema=./{out_p.name}")


@diagram_v3_app.command("demo")
def build_live_demo_cmd(
    output_dir: str = typer.Option("output/demo_diagram_v3", "--output", "-o", help="Output folder for live demo pack"),
) -> None:
    """Generate a self-contained Live Demo Pack (Morph Walkthrough + Routing Before/After + JSON Schema)."""
    from src.ppt_engine.diagram_v2.pptx_compiler import (
        PPTXCompiler,
        _atomic_save_presentation,
        _canvas_dimensions_in,
        _svg_to_png_bytes,
    )
    from src.ppt_engine.diagram_v2.svg_compiler import SVGCompiler
    from src.ppt_engine.diagram_v3.connector_upgrade import EditableConnectorPPTXCompiler
    from src.ppt_engine.diagram_v3.demo_specs import MORPH_WALKTHROUGH_YAML, ROUTING_SHOWCASE_YAML
    from src.ppt_engine.diagram_v3.edge_router import route_edges_v3
    from src.ppt_engine.diagram_v3.models import RoutingConfig
    from src.ppt_engine.diagram_v3.morph_compiler import compile_diagram_v3, load_v3_spec
    from src.ppt_engine.diagram_v3.scenario_engine import _extract_base_diagram_spec
    from src.ppt_engine.diagram_v3.schema_exporter import export_json_schema

    out_p = Path(output_dir)
    out_p.mkdir(parents=True, exist_ok=True)

    # 1. Export JSON Schema for IDE autocomplete
    schema_p = export_json_schema(out_p / "diagram_v3.schema.json", version="v3")

    # 2. Write declarative YAML files into the demo folder so the user can inspect/edit them
    morph_yaml_p = out_p / "01_event_lakehouse_morph.yaml"
    morph_yaml_p.write_text(MORPH_WALKTHROUGH_YAML.strip() + "\n", encoding="utf-8")

    routing_yaml_p = out_p / "02_routing_showcase.yaml"
    routing_yaml_p.write_text(ROUTING_SHOWCASE_YAML.strip() + "\n", encoding="utf-8")

    # 3. Compile Demo 1: 4-Slide Morph Walkthrough
    morph_res = compile_diagram_v3(
        morph_yaml_p,
        out_p,
        export_pptx=True,
        export_svg=True,
        export_png=True,
        export_storyboard=True,
        stem="01_event_lakehouse",
    )

    # 4. Compile Demo 2: Side-by-Side Before (V2 Standard) vs. After (V3 ELK Orthogonal)
    v3_route = load_v3_spec(routing_yaml_p)
    base_v2_spec = _extract_base_diagram_spec(v3_route)

    before_spec = base_v2_spec.model_copy(deep=True)
    before_spec.header.action_title = "BEFORE (Diagram V2 Standard): Unmerged Bends & Obstacle Collision"
    before_spec.header.subtitle = "Direct bypass slices straight through Policy Gatekeeper; parallel fan-in/fan-out lines stack"

    after_spec, after_metrics = route_edges_v3(
        base_v2_spec,
        v3_route.routing,
    )
    after_spec.header.action_title = "AFTER (Diagram V3 ELK Orthogonal): Merged Trunks & Auto Obstacle Bypass"
    after_spec.header.subtitle = (
        f"Merged {after_metrics.merged_edges} edges into {after_metrics.merged_groups} trunks, "
        f"bypassed {after_metrics.obstacles_bypassed} obstacle(s), zero manual waypoints"
    )

    # Build 2-slide Before vs After PPTX
    w_in, h_in = _canvas_dimensions_in(before_spec)
    prs_cmp = Presentation()
    prs_cmp.slide_width = Inches(w_in)
    prs_cmp.slide_height = Inches(h_in)

    s_before = prs_cmp.slides.add_slide(prs_cmp.slide_layouts[6])
    PPTXCompiler(before_spec).compile_slide(s_before)
    s_after = prs_cmp.slides.add_slide(prs_cmp.slide_layouts[6])
    EditableConnectorPPTXCompiler(after_spec).compile_slide(s_after)
    cmp_pptx_p = _atomic_save_presentation(prs_cmp, out_p / "02_routing_before_vs_after.pptx")

    # Render Before vs After PNGs + side-by-side composite PNG
    before_svg_p = out_p / "02_routing_before_v2.svg"
    after_svg_p = out_p / "02_routing_after_v3.svg"
    before_svg_p.write_text(SVGCompiler(before_spec).compile_svg(), encoding="utf-8")
    after_svg_p.write_text(SVGCompiler(after_spec).compile_svg(), encoding="utf-8")
    before_png_bytes = _svg_to_png_bytes(before_svg_p)
    after_png_bytes = _svg_to_png_bytes(after_svg_p)

    cmp_png_p: Optional[Path] = None
    if before_png_bytes and after_png_bytes:
        b_path = out_p / "02_routing_before_v2.png"
        a_path = out_p / "02_routing_after_v3.png"
        b_path.write_bytes(before_png_bytes)
        a_path.write_bytes(after_png_bytes)

        im_b = Image.open(b_path).convert("RGB")
        im_a = Image.open(a_path).convert("RGB")
        tw = 960
        th = int(round(tw * (im_b.height / max(1, im_b.width))))
        pad = 24
        cap_h = 34
        sheet = Image.new("RGB", (pad * 3 + tw * 2, pad * 2 + th + cap_h), (241, 245, 249))
        draw = ImageDraw.Draw(sheet)
        for col, (cap, im) in enumerate([("BEFORE | V2 Standard Routing", im_b), ("AFTER | V3 ELK Merged + Obstacle Bypass", im_a)]):
            x = pad + col * (tw + pad)
            y = pad
            draw.rectangle([x - 2, y - 2, x + tw + 2, y + th + cap_h + 2], fill=(255, 255, 255), outline=(203, 213, 225), width=2)
            sheet.paste(im.resize((tw, th), Image.Resampling.LANCZOS), (x, y))
            draw.text((x + 12, y + th + 9), cap, fill=(15, 23, 42))
        cmp_png_p = out_p / "02_routing_before_vs_after.png"
        sheet.save(cmp_png_p, format="PNG")

    # Summary Table
    table = Table(title="Diagram V3 Live Demo Pack Generated")
    table.add_column("Artifact", style="bold cyan")
    table.add_column("Path", style="green")
    table.add_column("Details", style="white")

    table.add_row("JSON Schema", str(schema_p), "Draft-2020-12 VS Code IntelliSense")
    table.add_row("Demo 1 YAML", str(morph_yaml_p), f"{len(morph_res.frames)} states (Baseline + 3 Scenarios)")
    table.add_row(
        "Demo 1 Morph PPTX",
        str(morph_res.pptx_path),
        f"{morph_res.morph_slides_injected} Morph slides, {morph_res.morph_named_shapes} `!!` shapes",
    )
    if morph_res.storyboard_path:
        table.add_row("Demo 1 Storyboard", str(morph_res.storyboard_path), "2x2 visual walkthrough PNG")
    table.add_row("Demo 2 Routing PPTX", str(cmp_pptx_p), "2 slides: Before (V2) vs After (V3)")
    if cmp_png_p:
        table.add_row(
            "Demo 2 Compare PNG",
            str(cmp_png_p),
            f"{after_metrics.merged_groups} merged trunks ({after_metrics.merged_edges} edges), {after_metrics.obstacles_bypassed} obstacle bypassed",
        )
    console.print(table)


@diagram_v3_app.command("color-demo")
def build_color_demo_cmd(
    output_dir: str = typer.Option("output/demo_diagram_v3", "--output", "-o", help="Output folder for Color-Grammar showcase"),
) -> None:
    """Generate an 8-slide live comparison deck: 2 BEFORE (rainbow) + 2 AFTER (disciplined grammar) + 4 Official Themes."""
    from src.ppt_engine.diagram_v2.pptx_compiler import (
        _atomic_save_presentation,
        _canvas_dimensions_in,
        _svg_to_png_bytes,
    )
    from src.ppt_engine.diagram_v2.svg_compiler import SVGCompiler
    from src.ppt_engine.diagram_v3.color_grammar import apply_color_grammar
    from src.ppt_engine.diagram_v3.connector_upgrade import EditableConnectorPPTXCompiler
    from src.ppt_engine.diagram_v3.demo_specs import MORPH_WALKTHROUGH_YAML, ROUTING_SHOWCASE_YAML
    from src.ppt_engine.diagram_v3.edge_router import route_edges_v3
    from src.ppt_engine.diagram_v3.morph_compiler import _build_storyboard_sheet, load_v3_spec
    from src.ppt_engine.diagram_v3.scenario_engine import _extract_base_diagram_spec
    import yaml

    out_p = Path(output_dir)
    out_p.mkdir(parents=True, exist_ok=True)
    frames_dir = out_p / "03_color_frames"
    frames_dir.mkdir(parents=True, exist_ok=True)

    routing_v3 = load_v3_spec(yaml.safe_load(ROUTING_SHOWCASE_YAML))
    lakehouse_v3 = load_v3_spec(yaml.safe_load(MORPH_WALKTHROUGH_YAML))
    base_routing = _extract_base_diagram_spec(routing_v3)
    base_lakehouse = _extract_base_diagram_spec(lakehouse_v3)

    # 8-slide curated progression: 2 BEFORE -> 2 AFTER -> 4 OFFICIAL THEMES
    slide_recipes = [
        (
            "01_before_rainbow_dense",
            base_routing,
            "metrodata",
            "legacy",
            False,
            "BEFORE #1 (Old Rainbow Palette): 6 Unrestrained Hues + Semantic Clash",
            "Notice how Red means BOTH healthy Compliance Vault AND Direct Bypass alert; every box competes for attention",
        ),
        (
            "02_before_rainbow_lakehouse",
            base_lakehouse,
            "metrodata",
            "legacy",
            False,
            "BEFORE #2 (Old Rainbow Palette): Multi-Zone Lakehouse Without Hierarchy",
            "Blue, Purple, Amber, Cyan, and Slate borders fight across 3 zones — nothing guides the executive eye",
        ),
        (
            "03_after_executive_metrodata",
            base_routing,
            "metrodata",
            "executive",
            True,
            "AFTER #1 (Executive 60-30-10 | Metrodata Theme): Instant Focal Hierarchy",
            "60% white canvas, 30% cool-slate structure, 10% Metrodata Blue focal hub, Crimson strictly reserved for bypass risk",
        ),
        (
            "04_after_c4_lakehouse",
            base_lakehouse,
            "metrodata",
            "c4_tiered",
            True,
            "AFTER #2 (C4 Tiered Standard | Metrodata Theme): Clear Architectural Layers",
            "Receded grey external sources -> crisp Brand Core Platform -> calm slate storage & subtle neutral trust zones",
        ),
        (
            "05_theme_mckinsey_navy",
            base_routing,
            "mckinsey_navy",
            "executive",
            True,
            "OFFICIAL THEME: mckinsey_navy (Executive 60-30-10 Boardroom Palette)",
            "Deep Boardroom Navy #051C2C + Electric Cobalt focal accent + Muted Rust alert — zero manual hex edits",
        ),
        (
            "06_theme_bcg_forest",
            base_lakehouse,
            "bcg_forest",
            "c4_tiered",
            True,
            "OFFICIAL THEME: bcg_forest (Strategy Consulting Forest Teal Palette)",
            "Deep Forest Teal #034641 + Emerald Core Platform tier + restrained neutral boundaries & auto-legend",
        ),
        (
            "07_theme_snowblue",
            base_routing,
            "snowblue",
            "executive",
            True,
            "OFFICIAL THEME: snowblue (Crisp Cloud Cobalt Corporate Palette)",
            "Existing official snowblue preset elevated with 60-30-10 restraint, ELK routing, and editable glued arrows",
        ),
        (
            "08_theme_okabe_cud",
            base_routing,
            "okabe_cud",
            "categorical_cud",
            True,
            "OFFICIAL THEME: okabe_cud (Colorblind-Safe Categorical — Okabe-Ito CUD)",
            "When 4-5 distinct categories are genuinely needed: scientifically validated Protanopia/Deuteranopia-safe hues",
        ),
    ]

    w_in, h_in = _canvas_dimensions_in(base_routing)
    prs = Presentation()
    prs.slide_width = Inches(w_in)
    prs.slide_height = Inches(h_in)

    png_items = []
    for idx, (slug, raw_spec, theme_name, mode, show_leg, title, subtitle) in enumerate(slide_recipes, start=1):
        sp = raw_spec.model_copy(deep=True)
        sp.theme = theme_name
        sp.header.action_title = title
        sp.header.subtitle = subtitle
        styled = apply_color_grammar(sp, mode=mode, show_legend=show_leg)
        routed, _ = route_edges_v3(styled, routing_v3.routing)

        slide = prs.slides.add_slide(prs.slide_layouts[6])
        EditableConnectorPPTXCompiler(routed).compile_slide(slide)

        svg_p = frames_dir / f"{slug}.svg"
        svg_p.write_text(SVGCompiler(routed).compile_svg(), encoding="utf-8")
        png_bytes = _svg_to_png_bytes(svg_p)
        if png_bytes:
            png_p = frames_dir / f"{slug}.png"
            png_p.write_bytes(png_bytes)
            png_items.append((f"Slide {idx}/8  |  {theme_name} ({mode})", png_p))

    pptx_p = _atomic_save_presentation(prs, out_p / "03_color_grammar_showcase.pptx")
    sheet_p = _build_storyboard_sheet(png_items, out_p / "03_color_grammar_showcase.png", cols=2)

    table = Table(title="Color-Grammar & Official Themes Showcase Generated")
    table.add_column("Artifact", style="bold cyan")
    table.add_column("Path", style="green")
    table.add_column("Details", style="white")
    table.add_row("8-Slide PPTX", str(pptx_p), "2 BEFORE + 2 AFTER + 4 Official Themes (100% editable arrows)")
    if sheet_p:
        table.add_row("Contact Sheet PNG", str(sheet_p), "2x4 visual overview of all 8 slides")
    console.print(table)


@diagram_v3_app.command("spotlight-demo")
def build_spotlight_demo_cmd(
    output_dir: str = typer.Option("output/demo_diagram_v3", "--output", "-o", help="Output folder for Spotlight walkthrough demo"),
) -> None:
    """Generate a 2-slide side-by-side comparison of Grey-Out (`dim`) vs. Black-Out Spotlight (`scrim`) walkthrough modes."""
    import yaml
    from src.ppt_engine.diagram_v3.demo_specs import MORPH_WALKTHROUGH_YAML
    from src.ppt_engine.diagram_v3.models import DiagramV3Spec, HeaderOverride, NodeOverride, ScenarioSpec, TransitionConfig
    from src.ppt_engine.diagram_v3.morph_compiler import compile_diagram_v3

    raw = yaml.safe_load(MORPH_WALKTHROUGH_YAML)
    raw["id"] = "04_spotlight_walkthrough"
    raw["include_base_slide"] = False
    raw["color_mode"] = "executive"
    raw["legend_position"] = "header_strip"
    raw["default_transition"] = TransitionConfig(type="none").model_dump()
    raw["scenarios"] = [
        ScenarioSpec(
            id="dim_grey_out",
            label="Grey-Out Mode (dim)",
            dim_others=True,
            focus_style="dim",
            focus_nodes=["stream_proc", "db_primary"],
            focus_flows=["f_proc_primary"],
            header=HeaderOverride(
                action_title="Focus Style A (Grey-Out Mode): Best for Print & PDF Read-Aheads",
                subtitle="Unfocused cards soften to muted slate while Stream Processor -> Primary Lakehouse stay vivid",
            ),
            nodes={"stream_proc": NodeOverride(highlight=True), "db_primary": NodeOverride(highlight=True)},
        ).model_dump(),
        ScenarioSpec(
            id="blackout_scrim",
            label="Black-Out Spotlight (scrim)",
            dim_others=True,
            focus_style="scrim",
            scrim_opacity=0.52,
            focus_nodes=["stream_proc", "db_primary"],
            focus_flows=["f_proc_primary"],
            header=HeaderOverride(
                action_title="Focus Style B (Black-Out Spotlight): Best for Live Projector Walkthroughs",
                subtitle="Full-bleed dark scrim veils the entire slide while focused nodes & flow pop above in Z-order",
            ),
            nodes={"stream_proc": NodeOverride(highlight=True), "db_primary": NodeOverride(highlight=True)},
        ).model_dump(),
    ]

    v3_spec = DiagramV3Spec.model_validate(raw)
    res = compile_diagram_v3(
        v3_spec,
        output_dir,
        export_pptx=True,
        export_svg=True,
        export_png=True,
        export_storyboard=True,
        stem="04_spotlight_compare",
    )
    rprint(f"[green]Spotlight PPTX:[/green] {res.pptx_path}")
    if res.storyboard_path:
        rprint(f"[green]Spotlight Compare PNG:[/green] {res.storyboard_path}")
