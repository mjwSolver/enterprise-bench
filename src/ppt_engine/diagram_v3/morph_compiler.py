"""
Diagram Engine V3 (Sandbox) - Native PowerPoint Morph & Storyboard Compiler
===========================================================================
Compiles multi-state DiagramV3Spec scenarios into:
  1. A 100% native, editable multi-slide `.pptx` presentation using PowerPoint's
     OOXML Morph transition (`p159:morph` with `<p:fade/>` fallback) and `!!`
     shape identity locking across slides.
  2. Per-state vector SVG + high-DPI PNG frames and a single visual storyboard
     contact sheet for instant headless review.
"""

from __future__ import annotations

import io
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, List, Optional, Tuple, Union

from lxml import etree
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.oxml import parse_xml
from pptx.util import Inches
import yaml

from src.ppt_engine.diagram_v2.pptx_compiler import (
    _atomic_save_presentation,
    _canvas_dimensions_in,
    _svg_to_png_bytes,
)
from src.ppt_engine.diagram_v2.svg_compiler import SVGCompiler
from src.ppt_engine.diagram_v3.connector_upgrade import EditableConnectorPPTXCompiler
from src.ppt_engine.diagram_v3.models import DiagramV3Spec, TransitionConfig
from src.ppt_engine.diagram_v3.scenario_engine import CompiledScenarioFrame, SpotlightOverlay, resolve_scenarios

_P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
_MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
_P14_NS = "http://schemas.microsoft.com/office/powerpoint/2010/main"
_P159_NS = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"

# Semantic prefixes emitted by V2 PPTXCompiler that participate in Morph identity tracking
_MORPHABLE_PREFIXES = (
    "node:",
    "container:",
    "badge:",
    "bullet_list:",
    "header:",
    "flow:",
)


@dataclass
class MorphCompileResult:
    """Artifacts and telemetry produced by Diagram Engine V3 compilation."""

    spec: DiagramV3Spec
    frames: List[CompiledScenarioFrame]
    pptx_path: Optional[Path] = None
    svg_paths: List[Path] = field(default_factory=list)
    png_paths: List[Path] = field(default_factory=list)
    storyboard_path: Optional[Path] = None
    morph_slides_injected: int = 0
    morph_named_shapes: int = 0


def load_v3_spec(spec_source: Union[str, Path, dict, DiagramV3Spec]) -> DiagramV3Spec:
    """Loads and validates a DiagramV3Spec from a YAML path, dict, or existing instance."""
    if isinstance(spec_source, DiagramV3Spec):
        return spec_source
    if isinstance(spec_source, dict):
        return DiagramV3Spec.model_validate(spec_source)
    path = Path(spec_source)
    if not path.exists():
        raise FileNotFoundError(f"Diagram V3 spec not found: {path}")
    data = yaml.safe_load(path.read_text(encoding="utf-8"))
    if not isinstance(data, dict):
        raise ValueError(f"Invalid Diagram V3 YAML in {path}: expected top-level mapping.")
    return DiagramV3Spec.model_validate(data)


def apply_morph_shape_names(slide: Any) -> int:
    """
    Prefixes semantic shape `cNvPr/@name` attributes with `!!` so PowerPoint's
    Morph engine tracks matching objects smoothly across consecutive slides.
    """
    renamed = 0
    for shape in slide.shapes:
        name = getattr(shape, "name", None) or ""
        if not name or name.startswith("!!"):
            continue
        if any(name.startswith(pref) for pref in _MORPHABLE_PREFIXES):
            shape.name = f"!!{name}"
            renamed += 1
    return renamed


def inject_slide_transition(slide: Any, transition: TransitionConfig) -> bool:
    """
    Injects ECMA-376 schema-ordered OOXML transition XML into a PowerPoint slide.
    Places `<mc:AlternateContent>` (or `<p:transition>`) strictly after `<p:clrMapOvr>`
    or `<p:cSld>` and before `<p:timing>` / `<p:extLst>` so PowerPoint opens cleanly.
    """
    if transition.type == "none":
        return False

    sld_el = slide.element
    # Remove any existing transition / AlternateContent transition blocks
    for child in list(sld_el):
        tag = etree.QName(child).localname
        if tag == "transition":
            sld_el.remove(child)
        elif tag == "AlternateContent" and child.find(f".//{{{_P_NS}}}transition") is not None:
            sld_el.remove(child)

    dur_attr = f' p14:dur="{int(transition.duration_ms)}"' if transition.duration_ms else ""
    if transition.type == "morph":
        xml_str = (
            f'<mc:AlternateContent xmlns:mc="{_MC_NS}">'
            f'  <mc:Choice xmlns:p159="{_P159_NS}" Requires="p159">'
            f'    <p:transition xmlns:p="{_P_NS}" xmlns:p14="{_P14_NS}" spd="{transition.speed}"{dur_attr}>'
            f'      <p159:morph option="{transition.morph_option}"/>'
            f"    </p:transition>"
            f"  </mc:Choice>"
            f"  <mc:Fallback>"
            f'    <p:transition xmlns:p="{_P_NS}" xmlns:p14="{_P14_NS}" spd="{transition.speed}"{dur_attr}>'
            f"      <p:fade/>"
            f"    </p:transition>"
            f"  </mc:Fallback>"
            f"</mc:AlternateContent>"
        )
    else:
        xml_str = (
            f'<p:transition xmlns:p="{_P_NS}" xmlns:p14="{_P14_NS}" spd="{transition.speed}"{dur_attr}>'
            f"  <p:fade/>"
            f"</p:transition>"
        )

    trans_el = parse_xml(xml_str)

    # ECMA-376 CT_Slide order: cSld, clrMapOvr, transition, timing, extLst
    insert_idx = len(sld_el)
    for idx, child in enumerate(sld_el):
        local = etree.QName(child).localname
        if local in ("timing", "extLst"):
            insert_idx = idx
            break
    sld_el.insert(insert_idx, trans_el)
    return True


def _build_storyboard_sheet(
    png_items: List[Tuple[str, Path]],
    output_path: Path,
    cols: int = 2,
) -> Optional[Path]:
    """Composes a clean 2xN contact sheet PNG so reviewers can inspect all states at a glance."""
    if not png_items:
        return None
    opened: List[Tuple[str, Image.Image]] = []
    for caption, p in png_items:
        if p.exists():
            im = Image.open(p).convert("RGB")
            opened.append((caption, im))
    if not opened:
        return None

    thumb_w = 960
    thumb_h = int(round(thumb_w * (opened[0][1].height / max(1, opened[0][1].width))))
    pad = 28
    caption_h = 34
    eff_cols = min(cols, len(opened))
    rows = (len(opened) + eff_cols - 1) // eff_cols

    sheet_w = pad + eff_cols * (thumb_w + pad)
    sheet_h = pad + rows * (thumb_h + caption_h + pad)
    canvas = Image.new("RGB", (sheet_w, sheet_h), (241, 245, 249))
    draw = ImageDraw.Draw(canvas)

    for idx, (caption, im) in enumerate(opened):
        r = idx // eff_cols
        c = idx % eff_cols
        x = pad + c * (thumb_w + pad)
        y = pad + r * (thumb_h + caption_h + pad)
        # Subtle card border
        draw.rectangle([x - 2, y - 2, x + thumb_w + 2, y + thumb_h + caption_h + 2], fill=(255, 255, 255), outline=(203, 213, 225), width=2)
        resized = im.resize((thumb_w, thumb_h), Image.Resampling.LANCZOS)
        canvas.paste(resized, (x, y))
        draw.text((x + 12, y + thumb_h + 9), caption, fill=(15, 23, 42))

    output_path.parent.mkdir(parents=True, exist_ok=True)
    canvas.save(output_path, format="PNG")
    return output_path


def compile_frame_svg(frame: CompiledScenarioFrame) -> str:
    """
    Compiles a scenario frame into SVG. When `frame.spotlight` (`focus_style='scrim'`)
    is active, injects the translucent dark scrim veil cleanly between inactive context
    and spotlighted foreground elements so SVG/PNG previews match PowerPoint 1:1.
    """
    if frame.spotlight is None:
        return SVGCompiler(frame.spec).compile_svg()

    sp = frame.spec
    spot = frame.spotlight
    compiler = SVGCompiler(sp)
    canvas_box = compiler.norm.to_pixels(0, 0, sp.canvas.width, sp.canvas.height)
    cw = int(round(canvas_box.w))
    ch = int(round(canvas_box.h))

    for f in sp.flows:
        if f.stroke_hex:
            compiler._used_colors.add(f.stroke_hex)

    # Pre-populate node & container boxes in pixel space so flows resolve cleanly
    for c in sp.containers:
        compiler._container_boxes[c.id] = compiler.norm.to_pixels(c.x, c.y, c.w, c.h)
    for n in sp.nodes:
        nh = n.h if n.h is not None else (1.2 if sp.canvas.unit == "in" else 100.0)
        compiler._node_boxes[n.id] = compiler.norm.to_pixels(n.x, n.y, n.w, nh)

    def _fid(fl, i: int) -> str:
        return fl.id or (f"{fl.source}->{fl.target}" if fl.source and fl.target else f"flow_{i}")

    parts: List[str] = [
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {cw} {ch}" width="{cw}" height="{ch}">',
        compiler._render_defs(),
        compiler._render_canvas_background(cw, ch),
    ]

    active_badges = set(getattr(spot, "active_badges", set()) or set())

    # Z-Layer 1: Veiled full-slide background context (including header, legend, inactive nodes/flows)
    if sp.header.show:
        parts.append(compiler._render_header())
    for c in sp.containers:
        parts.append(compiler._render_container(c))
    for n in sp.nodes:
        if n.id not in spot.active_nodes:
            parts.append(compiler._render_node(n))
    for bl in sp.bullet_lists:
        parts.append(compiler._render_bullet_list(bl))
    for i, fl in enumerate(sp.flows):
        if _fid(fl, i) not in spot.active_flows:
            parts.append(compiler._render_flow(fl))
    for b in sp.badges:
        if (b.id or "") not in active_badges:
            parts.append(compiler._render_badge(b))

    # Z-Layer 2: Full-Bleed Translucent Dark Spotlight Scrim
    top_y_px = round(spot.top_y_in * (ch / max(0.1, sp.canvas.height if sp.canvas.unit == "in" else 7.5)), 1)
    parts.append(
        f'  <!-- Spotlight Scrim Veil -->\n'
        f'  <rect x="0" y="{top_y_px:.1f}" width="{cw}" height="{max(10.0, ch - top_y_px):.1f}" '
        f'fill="{spot.scrim_hex}" fill-opacity="{spot.opacity:.2f}"/>'
    )

    # Z-Layer 3: Spotlighted Foreground (Focused Nodes, Focused Flows, Callout Badges)
    for n in sp.nodes:
        if n.id in spot.active_nodes:
            parts.append(compiler._render_node(n))
    for i, fl in enumerate(sp.flows):
        if _fid(fl, i) in spot.active_flows:
            parts.append(compiler._render_flow(fl))
    for b in sp.badges:
        if (b.id or "") in active_badges:
            parts.append(compiler._render_badge(b))

    parts.append("</svg>")
    return "\n".join(parts)


def compile_diagram_v3(
    spec_source: Union[str, Path, dict, DiagramV3Spec],
    output_dir: Union[str, Path],
    *,
    export_pptx: bool = True,
    export_svg: bool = True,
    export_png: bool = True,
    export_storyboard: bool = True,
    stem: Optional[str] = None,
) -> MorphCompileResult:
    """
    Compiles a DiagramV3Spec into a Morph-animated `.pptx` deck plus optional
    per-state SVG/PNG storyboards for headless verification.
    """
    v3_spec = load_v3_spec(spec_source)
    frames = resolve_scenarios(v3_spec)
    out_dir = Path(output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    base_stem = stem or v3_spec.id or "diagram_v3"

    result = MorphCompileResult(spec=v3_spec, frames=frames)

    # 1. Multi-slide Native PPTX with PowerPoint Morph transitions
    if export_pptx and frames:
        w_in, h_in = _canvas_dimensions_in(frames[0].spec)
        prs = Presentation()
        prs.slide_width = Inches(w_in)
        prs.slide_height = Inches(h_in)

        for idx, frame in enumerate(frames):
            slide = prs.slides.add_slide(prs.slide_layouts[6])
            EditableConnectorPPTXCompiler(frame.spec).compile_slide(slide, spotlight=frame.spotlight)
            result.morph_named_shapes += apply_morph_shape_names(slide)

            # Inject transition on slides 2..N (or any slide with explicit transition)
            if idx > 0 and inject_slide_transition(slide, frame.transition):
                result.morph_slides_injected += 1

            # Write presenter notes if provided
            if frame.notes:
                notes_slide = slide.notes_slide
                if notes_slide.notes_text_frame is not None:
                    notes_slide.notes_text_frame.text = frame.notes

        pptx_path = out_dir / f"{base_stem}_morph.pptx"
        result.pptx_path = _atomic_save_presentation(prs, pptx_path)

    # 2. Per-state SVG / PNG renders + contact sheet storyboard
    png_items: List[Tuple[str, Path]] = []
    if export_svg or export_png or export_storyboard:
        frames_dir = out_dir / f"{base_stem}_frames"
        frames_dir.mkdir(parents=True, exist_ok=True)
        for frame in frames:
            frame_stem = f"step_{frame.index:02d}_{frame.id}"
            svg_str = compile_frame_svg(frame)
            svg_p = frames_dir / f"{frame_stem}.svg"
            svg_p.write_text(svg_str, encoding="utf-8")
            if export_svg:
                result.svg_paths.append(svg_p)
            if export_png or export_storyboard:
                png_bytes = _svg_to_png_bytes(svg_p)
                if png_bytes:
                    png_p = frames_dir / f"{frame_stem}.png"
                    png_p.write_bytes(png_bytes)
                    result.png_paths.append(png_p)
                    png_items.append((f"Slide {frame.index}/{frame.total}  |  {frame.label}  [{frame.transition.type.upper()}]", png_p))
            if not export_svg and svg_p.exists():
                svg_p.unlink(missing_ok=True)

    if export_storyboard and len(png_items) >= 2:
        sheet_p = out_dir / f"{base_stem}_storyboard.png"
        result.storyboard_path = _build_storyboard_sheet(png_items, sheet_p, cols=2)

    return result
