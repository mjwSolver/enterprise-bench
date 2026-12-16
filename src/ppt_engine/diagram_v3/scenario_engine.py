"""
Diagram Engine V3 (Sandbox) - Scenario State Resolution Engine
==============================================================
Expands a DiagramV3Spec (base topology + declarative scenario overlays) into an
ordered sequence of fully resolved DiagramSpec frames ready for compilation.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Dict, List, Optional, Set, Tuple

from src.ppt_engine.diagram_v2.models import (
    BadgeSpec,
    DIAGNOSTIC_ROLE_PALETTES,
    DiagramSpec,
    FlowSpec,
    NodeSpec,
)
from src.ppt_engine.diagram_v3.edge_router import RoutingMetrics, route_edges_v3
from src.ppt_engine.diagram_v3.models import (
    ContainerOverride,
    DiagramV3Spec,
    FlowOverride,
    NodeOverride,
    ScenarioSpec,
    TransitionConfig,
)

# Muted slate styling applied when dim=True or dim_others=True
_DIM_STROKE = "#CBD5E1"
_DIM_FILL = "#F8FAFC"
_DIM_TEXT = "#94A3B8"
_DIM_LABEL_BG = "#F8FAFC"


@dataclass
class SpotlightOverlay:
    """Metadata for Full-Bleed Black-out Spotlight Scrim rendering (Z-order veil over everything inactive)."""

    active_nodes: Set[str]
    active_flows: Set[str]
    active_badges: Set[str] = field(default_factory=set)
    opacity: float = 0.52
    scrim_hex: str = "#0F172A"
    top_y_in: float = 0.0


@dataclass
class CompiledScenarioFrame:
    """One resolved frame in a multi-state Morph architecture sequence."""

    index: int
    total: int
    id: str
    label: str
    spec: DiagramSpec
    transition: TransitionConfig
    notes: Optional[str]
    routing_metrics: RoutingMetrics
    spotlight: Optional[SpotlightOverlay] = None


def _flow_key(flow: FlowSpec, idx: int) -> str:
    if flow.id:
        return flow.id
    if flow.source and flow.target:
        return f"{flow.source}->{flow.target}"
    return f"flow_{idx}"


def _extract_base_diagram_spec(v3_spec: DiagramV3Spec) -> DiagramSpec:
    """Converts a DiagramV3Spec into a pure V2 DiagramSpec deep copy."""
    payload = v3_spec.model_dump(
        exclude={
            "routing",
            "default_transition",
            "include_base_slide",
            "base_label",
            "base_notes",
            "step_badge",
            "scenarios",
        }
    )
    return DiagramSpec.model_validate(payload)


def _apply_node_override(node_dict: Dict, ov: NodeOverride) -> Dict:
    out = dict(node_dict)
    if ov.title is not None:
        out["title"] = ov.title
    if ov.subtitle is not None:
        out["subtitle"] = ov.subtitle
    if ov.kicker is not None:
        out["kicker"] = ov.kicker
    if ov.bullets is not None:
        out["bullets"] = list(ov.bullets)

    if ov.role is not None:
        out["role"] = ov.role
        pal = DIAGNOSTIC_ROLE_PALETTES.get(ov.role.lower())
        if pal:
            out["stroke_hex"] = pal["stroke"]
            out["fill_hex"] = pal["fill"]

    if ov.stroke_hex is not None:
        out["stroke_hex"] = ov.stroke_hex
    if ov.fill_hex is not None:
        out["fill_hex"] = ov.fill_hex
    if ov.title_color is not None:
        out["title_color"] = ov.title_color
    if ov.subtitle_color is not None:
        out["subtitle_color"] = ov.subtitle_color
    if ov.stroke_width is not None:
        out["stroke_width"] = ov.stroke_width
    if ov.dashed is not None:
        out["dashed"] = ov.dashed
    if ov.dash_pattern is not None:
        out["dash_pattern"] = ov.dash_pattern

    if ov.x is not None:
        out["x"] = ov.x
    if ov.y is not None:
        out["y"] = ov.y
    if ov.w is not None:
        out["w"] = ov.w
    if ov.h is not None:
        out["h"] = ov.h

    if ov.dx and out.get("x") is not None:
        out["x"] = round(float(out["x"]) + float(ov.dx), 4)
    if ov.dy and out.get("y") is not None:
        out["y"] = round(float(out["y"]) + float(ov.dy), 4)
    # Clear box if explicit x/y/w/h/dx/dy changed so validator doesn't overwrite
    if any(v is not None for v in (ov.x, ov.y, ov.w, ov.h)) or ov.dx or ov.dy:
        out["box"] = None

    if ov.highlight:
        out["stroke_width"] = max(float(out.get("stroke_width") or 2.0), 3.2)

    if ov.dim:
        out["role"] = None
        out["stroke_hex"] = _DIM_STROKE
        out["fill_hex"] = _DIM_FILL
        out["title_color"] = _DIM_TEXT
        out["subtitle_color"] = _DIM_TEXT
        out["icon_color"] = _DIM_TEXT
        out["stroke_width"] = min(float(out.get("stroke_width") or 1.5), 1.5)

    return out


def _apply_container_override(c_dict: Dict, ov: ContainerOverride) -> Dict:
    out = dict(c_dict)
    if ov.label is not None:
        out["label"] = ov.label
    if ov.tag_badge is not None:
        out["tag_badge"] = ov.tag_badge
    if ov.tag_bg_hex is not None:
        out["tag_bg_hex"] = ov.tag_bg_hex
    if ov.tag_text_hex is not None:
        out["tag_text_hex"] = ov.tag_text_hex
    if ov.border_hex is not None:
        out["border_hex"] = ov.border_hex
    if ov.fill_hex is not None:
        out["fill_hex"] = ov.fill_hex
    if ov.stroke_width is not None:
        out["stroke_width"] = ov.stroke_width
    if ov.dashed is not None:
        out["dashed"] = ov.dashed
    if ov.x is not None:
        out["x"] = ov.x
    if ov.y is not None:
        out["y"] = ov.y
    if ov.w is not None:
        out["w"] = ov.w
    if ov.h is not None:
        out["h"] = ov.h
    if ov.dx and out.get("x") is not None:
        out["x"] = round(float(out["x"]) + float(ov.dx), 4)
    if ov.dy and out.get("y") is not None:
        out["y"] = round(float(out["y"]) + float(ov.dy), 4)
    if any(v is not None for v in (ov.x, ov.y, ov.w, ov.h)) or ov.dx or ov.dy:
        out["box"] = None

    if ov.highlight:
        out["stroke_width"] = max(float(out.get("stroke_width") or 2.0), 2.8)
    if ov.dim:
        out["border_hex"] = _DIM_STROKE
        out["fill_hex"] = _DIM_FILL
        out["font_color"] = _DIM_TEXT
    return out


def _apply_flow_override(f_dict: Dict, ov: FlowOverride) -> Dict:
    out = dict(f_dict)
    if ov.label is not None:
        out["label"] = ov.label
    if ov.source is not None:
        out["source"] = ov.source
        out["points"] = []  # Re-route cleanly when endpoint changes
    if ov.target is not None:
        out["target"] = ov.target
        out["points"] = []
    if ov.source_port is not None:
        out["source_port"] = ov.source_port
        out["points"] = []
    if ov.target_port is not None:
        out["target_port"] = ov.target_port
        out["points"] = []

    if ov.role is not None:
        out["role"] = ov.role
        pal = DIAGNOSTIC_ROLE_PALETTES.get(ov.role.lower())
        if pal:
            out["stroke_hex"] = pal["stroke"]
            out["label_bg_hex"] = pal["kicker_bg"]
            out["label_text_hex"] = pal["text"]
            out["label_border_hex"] = pal["stroke"]

    if ov.stroke_hex is not None:
        out["stroke_hex"] = ov.stroke_hex
        out["label_border_hex"] = ov.stroke_hex
    if ov.stroke_width is not None:
        out["stroke_width"] = ov.stroke_width
    if ov.dashed is not None:
        out["dashed"] = ov.dashed
    if ov.dash_pattern is not None:
        out["dash_pattern"] = ov.dash_pattern

    if ov.highlight:
        out["stroke_width"] = max(float(out.get("stroke_width") or 2.5), 3.4)
    if ov.dim:
        out["role"] = None
        out["stroke_hex"] = _DIM_STROKE
        out["stroke_width"] = min(float(out.get("stroke_width") or 1.6), 1.6)
        out["label_bg_hex"] = _DIM_LABEL_BG
        out["label_text_hex"] = _DIM_TEXT
        out["label_border_hex"] = _DIM_STROKE
    return out


def _stamp_step_badge(spec: DiagramSpec, step_idx: int, total_steps: int, step_label: str) -> None:
    """Adds a subtle, consistent top-right step indicator badge anchored to the declared canvas."""
    if total_steps <= 1:
        return
    from src.ppt_engine.diagram_v2.geometry import GeometryNormalizer

    # Remove any prior auto step badge id
    spec.badges = [b for b in spec.badges if b.id != "v3_step_indicator"]
    text = f"STEP {step_idx} / {total_steps}  |  {step_label.upper()}"
    norm = GeometryNormalizer(
        canvas_width=spec.canvas.width,
        canvas_height=spec.canvas.height,
        canvas_unit=spec.canvas.unit,
    )
    canvas_w_in = norm.canvas_width * norm.scale_to_in_x
    inv_x = 1.0 / (norm.scale_to_in_x or 1.0)
    inv_y = 1.0 / (norm.scale_to_in_y or 1.0)

    bw_in = min(3.8, max(1.9, len(text) * 0.068 + 0.35))
    bx_in = max(0.45, canvas_w_in - bw_in - 0.45)
    by_in = 0.28
    bh_in = 0.30
    spec.badges.append(
        BadgeSpec(
            id="v3_step_indicator",
            x=round(bx_in * inv_x, 3),
            y=round(by_in * inv_y, 3),
            w=round(bw_in * inv_x, 3),
            h=round(bh_in * inv_y, 3),
            text=text,
            bg_hex="#EFF6FF",
            text_hex="#1D4ED8",
            border_hex="#BFDBFE",
            font_pt=8.5,
        )
    )


def _apply_scenario_to_base(
    base_spec: DiagramSpec,
    scenario: ScenarioSpec,
) -> Tuple[DiagramSpec, Optional[SpotlightOverlay]]:
    """Applies one ScenarioSpec overlay onto a base DiagramSpec without mutating base_spec."""
    data = base_spec.model_dump()

    # 1. Header overrides
    if scenario.header is not None:
        if scenario.header.action_title is not None:
            data["header"]["action_title"] = scenario.header.action_title
        if scenario.header.subtitle is not None:
            data["header"]["subtitle"] = scenario.header.subtitle
        if scenario.header.tracker is not None:
            data["header"]["tracker"] = scenario.header.tracker

    # Active/focused sets when dim_others=True
    active_nodes: Set[str] = (
        set(scenario.focus_nodes)
        | set(scenario.nodes.keys())
        | {n.id for n in scenario.add_nodes}
    )
    active_flows: Set[str] = (
        set(scenario.focus_flows)
        | set(scenario.flows.keys())
        | {_flow_key(f, i) for i, f in enumerate(scenario.add_flows)}
    )
    use_scrim = bool(scenario.dim_others and scenario.focus_style == "scrim")
    use_dim = bool(scenario.dim_others and scenario.focus_style == "dim")

    # 2. Containers
    remove_c = set(scenario.remove_containers)
    new_containers: List[Dict] = []
    for c_dict in data.get("containers", []):
        cid = c_dict.get("id")
        if cid in remove_c:
            continue
        if cid in scenario.containers:
            c_dict = _apply_container_override(c_dict, scenario.containers[cid])
        new_containers.append(c_dict)
    for add_c in scenario.add_containers:
        new_containers.append(add_c.model_dump())
    data["containers"] = new_containers

    # 3. Nodes
    remove_n = set(scenario.remove_nodes)
    new_nodes: List[Dict] = []
    for n_dict in data.get("nodes", []):
        nid = n_dict.get("id")
        if nid in remove_n:
            continue
        if nid in scenario.nodes:
            n_dict = _apply_node_override(n_dict, scenario.nodes[nid])
        elif use_dim and nid not in active_nodes:
            n_dict = _apply_node_override(n_dict, NodeOverride(dim=True))
        new_nodes.append(n_dict)
    for add_n in scenario.add_nodes:
        new_nodes.append(add_n.model_dump())
    data["nodes"] = new_nodes

    surviving_ids = {n["id"] for n in new_nodes} | {c["id"] for c in new_containers}

    # 4. Flows (auto-prune flows whose endpoints were removed)
    remove_f = set(scenario.remove_flows)
    new_flows: List[Dict] = []
    for idx, f_dict in enumerate(data.get("flows", [])):
        fid = f_dict.get("id") or (
            f"{f_dict.get('source')}->{f_dict.get('target')}"
            if f_dict.get("source") and f_dict.get("target")
            else f"flow_{idx}"
        )
        if fid in remove_f:
            continue
        # Ensure stable ID so Morph can track persistent flows cleanly
        if not f_dict.get("id"):
            f_dict["id"] = fid
        if fid in scenario.flows:
            f_dict = _apply_flow_override(f_dict, scenario.flows[fid])
        elif use_dim and fid not in active_flows:
            f_dict = _apply_flow_override(f_dict, FlowOverride(dim=True))
        src = f_dict.get("source")
        tgt = f_dict.get("target")
        if (src and src not in surviving_ids) or (tgt and tgt not in surviving_ids):
            continue
        new_flows.append(f_dict)
    for add_f in scenario.add_flows:
        new_flows.append(add_f.model_dump())
    data["flows"] = new_flows

    # 5. Badges
    remove_b = set(scenario.remove_badges)
    new_badges: List[Dict] = [
        b_dict for b_dict in data.get("badges", []) if b_dict.get("id") not in remove_b
    ]
    for add_b in scenario.add_badges:
        new_badges.append(add_b.model_dump())
    data["badges"] = new_badges

    active_badges: Set[str] = {add_b.id for add_b in scenario.add_badges if add_b.id}
    spotlight = (
        SpotlightOverlay(
            active_nodes=active_nodes,
            active_flows=active_flows,
            active_badges=active_badges,
            opacity=scenario.scrim_opacity,
            scrim_hex=scenario.scrim_hex,
        )
        if use_scrim
        else None
    )
    return DiagramSpec.model_validate(data), spotlight


def resolve_scenarios(v3_spec: DiagramV3Spec) -> List[CompiledScenarioFrame]:
    """
    Expands a DiagramV3Spec into routed DiagramSpec frames (Slide 1..N).
    If auto-layout is requested (any node lacks coordinates), runs V2's layout_solver first.
    """
    base_spec = _extract_base_diagram_spec(v3_spec)
    # Assign deterministic IDs to unnamed base flows so scenario overrides & Morph match cleanly
    for idx, fl in enumerate(base_spec.flows):
        if not fl.id:
            fl.id = _flow_key(fl, idx)

    # Apply color grammar to base topology BEFORE scenario dim/alert overlays so scenario
    # status overrides (e.g. dim slate, red DR outage) are never overwritten by base styling.
    styled_base = base_spec
    if v3_spec.colorblind_safe or v3_spec.color_mode != "legacy":
        from src.ppt_engine.diagram_v3.color_grammar import apply_color_grammar

        styled_base = apply_color_grammar(
            base_spec,
            mode=v3_spec.color_mode,
            colorblind_safe=v3_spec.colorblind_safe,
            show_legend=v3_spec.show_legend,
            legend_position=v3_spec.legend_position,
            footer_clearance_in=v3_spec.footer_clearance_in,
        )

    raw_frames: List[Tuple[str, str, DiagramSpec, TransitionConfig, Optional[str], Optional[SpotlightOverlay]]] = []

    if v3_spec.include_base_slide or not v3_spec.scenarios:
        raw_frames.append(
            (
                "baseline",
                v3_spec.base_label,
                styled_base.model_copy(deep=True),
                TransitionConfig(type="none"),
                v3_spec.base_notes,
                None,
            )
        )

    for sc in v3_spec.scenarios:
        resolved, spotlight = _apply_scenario_to_base(styled_base, sc)
        trans = sc.transition or v3_spec.default_transition
        raw_frames.append((sc.id, sc.label, resolved, trans, sc.notes, spotlight))

    total = len(raw_frames)
    compiled: List[CompiledScenarioFrame] = []

    for idx, (frame_id, frame_label, frame_spec, trans, notes, spotlight) in enumerate(raw_frames, start=1):
        # Optional auto-layout if any node is missing coordinates
        if any(n.x is None or n.y is None for n in frame_spec.nodes):
            from src.ppt_engine.diagram_v2.layout_solver import solve_layout

            frame_spec = solve_layout(frame_spec)

        # Stamp clean step indicator on multi-slide decks
        if v3_spec.step_badge and total > 1:
            _stamp_step_badge(frame_spec, idx, total, frame_label)

        # Run V3 ELK-style orthogonal edge merging & obstacle-aware routing
        routed_spec, metrics = route_edges_v3(frame_spec, v3_spec.routing)

        compiled.append(
            CompiledScenarioFrame(
                index=idx,
                total=total,
                id=frame_id,
                label=frame_label,
                spec=routed_spec,
                transition=trans,
                notes=notes,
                routing_metrics=metrics,
                spotlight=spotlight,
            )
        )

    return compiled
