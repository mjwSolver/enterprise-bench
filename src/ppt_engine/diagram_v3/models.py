"""
Diagram Engine V3 (Sandbox) - Declarative Models for Scenarios, Morph & Routing
===============================================================================
Cleanly extends Diagram Engine V2's DiagramSpec without modifying any V2 code.
Every valid V2 YAML spec is automatically a valid V3 spec.
"""

from __future__ import annotations

from typing import Dict, List, Literal, Optional
from pydantic import BaseModel, Field

from src.ppt_engine.diagram_v2.models import (
    BadgeSpec,
    ContainerSpec,
    DiagramSpec,
    FlowSpec,
    NodeSpec,
)


class RoutingConfig(BaseModel):
    """ELK-inspired orthogonal edge merging and obstacle-aware corridor routing."""

    algorithm: Literal["standard", "elk_orthogonal"] = Field(
        default="elk_orthogonal",
        description="Edge routing mode: 'standard' (V2 default) or 'elk_orthogonal' (V3 merged trunks + obstacle avoidance).",
    )
    merge_edges: bool = Field(
        default=True,
        description="Merge fan-in / fan-out parallel edges into shared orthogonal trunk buses (like ELK mergeEdges).",
    )
    avoid_obstacles: bool = Field(
        default=True,
        description="Detect intermediate nodes intersecting a corridor and compute collision-free orthogonal detours.",
    )
    edge_edge_spacing: float = Field(
        default=0.14,
        ge=0.04,
        le=0.60,
        description="Minimum spacing in inches between parallel unmerged edge segments sharing a corridor.",
    )
    node_clearance: float = Field(
        default=0.18,
        ge=0.05,
        le=0.75,
        description="Clearance halo in inches around bypassed obstacle nodes.",
    )
    port_spread: bool = Field(
        default=True,
        description="Spread multiple attachment points evenly along shared node ports instead of stacking arrowheads.",
    )


class TransitionConfig(BaseModel):
    """Native PowerPoint OOXML slide transition configuration (opt-in p159:morph + fade fallback)."""

    type: Literal["none", "morph", "fade"] = Field(
        default="none",
        description="Slide transition type. Defaults to 'none' (crisp static slides); set 'morph' to opt into native OOXML p159:morph.",
    )
    morph_option: Literal["byObject", "byWord", "byChar"] = Field(
        default="byObject",
        description="PowerPoint Morph granularity: byObject (architecture cards), byWord, or byChar.",
    )
    speed: Literal["slow", "med", "fast"] = Field(
        default="med",
        description="Transition speed hint ('slow', 'med', 'fast').",
    )
    duration_ms: Optional[int] = Field(
        default=850,
        ge=150,
        le=4000,
        description="Explicit transition duration in milliseconds (written to p14:dur).",
    )


class HeaderOverride(BaseModel):
    """Per-scenario header title/subtitle/tracker overrides."""

    action_title: Optional[str] = None
    subtitle: Optional[str] = None
    tracker: Optional[str] = None


class NodeOverride(BaseModel):
    """Declarative delta applied to an existing node inside a scenario."""

    title: Optional[str] = None
    subtitle: Optional[str] = None
    kicker: Optional[str] = None
    bullets: Optional[List[str]] = None
    role: Optional[str] = None
    stroke_hex: Optional[str] = None
    fill_hex: Optional[str] = None
    title_color: Optional[str] = None
    subtitle_color: Optional[str] = None
    stroke_width: Optional[float] = None
    dashed: Optional[bool] = None
    dash_pattern: Optional[str] = None
    x: Optional[float] = None
    y: Optional[float] = None
    w: Optional[float] = None
    h: Optional[float] = None
    dx: float = Field(default=0.0, description="Relative horizontal shift (glide) in canvas units.")
    dy: float = Field(default=0.0, description="Relative vertical shift (glide) in canvas units.")
    dim: bool = Field(default=False, description="Soften node to muted slate so active path pops.")
    highlight: bool = Field(default=False, description="Emphasize node with bold stroke weight.")


class ContainerOverride(BaseModel):
    """Declarative delta applied to an existing container inside a scenario."""

    label: Optional[str] = None
    tag_badge: Optional[str] = None
    tag_bg_hex: Optional[str] = None
    tag_text_hex: Optional[str] = None
    border_hex: Optional[str] = None
    fill_hex: Optional[str] = None
    stroke_width: Optional[float] = None
    dashed: Optional[bool] = None
    x: Optional[float] = None
    y: Optional[float] = None
    w: Optional[float] = None
    h: Optional[float] = None
    dx: float = 0.0
    dy: float = 0.0
    dim: bool = False
    highlight: bool = False


class FlowOverride(BaseModel):
    """Declarative delta applied to an existing flow inside a scenario."""

    label: Optional[str] = None
    role: Optional[str] = None
    stroke_hex: Optional[str] = None
    stroke_width: Optional[float] = None
    dashed: Optional[bool] = None
    dash_pattern: Optional[str] = None
    target: Optional[str] = None
    source: Optional[str] = None
    source_port: Optional[str] = None
    target_port: Optional[str] = None
    dim: bool = False
    highlight: bool = False


class ScenarioSpec(BaseModel):
    """One state/step in a multi-state architecture walkthrough (D2-style Scenario)."""

    id: str = Field(..., description="Stable identifier for this scenario state (used in filenames & step badges).")
    label: str = Field(..., description="Human-readable step title (e.g., 'Failover State').")
    header: Optional[HeaderOverride] = Field(default=None, description="Optional slide title/subtitle overrides.")
    transition: Optional[TransitionConfig] = Field(
        default=None,
        description="Per-step transition override (inherits spec.default_transition if omitted).",
    )
    notes: Optional[str] = Field(default=None, description="Speaker notes written to PowerPoint notes_slide.")
    dim_others: bool = Field(
        default=False,
        description="If true, de-emphasizes all nodes/flows not explicitly focused or modified in this scenario.",
    )
    focus_style: Literal["dim", "scrim"] = Field(
        default="dim",
        description="Focus walkthrough style when dim_others=True: 'dim' (muted slate grey-out for PDF/print) or 'scrim' (translucent dark spotlight veil with focused nodes/flows popped above).",
    )
    scrim_opacity: float = Field(
        default=0.52,
        ge=0.15,
        le=0.85,
        description="Opacity (0.15..0.85) of the translucent dark spotlight scrim when focus_style='scrim'.",
    )
    scrim_hex: str = Field(
        default="#0F172A",
        description="Tint color of the spotlight scrim veil when focus_style='scrim'.",
    )
    focus_nodes: List[str] = Field(
        default_factory=list,
        description="Node IDs to keep crisp/active when dim_others=True.",
    )
    focus_flows: List[str] = Field(
        default_factory=list,
        description="Flow IDs to keep crisp/active when dim_others=True.",
    )
    nodes: Dict[str, NodeOverride] = Field(default_factory=dict, description="Per-node overrides keyed by node ID.")
    containers: Dict[str, ContainerOverride] = Field(
        default_factory=dict,
        description="Per-container overrides keyed by container ID.",
    )
    flows: Dict[str, FlowOverride] = Field(default_factory=dict, description="Per-flow overrides keyed by flow ID.")
    add_nodes: List[NodeSpec] = Field(default_factory=list, description="New nodes appearing in this scenario.")
    remove_nodes: List[str] = Field(default_factory=list, description="Node IDs removed in this scenario.")
    add_containers: List[ContainerSpec] = Field(default_factory=list, description="New containers appearing in this scenario.")
    remove_containers: List[str] = Field(default_factory=list, description="Container IDs removed in this scenario.")
    add_flows: List[FlowSpec] = Field(default_factory=list, description="New flows appearing in this scenario.")
    remove_flows: List[str] = Field(default_factory=list, description="Flow IDs removed in this scenario.")
    add_badges: List[BadgeSpec] = Field(default_factory=list, description="New badges appearing in this scenario.")
    remove_badges: List[str] = Field(default_factory=list, description="Badge IDs removed in this scenario.")


class DiagramV3Spec(DiagramSpec):
    """
    Top-level Diagram Engine V3 declarative specification.
    Backward-compatible superset of DiagramSpec adding ELK-style routing & Morph scenarios.
    """

    routing: RoutingConfig = Field(
        default_factory=RoutingConfig,
        description="Orthogonal edge merging & obstacle-aware routing configuration.",
    )
    default_transition: TransitionConfig = Field(
        default_factory=TransitionConfig,
        description="Default PowerPoint slide transition between scenario states.",
    )
    include_base_slide: bool = Field(
        default=True,
        description="Include the unmutated base diagram as Slide 1 before scenario steps.",
    )
    base_label: str = Field(
        default="Baseline Architecture",
        description="Step label used for Slide 1 when include_base_slide=True.",
    )
    base_notes: Optional[str] = Field(
        default=None,
        description="Optional speaker notes for Slide 1 (base state).",
    )
    step_badge: bool = Field(
        default=True,
        description="Automatically stamp a subtle top-right step indicator badge on multi-scenario decks.",
    )
    color_mode: Literal["legacy", "executive", "c4_tiered", "diagnostic", "categorical_cud"] = Field(
        default="executive",
        description="Color grammar mode: 'executive' (MBB 60-30-10 default), 'c4_tiered', 'diagnostic' (strict RAG), 'categorical_cud' (Okabe-Ito), or 'legacy'.",
    )
    colorblind_safe: bool = Field(
        default=False,
        description="First-class accessibility toggle: overrides color_mode with scientifically validated Okabe-Ito Color Universal Design (categorical_cud).",
    )
    show_legend: bool = Field(
        default=True,
        description="Auto-stamp a collision-aware legend bar when color_mode != 'legacy'.",
    )
    legend_position: Literal["auto", "header_strip", "above_footer", "bottom_right", "none"] = Field(
        default="auto",
        description="Where to dock the auto-legend: 'auto' (collision-aware), 'header_strip' (below subtitle, immune to footers), 'above_footer', 'bottom_right', or 'none'.",
    )
    footer_clearance_in: float = Field(
        default=0.45,
        ge=0.0,
        le=1.50,
        description="Reserved bottom footer / takeaway clearance height in inches so legends never overlap slide footers.",
    )
    scenarios: List[ScenarioSpec] = Field(
        default_factory=list,
        description="Ordered sequence of state overlays compiled into Morph-linked slides.",
    )
