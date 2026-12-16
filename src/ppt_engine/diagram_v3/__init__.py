"""
Diagram Engine V3 (Experimental Sandbox)
========================================
Isolated superset of Diagram Engine V2 adding:
  1. D2-style multi-state `scenarios:` compiled to native PowerPoint Morph (`p159:morph`)
  2. ELK-inspired orthogonal edge merging (`merge_edges`) & obstacle-aware corridor routing
  3. Pydantic -> JSON Schema export for VS Code `yaml-language-server` IntelliSense

Zero modifications to `src/ppt_engine/diagram_v2/`. Safe to promote or discard cleanly.
"""

from src.ppt_engine.diagram_v3.models import (
    ContainerOverride,
    DiagramV3Spec,
    FlowOverride,
    HeaderOverride,
    NodeOverride,
    RoutingConfig,
    ScenarioSpec,
    TransitionConfig,
)
from src.ppt_engine.diagram_v3.edge_router import RoutingMetrics, route_edges_v3
from src.ppt_engine.diagram_v3.color_grammar import (
    ColorMode,
    LegendPosition,
    LuminanceTokenSet,
    OKABE_ITO,
    apply_color_grammar,
    make_luminance_tokens,
)
from src.ppt_engine.diagram_v3.connector_upgrade import EditableConnectorPPTXCompiler
from src.ppt_engine.diagram_v3.scenario_engine import (
    CompiledScenarioFrame,
    SpotlightOverlay,
    resolve_scenarios,
)
from src.ppt_engine.diagram_v3.morph_compiler import (
    MorphCompileResult,
    compile_diagram_v3,
    compile_frame_svg,
    load_v3_spec,
)
from src.ppt_engine.diagram_v3.schema_exporter import build_schema_payload, export_json_schema

__all__ = [
    "ColorMode",
    "LegendPosition",
    "LuminanceTokenSet",
    "OKABE_ITO",
    "apply_color_grammar",
    "make_luminance_tokens",
    "EditableConnectorPPTXCompiler",
    "ContainerOverride",
    "DiagramV3Spec",
    "FlowOverride",
    "HeaderOverride",
    "NodeOverride",
    "RoutingConfig",
    "ScenarioSpec",
    "TransitionConfig",
    "RoutingMetrics",
    "route_edges_v3",
    "CompiledScenarioFrame",
    "SpotlightOverlay",
    "resolve_scenarios",
    "MorphCompileResult",
    "compile_diagram_v3",
    "compile_frame_svg",
    "load_v3_spec",
    "build_schema_payload",
    "export_json_schema",
]
