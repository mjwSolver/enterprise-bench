"""
Unit tests for Diagram Engine V3:
  - ELK orthogonal edge merging & obstacle avoidance
  - Native editable PowerPoint `<p:cxnSp>` connectors + verified rect/can port glue
  - Color-Grammar engine (60-30-10, C4, diagnostic, Okabe-Ito colorblind-safe toggle)
  - Collision-aware footer-safe legend docking
  - Dual focus walkthrough modes (`dim` vs `scrim` spotlight Z-order + OOXML alpha)
  - Opt-in Morph transition (`p159:morph` ECMA-376 ordering) & JSON Schema export
  - Hardcoded SVG cylinder cap & kicker pill regression guards
"""

from __future__ import annotations

from pathlib import Path
import zipfile
from lxml import etree
from pptx import Presentation
import yaml

from src.ppt_engine.diagram_v2.models import DiagramSpec, FlowSpec, NodeSpec
from src.ppt_engine.diagram_v2.svg_compiler import SVGCompiler
from src.ppt_engine.diagram_v3 import (
    DiagramV3Spec,
    OKABE_ITO,
    RoutingConfig,
    ScenarioSpec,
    TransitionConfig,
    apply_color_grammar,
    build_schema_payload,
    compile_diagram_v3,
    route_edges_v3,
)
from src.ppt_engine.diagram_v3.demo_specs import MORPH_WALKTHROUGH_YAML, ROUTING_SHOWCASE_YAML

_P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_P159_NS = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"


def test_elk_router_merges_fan_in_and_bypasses_obstacle():
    raw = yaml.safe_load(ROUTING_SHOWCASE_YAML)
    spec = DiagramV3Spec.model_validate(raw)
    routed, metrics = route_edges_v3(spec, RoutingConfig(algorithm="elk_orthogonal", merge_edges=True, avoid_obstacles=True))

    assert metrics.merged_groups == 2
    assert metrics.merged_edges == 6
    assert metrics.obstacles_bypassed >= 1

    # Bypass flow should route cleanly around Policy Gatekeeper (y=2.0..3.25) with 6 orthogonal points
    bypass = next(f for f in routed.flows if f.id == "f_direct_bypass")
    assert len(bypass.points) == 6
    detour_y = bypass.points[2][1]
    assert detour_y < 1.95 or detour_y > 3.30


def test_native_editable_connectors_and_can_port_glue(tmp_path: Path):
    raw = yaml.safe_load(ROUTING_SHOWCASE_YAML)
    res = compile_diagram_v3(raw, tmp_path, export_svg=False, export_png=False, export_storyboard=False)
    assert res.pptx_path is not None and res.pptx_path.exists()

    with zipfile.ZipFile(res.pptx_path) as zf:
        assert zf.testzip() is None

    prs = Presentation(res.pptx_path)
    slide = prs.slides[0]
    cxns = slide.element.findall(f".//{{{_P_NS}}}cxnSp")
    assert len(cxns) >= 7  # 6 merged trunks + 2-part obstacle bypass

    # Zero frozen freeform arrows
    frozen = [
        s.name
        for s in slide.shapes
        if ("flow:" in (s.name or "") and ":label" not in (s.name or ""))
        and etree.QName(s._element).localname != "cxnSp"
    ]
    assert frozen == []

    # Verify MSO_SHAPE.CAN cylinder targets receive verified left port idx="2" (not top idx="1")
    can_ids = {str(s.shape_id) for s in slide.shapes if (s.name or "").endswith("node:t_dw")}
    assert can_ids
    end_cxns_to_dw = [
        el for el in slide.element.findall(f".//{{{_A_NS}}}endCxn") if el.get("id") in can_ids
    ]
    assert end_cxns_to_dw and all(el.get("idx") == "2" for el in end_cxns_to_dw)


def test_color_grammar_colorblind_toggle_and_footer_safe_legend():
    raw = yaml.safe_load(ROUTING_SHOWCASE_YAML)
    base = DiagramSpec.model_validate({k: v for k, v in raw.items() if k != "routing"})

    # Executive 60-30-10 separates healthy security vault from alert red
    exec_spec = apply_color_grammar(base, mode="executive", show_legend=True, legend_position="auto", footer_clearance_in=0.50)
    vault = next(n for n in exec_spec.nodes if n.id == "t_vault")
    assert vault.stroke_hex != "#DC2626"  # No longer false-alarm red!

    # Collision-aware legend respects reserved footer clearance (must dock in header_strip or above 7.0")
    legend_badges = [b for b in exec_spec.badges if (b.id or "").startswith("v3_legend_")]
    assert legend_badges
    assert all((b.y + b.h) <= 7.02 for b in legend_badges)

    # Colorblind-safe toggle overrides any color_mode to Okabe-Ito CUD hues
    cud_spec = apply_color_grammar(base, mode="executive", colorblind_safe=True, show_legend=True)
    okabe_vals = set(OKABE_ITO.values())
    assert any(n.stroke_hex in okabe_vals for n in cud_spec.nodes)


def test_scrim_spotlight_z_order_and_opt_in_morph(tmp_path: Path):
    raw = yaml.safe_load(MORPH_WALKTHROUGH_YAML)
    # Switch Slide 2 to scrim spotlight and default transition to none, Slide 3 explicit morph
    raw["default_transition"] = TransitionConfig(type="none").model_dump()
    raw["scenarios"][0]["focus_style"] = "scrim"
    raw["scenarios"][0]["scrim_opacity"] = 0.50
    raw["scenarios"][1]["transition"] = TransitionConfig(type="morph", duration_ms=750).model_dump()

    res = compile_diagram_v3(raw, tmp_path, export_svg=True, export_png=False, export_storyboard=False)
    assert res.pptx_path is not None
    assert res.morph_slides_injected == 1  # Only Slide 3 opted into morph!

    prs = Presentation(res.pptx_path)
    # Slide 2 has full-bleed spotlight:scrim sandwiched in Z-order with OOXML <a:alpha val="50000"/>
    s2 = prs.slides[1]
    names = [s.name for s in s2.shapes]
    scrim_idx = next(i for i, nm in enumerate(names) if nm == "spotlight:scrim")
    # Header and background node sit BEFORE full-bleed scrim; focused node sits AFTER scrim
    hdr_idx = next(i for i, nm in enumerate(names) if "header:" in (nm or ""))
    bg_idx = next(i for i, nm in enumerate(names) if "node:src_erp" in (nm or ""))
    fg_idx = next(i for i, nm in enumerate(names) if "node:stream_proc" in (nm or ""))
    assert hdr_idx < scrim_idx
    assert bg_idx < scrim_idx < fg_idx

    scrim_shape = s2.shapes[scrim_idx]
    assert int(scrim_shape.top) == 0
    alpha_el = scrim_shape._element.find(f".//{{{_A_NS}}}alpha")
    assert alpha_el is not None and alpha_el.get("val") == "50000"

    # Slide 3 has valid ECMA-376 AlternateContent[p159:morph]
    s3 = prs.slides[2]
    assert s3.element.find(f".//{{{_P159_NS}}}morph") is not None


def test_svg_cylinder_cap_and_kicker_not_hardcoded():
    spec = DiagramSpec(
        id="cyl_check",
        nodes=[
            NodeSpec(id="r_db", title="Outage DB", shape="cylinder", role="defect", x=1.0, y=2.0, w=2.5, h=1.4),
            NodeSpec(id="g_card", title="Healthy Svc", kicker="ONLINE", role="target", x=4.5, y=2.0, w=2.5, h=1.4),
        ],
        flows=[FlowSpec(id="f1", source="r_db", target="g_card")],
    )
    svg = SVGCompiler(spec).compile_svg()
    assert 'fill="#E0F2FE"' not in svg  # Red cylinder cap must NOT be hardcoded sky-blue
    assert 'fill="#FEF3C7"' not in svg  # Green card kicker must NOT be hardcoded yellow


def test_json_schema_export_has_v3_properties():
    schema = build_schema_payload("v3")
    assert schema["$schema"] == "https://json-schema.org/draft/2020-12/schema"
    props = schema["properties"]
    assert "routing" in props
    assert "scenarios" in props
    assert "color_mode" in props
    assert "colorblind_safe" in props
    assert "legend_position" in props


def test_diagram_v2_backport_emits_native_glued_connectors(tmp_path: Path):
    from src.ppt_engine.diagram_v2.pptx_compiler import PPTXCompiler

    raw = yaml.safe_load(ROUTING_SHOWCASE_YAML)
    spec = DiagramSpec.model_validate({k: v for k, v in raw.items() if k != "routing"})
    out_pptx = tmp_path / "v2_native_cxn.pptx"
    PPTXCompiler(spec).compile_presentation(out_pptx)

    prs = Presentation(out_pptx)
    slide = prs.slides[0]
    cxns = slide.element.findall(f".//{{{_P_NS}}}cxnSp")
    assert len(cxns) >= len(spec.flows)
    freeform_flows = [
        s for s in slide.shapes
        if (s.name or "").startswith("flow:")
        and not (s.name or "").endswith(":label")
        and etree.QName(s._element).localname != "cxnSp"
    ]
    assert freeform_flows == []


def test_storyboard_slide_parser_and_cap_guardrail(tmp_path: Path):
    import pytest
    from src.ppt_engine.storyboard import parse_slide_selection, render_pptx_storyboard

    assert parse_slide_selection("1,3-5,3", 10) == [1, 3, 4, 5]
    with pytest.raises(ValueError):
        parse_slide_selection("12", 5)

    # Guardrail: decks >8 slides MUST pass --slides explicitly
    big_pptx = tmp_path / "big_deck.pptx"
    prs = Presentation()
    for _ in range(10):
        prs.slides.add_slide(prs.slide_layouts[6])
    prs.save(str(big_pptx))

    with pytest.raises(ValueError, match="small-preview cap"):
        render_pptx_storyboard(big_pptx)
