"""
Diagram Engine V3 - Spotlight-Capable Editable PowerPoint Compiler
==================================================================
Thin V3 subclass of V2's `PPTXCompiler` (which now natively emits 100% editable
`<p:cxnSp>` connectors with magnetic shape glue via `diagram_v2.connector_builder`).

Adds V3's 3-layer Full-Bleed Black-out Spotlight (`focus_style: scrim`) Z-order
pass so inactive context (header, title, legend, background nodes/arrows) sits
smoothly behind a translucent dark veil while focused nodes/flows pop on top.
"""

from __future__ import annotations

from typing import Any, Optional

from lxml import etree
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches

from src.ppt_engine.diagram_v2.connector_builder import (  # noqa: F401 - re-exported for V3 callers
    _attach_cxn_glue,
    _infer_port_idx,
    _set_prst_adj,
)
from src.ppt_engine.diagram_v2.models import FlowSpec
from src.ppt_engine.diagram_v2.pptx_compiler import (
    PPTXCompiler,
    _flatten,
    _hex_to_rgb,
)

_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"


class EditableConnectorPPTXCompiler(PPTXCompiler):
    """
    V3 PPTX compiler inheriting V2's native `<p:cxnSp>` glued connectors and adding
    3-layer Full-Bleed Black-out Spotlight (`spotlight:scrim`) rendering.
    """

    def _add_scrim_overlay(
        self,
        slide: Any,
        *,
        scrim_hex: str = "#0F172A",
        opacity: float = 0.52,
        top_y_in: float = 0.0,
    ) -> Any:
        """Inserts a full-bleed translucent dark spotlight veil across the slide canvas."""
        scrim_h = max(0.5, self._target_h_in - top_y_in)
        rect = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE,
            Inches(0.0),
            Inches(top_y_in),
            Inches(self._target_w_in),
            Inches(scrim_h),
        )
        rect.name = "spotlight:scrim"
        rect.fill.solid()
        rect.fill.fore_color.rgb = _hex_to_rgb(scrim_hex)
        rect.line.fill.background()
        _flatten(rect)

        # Apply OOXML alpha transparency (100000 = 100% opaque)
        sp_pr = rect._element.spPr
        solid_fill = sp_pr.find(f"{{{_A_NS}}}solidFill")
        if solid_fill is not None:
            srgb = solid_fill.find(f"{{{_A_NS}}}srgbClr")
            if srgb is not None:
                for ch in list(srgb):
                    if etree.QName(ch).localname == "alpha":
                        srgb.remove(ch)
                alpha_el = OxmlElement("a:alpha")
                alpha_el.set("val", str(int(round(max(0.10, min(0.90, opacity)) * 100000))))
                srgb.append(alpha_el)
        return rect

    def compile_slide(self, slide: Any, spotlight: Optional[Any] = None) -> None:
        """
        Compiles onto `slide`. When `spotlight` is provided (`focus_style='scrim'`),
        renders in 3 strict Z-layers:
          1. Everything inactive (header, title, subtitle, legend, containers, inactive nodes/flows/badges)
          2. Full-bleed edge-to-edge translucent dark spotlight veil (`spotlight:scrim`)
          3. Focused nodes, focused flows, and scenario callout badges popping cleanly on top
        """
        if spotlight is None:
            super().compile_slide(slide)
            return

        self._node_boxes = {
            n.id: self._node_to_target_box(n)
            for n in self.spec.nodes
        }
        self._container_boxes = {
            c.id: self._to_target_box(c.x, c.y, c.w, c.h)
            for c in self.spec.containers
        }

        active_nodes = set(getattr(spotlight, "active_nodes", set()) or set())
        active_flows = set(getattr(spotlight, "active_flows", set()) or set())
        active_badges = set(getattr(spotlight, "active_badges", set()) or set())

        def _fid(fl: FlowSpec, i: int) -> str:
            return fl.id or (f"{fl.source}->{fl.target}" if fl.source and fl.target else f"flow_{i}")

        # --- Z-LAYER 1: Veiled Background Context (Full Slide Including Header & Legend) ---
        if self.spec.header.show:
            self._compile_header(slide)
        for c in self.spec.containers:
            self._compile_container(slide, c)
        for n in self.spec.nodes:
            if n.id not in active_nodes:
                self._compile_node(slide, n)
        for i, bl in enumerate(self.spec.bullet_lists):
            self._compile_bullet_list(slide, bl, idx=i)
        for i, fl in enumerate(self.spec.flows):
            if _fid(fl, i) not in active_flows:
                self._compile_flow(slide, fl, idx=i)
        for i, b in enumerate(self.spec.badges):
            if (b.id or "") not in active_badges:
                self._compile_badge(slide, b, idx=i)

        # --- Z-LAYER 2: Full-Bleed Translucent Dark Spotlight Scrim ---
        self._add_scrim_overlay(
            slide,
            scrim_hex=getattr(spotlight, "scrim_hex", "#0F172A"),
            opacity=float(getattr(spotlight, "opacity", 0.52)),
            top_y_in=float(getattr(spotlight, "top_y_in", 0.0)),
        )

        # --- Z-LAYER 3: Spotlighted Foreground (Focused Nodes, Focused Flows, Callout Badges) ---
        for n in self.spec.nodes:
            if n.id in active_nodes:
                self._compile_node(slide, n)
        for i, fl in enumerate(self.spec.flows):
            if _fid(fl, i) in active_flows:
                self._compile_flow(slide, fl, idx=i)
        for i, b in enumerate(self.spec.badges):
            if (b.id or "") in active_badges:
                self._compile_badge(slide, b, idx=i)
