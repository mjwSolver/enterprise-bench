"""
Diagram Engine V2 - Declarative Specification Models
=====================================================
Pydantic v2 data models defining the declarative YAML schema for enterprise
diagram topologies, container boundaries, entity nodes, and routed connectors.

[MJW/AGY] Architecture & Systems Engineering Signature
"""

from __future__ import annotations

import math
import re
from dataclasses import dataclass
from typing import Any, Dict, List, Literal, Optional, Tuple, Union
from pydantic import BaseModel, Field, PrivateAttr, field_validator, model_validator


@dataclass(frozen=True)
class ResolvedDashStyle:
    """Normalized stroke dash representation shared across PPTX, SVG, and Draw.io compilers."""
    is_dashed: bool
    pptx_style: Literal["solid", "dash", "dot", "dash_dot", "long_dash"]
    svg_dasharray: str
    drawio_pattern: str


_NAMED_DASH_STYLES: Dict[str, Tuple[Literal["dash", "dot", "dash_dot", "long_dash"], str]] = {
    "dot": ("dot", "2 3"),
    "dotted": ("dot", "2 3"),
    "round_dot": ("dot", "2 3"),
    "round-dot": ("dot", "2 3"),
    "sys_dot": ("dot", "2 3"),
    "dash": ("dash", "6 4"),
    "dashed": ("dash", "6 4"),
    "long_dash": ("long_dash", "10 5"),
    "long-dash": ("long_dash", "10 5"),
    "longdash": ("long_dash", "10 5"),
    "dash_dot": ("dash_dot", "6 3 2 3"),
    "dash-dot": ("dash_dot", "6 3 2 3"),
    "dashdot": ("dash_dot", "6 3 2 3"),
}


def resolve_dash_style(
    dashed: bool,
    dash_pattern: Optional[str] = None,
    *,
    default_pattern: str = "6 4",
    infer_from_pattern: bool = True,
) -> ResolvedDashStyle:
    """
    Resolve declarative `dashed` / `dash_pattern` settings into canonical PPTX, SVG,
    and Draw.io dash parameters.

    - `"solid"` or `"none"` always resolves to a solid stroke.
    - When `infer_from_pattern=True` (nodes & flows where `dash_pattern` defaults to `None`),
      setting any non-empty pattern enables dashing even if `dashed` was omitted.
    - When `infer_from_pattern=False` (containers where `dash_pattern` defaults to `"8 6"`),
      `dashed=False` preserves a solid border.
    """
    raw = (dash_pattern or "").strip().lower()
    if raw in ("solid", "none"):
        return ResolvedDashStyle(False, "solid", "", "")

    active = bool(dashed) or (infer_from_pattern and bool(raw))
    if not active:
        return ResolvedDashStyle(False, "solid", "", "")

    pattern_src = raw or (default_pattern or "6 4").strip().lower()
    if pattern_src in _NAMED_DASH_STYLES:
        pptx_style, canonical = _NAMED_DASH_STYLES[pattern_src]
        tokens = canonical.split()
        return ResolvedDashStyle(True, pptx_style, ",".join(tokens), " ".join(tokens))

    tokens = [tok for tok in re.split(r"[\s,]+", pattern_src) if tok]
    nums: List[float] = []
    valid_numeric = bool(tokens)
    for tok in tokens:
        try:
            val = float(tok)
            if val <= 0:
                valid_numeric = False
                break
            nums.append(val)
        except ValueError:
            valid_numeric = False
            break

    if valid_numeric and nums:
        first = nums[0]
        if len(nums) >= 4 and first > 3.0 and nums[2] <= 2.5:
            pptx_style: Literal["dash", "dot", "dash_dot", "long_dash"] = "dash_dot"
        elif first <= 2.5:
            pptx_style = "dot"
        elif first >= 10.0:
            pptx_style = "long_dash"
        else:
            pptx_style = "dash"
        return ResolvedDashStyle(True, pptx_style, ",".join(tokens), " ".join(tokens))

    fallback_tokens = (default_pattern or "6 4").strip().split() or ["6", "4"]
    return ResolvedDashStyle(True, "dash", ",".join(fallback_tokens), " ".join(fallback_tokens))



@dataclass(frozen=True)
class DeckHeaderContract:
    STRIPES_TOP_IN: float = 0.280
    STRIPES_LEFT_IN: float = 0.600
    STRIPE_RED_W_IN: float = 0.045
    STRIPE_BLUE_W_IN: float = 0.090
    STRIPES_GAP_IN: float = 0.020
    STRIPES_H_IN: float = 0.550
    STRIPES_RATIO: str = "1:2"
    STRIPE_RED_HEX: str = "#E11D48"
    STRIPE_BLUE_HEX: str = "#0284C7"
    TITLE_TOP_IN: float = 0.230
    TITLE_LEFT_WITH_STRIPES_IN: float = 0.850
    TITLE_LEFT_NO_STRIPES_IN: float = 0.600
    TITLE_W_WITH_STRIPES_IN: float = 12.000
    TITLE_W_NO_STRIPES_IN: float = 12.233
    TITLE_H_IN: float = 0.850
    TITLE_BOTTOM_IN: float = 1.080
    TITLE_BOTTOM_PX: float = 103.68
    CANONICAL_INGRESS_Y_IN: float = 1.350
    CANONICAL_INGRESS_Y_PX: float = 129.60
    MIN_HEADROOM_CLEARANCE_IN: float = 0.250
    MIN_HEADROOM_CLEARANCE_PX: float = 24.0
    HEADER_Y_TOLERANCE_IN: float = 0.010
    MAX_HEADER_DELTA_IN: float = 0.005


class CanvasConfig(BaseModel):
    """Diagram canvas geometry, measurement units, and grid background."""
    width: float = 13.333
    height: float = 7.5
    unit: Literal["in", "px", "pt"] = "in"
    background: str = "#FFFFFF"
    show_grid: bool = True
    grid_spacing: float = 60.0
    grid_color: str = "#E2E8F0"
    grid_opacity: float = 0.6


class HeaderConfig(BaseModel):
    """Action title, subtitle, and corporate brand accent stripes."""
    show: bool = True
    action_title: str = "Proposed: Enterprise Architecture"
    subtitle: str = "System Architecture & Execution Lifecycle Dataflow"
    tracker: Optional[str] = None
    brand_stripes: bool = True
    stripe_ratio: str = "1:2"  # 1 Red : 2 Blue ratio
    red_hex: str = "#E11D48"
    blue_hex: str = "#0284C7"
    x: float = 0.600
    y: float = 0.280
    w: Optional[float] = None


DIAGNOSTIC_ROLE_PALETTES: Dict[str, Dict[str, str]] = {
    # Red: Defect, bottleneck, synchronous blocking, critical debt
    "defect": {"stroke": "#DC2626", "fill": "#FEF2F2", "kicker_bg": "#FEE2E2", "text": "#991B1B"},
    "bottleneck": {"stroke": "#DC2626", "fill": "#FFFFFF", "kicker_bg": "#FEE2E2", "text": "#991B1B"},
    "p1": {"stroke": "#DC2626", "fill": "#FEF2F2", "kicker_bg": "#FEE2E2", "text": "#991B1B"},
    # Amber: Boundary, wait, sync, cloud container, compute
    "boundary": {"stroke": "#F59E0B", "fill": "#FFFBEB", "kicker_bg": "#FEF3C7", "text": "#B45309"},
    "wait": {"stroke": "#D97706", "fill": "#FFFBEB", "kicker_bg": "#FEF3C7", "text": "#B45309"},
    "sync": {"stroke": "#D97706", "fill": "#FFFBEB", "kicker_bg": "#FEF3C7", "text": "#B45309"},
    "compute": {"stroke": "#D97706", "fill": "#FFFFFF", "kicker_bg": "#FEF3C7", "text": "#92400E"},
    # Blue: Ingress, active flow, database, lakehouse
    "ingress": {"stroke": "#3B82F6", "fill": "#FFFFFF", "kicker_bg": "#EFF6FF", "text": "#1D4ED8"},
    "active": {"stroke": "#2563EB", "fill": "#EFF6FF", "kicker_bg": "#DBEAFE", "text": "#1E40AF"},
    "database": {"stroke": "#0284C7", "fill": "#F0F9FF", "kicker_bg": "#E0F2FE", "text": "#0369A1"},
    "lakehouse": {"stroke": "#0284C7", "fill": "#F0F9FF", "kicker_bg": "#E0F2FE", "text": "#0369A1"},
    # Green: Target state, deployment, reconciled, healthy
    "target": {"stroke": "#16A34A", "fill": "#ECFDF5", "kicker_bg": "#D1FAE5", "text": "#065F46"},
    "reconciled": {"stroke": "#16A34A", "fill": "#ECFDF5", "kicker_bg": "#D1FAE5", "text": "#065F46"},
    "code": {"stroke": "#10B981", "fill": "#ECFDF5", "kicker_bg": "#D1FAE5", "text": "#065F46"},
    # Purple: Gateway, orchestration, router
    "gateway": {"stroke": "#8B5CF6", "fill": "#F5F3FF", "kicker_bg": "#EDE9FE", "text": "#6D28D9"},
    "orchestration": {"stroke": "#7C3AED", "fill": "#F5F3FF", "kicker_bg": "#EDE9FE", "text": "#6D28D9"},
    # Security: KMS, Vault, Secrets
    "security": {"stroke": "#EF4444", "fill": "#FEF2F2", "kicker_bg": "#FEE2E2", "text": "#991B1B"},
    # Slate: Neutral container
    "neutral": {"stroke": "#94A3B8", "fill": "#F8FAFC", "kicker_bg": "#F1F5F9", "text": "#475569"},
}


def _is_dark_hex(hex_color: Optional[str]) -> bool:
    """
    Determine if a hex color is perceptually dark using relative luminance:
    lum = (0.299 * r + 0.587 * g + 0.114 * b) / 255.0
    Returns lum < 0.45. Gracefully handle None, empty, 3-char, 6-char, and invalid hexes without throwing exceptions.
    """
    if not hex_color or not isinstance(hex_color, str):
        return False
    clean = hex_color.strip().lstrip("#")
    if len(clean) == 3:
        clean = "".join(c * 2 for c in clean)
    if len(clean) != 6:
        return False
    try:
        r = int(clean[0:2], 16)
        g = int(clean[2:4], 16)
        b = int(clean[4:6], 16)
        lum = (0.299 * r + 0.587 * g + 0.114 * b) / 255.0
        return lum < 0.45
    except (ValueError, TypeError):
        return False


class ContainerSpec(BaseModel):
    """Zone boundary or swimlane container enclosing entity cards."""
    id: str
    label: str
    x: Optional[float] = None
    y: Optional[float] = None
    w: Optional[float] = None
    h: Optional[float] = None
    box: Optional[Union[List[float], Literal["auto"]]] = None
    layout: Optional[Literal["horizontal", "vertical", "grid", "none"]] = None
    gap: float = 0.25
    padding: float = 0.22
    columns: Optional[int] = None
    role: Optional[str] = None
    border_hex: str = "#94A3B8"
    fill_hex: str = "#F8FAFC"
    fill_opacity: float = 0.5
    stroke_width: float = 2.0
    dashed: bool = True
    dash_pattern: str = "8 6"
    corner_radius: float = 0.0  # Sharp boundary swimlanes (MSO_SHAPE.RECTANGLE)
    tag_badge: Optional[str] = None
    tag_bg_hex: str = "#FEF3C7"
    tag_text_hex: str = "#B45309"
    font_size: float = 12.0
    font_color: str = "#64748B"
    align: Optional[str] = None
    vertical_align: Optional[str] = None
    parent_id: Optional[str] = None
    container_id: Optional[str] = None
    icon: Optional[str] = None
    icon_emoji: Optional[str] = None
    allow_dense_typography: bool = False  # Explicit bypass valve allowing typography down to 8pt (Gear 3 appendix/reading decks)
    _unit: Optional[str] = PrivateAttr(default=None)

    @model_validator(mode="before")
    @classmethod
    def _unpack_box_and_aliases(cls, data: Any) -> Any:
        if isinstance(data, dict):
            data = dict(data)
            box_val = data.get("box")
            if box_val is not None:
                if isinstance(box_val, str) and box_val.strip().lower() == "auto":
                    data["box"] = None
                elif isinstance(box_val, (list, tuple)):
                    if len(box_val) == 4:
                        data.setdefault("x", box_val[0])
                        data.setdefault("y", box_val[1])
                        data.setdefault("w", box_val[2])
                        data.setdefault("h", box_val[3])
                        data["box"] = None
                    else:
                        raise ValueError(
                            f"ContainerSpec 'box' must be 'auto' or a 4-element [x, y, w, h] sequence, got length {len(box_val)}."
                        )
        return data

    def resolved_vertical_align(self) -> str:
        if self.vertical_align is not None and self.vertical_align in ("top", "bottom", "middle"):
            return self.vertical_align
        if self.h is None:
            return "top"
        _, h_in = _normalize_dim_pair_to_in(self.w, self.h, 2.0, 1.25, w_unit=self._unit, h_unit=self._unit)
        return "bottom" if h_in >= 4.0 else "top"

    def resolved_align(self) -> str:
        if self.align is not None and self.align in ("left", "center", "right"):
            return self.align
        if self.w is None:
            return "center"
        w_in, _ = _normalize_dim_pair_to_in(self.w, self.h, 2.0, 1.25, w_unit=self._unit, h_unit=self._unit)
        return "center" if w_in <= 2.0 else "left"

    def resolved_dash_style(self) -> ResolvedDashStyle:
        """Resolves border dash style consistently across PPTX, SVG, and Draw.io."""
        return resolve_dash_style(
            self.dashed,
            self.dash_pattern,
            default_pattern="8 6",
            infer_from_pattern=False,
        )

    def apply_contrast_auto_inversion(self) -> None:
        """Auto-invert font color on perceptually dark background fills."""
        if _is_dark_hex(self.fill_hex) and (self.font_color == "#64748B" or self.font_color.upper() == "#64748B"):
            self.font_color = "#F8FAFC"

    def model_post_init(self, __context: Any) -> None:
        if self.role and self.role.lower() in DIAGNOSTIC_ROLE_PALETTES:
            palette = DIAGNOSTIC_ROLE_PALETTES[self.role.lower()]
            if self.border_hex == "#94A3B8":
                self.border_hex = palette["stroke"]
            if self.fill_hex == "#F8FAFC":
                self.fill_hex = palette["fill"]

        self.dashed = self.resolved_dash_style().is_dashed
        self.apply_contrast_auto_inversion()



def _normalize_dim_pair_to_in(
    raw_w: Optional[float],
    raw_h: Optional[float],
    default_w_in: float = 2.0,
    default_h_in: float = 1.25,
    w_unit: Optional[str] = None,
    h_unit: Optional[str] = None,
) -> Tuple[float, float]:
    """
    Normalize (raw_w, raw_h) independently per axis before applying inch defaults.
    When an explicit unit ('in', 'px', 'pt') is known, follow it directly; otherwise
    values > 45.0 are px/pt and values in (25.0, 45.0] scale only when paired with a > 25.0 peer.
    """
    def _is_axis_px(val: float, peer: Optional[float], unit: Optional[str]) -> bool:
        if unit is not None:
            return unit.lower().strip() != "in"
        if val > 45.0:
            return True
        if val > 25.0:
            return peer is not None and peer > 25.0
        return False

    w_val = float(raw_w) if raw_w is not None else None
    h_val = float(raw_h) if raw_h is not None else None
    w_out = (w_val / 90.0 if _is_axis_px(w_val, h_val, w_unit) else w_val) if w_val is not None else default_w_in
    h_out = (h_val / 90.0 if _is_axis_px(h_val, w_val, h_unit) else h_val) if h_val is not None else default_h_in
    return w_out, h_out


def classify_geometric_tier(w_in: float, h_in: float) -> str:
    """
    Classify node dimensions (in inches) into 4-tier geometric scale:
    - Tier A: Primary Entity / Service Card (h >= 1.15 and w >= 1.00)
    - Tier B: Compact Card / Section Header Banner (0.50 <= h < 1.15 or h >= 1.15, w < 1.00)
    - Tier C: Sequential Process / Micro-Step Pill (h < 0.50)
    """
    w_in, h_in = _normalize_dim_pair_to_in(w_in, h_in)
    if h_in >= 1.15 and w_in >= 1.00:
        return "Tier A"
    elif h_in >= 0.50:
        return "Tier B"
    else:
        return "Tier C"


CANONICAL_TYPOGRAPHIC_SCALE: Dict[str, Dict[str, float]] = {
    "Tier A": {"title_pt": 12.0, "subtitle_pt": 9.0, "kicker_pt": 8.0},
    "Tier B": {"title_pt": 10.5, "subtitle_pt": 8.5, "kicker_pt": 8.0},
    "Tier C": {"title_pt": 9.5, "subtitle_pt": 8.0, "kicker_pt": 0.0},
    "Tier D": {"flow_pt": 8.0, "badge_pt": 8.0},
    # Backward compatibility aliases
    "T1": {"title_pt": 12.0, "subtitle_pt": 9.0, "kicker_pt": 8.0},
    "T2": {"title_pt": 10.5, "subtitle_pt": 8.5, "kicker_pt": 8.0},
    "T3": {"title_pt": 9.5, "subtitle_pt": 8.0, "kicker_pt": 0.0},
    "T4": {"flow_pt": 8.0, "badge_pt": 8.0},
}


class NodeSpec(BaseModel):
    """Entity node, service card, database cylinder, or client application."""
    id: str
    container_id: Optional[str] = None
    title: str
    subtitle: Optional[str] = None
    bullets: Optional[List[str]] = None
    kicker: Optional[str] = None
    shape: str = "rounded"  # "rounded", "rect", "cylinder", "database", "circle", "pill"
    role: Optional[str] = None
    x: Optional[float] = None
    y: Optional[float] = None
    w: Optional[float] = None
    h: Optional[float] = None  # None = auto-measure proportional height
    box: Optional[Union[List[float], Literal["auto"]]] = None
    icon: Optional[str] = None  # Asset path, vendor slug (e.g. "aws:aws_lambda"), or SVG path
    icon_emoji: Optional[str] = None  # Deprecated (Zero-Emoji invariant forbids emojis; use SVG `icon` instead)
    icon_layout: str = "auto"  # "auto", "stack", "side"
    icon_color: Optional[str] = None
    stroke_hex: str = "#3B82F6"
    fill_hex: str = "#FFFFFF"
    stroke_width: float = 2.0
    dashed: bool = False
    dash_pattern: Optional[str] = None
    title_color: str = "#0F172A"
    subtitle_color: str = "#64748B"
    title_pt: Optional[float] = None
    subtitle_pt: Optional[float] = None
    elastic_text: Optional[bool] = None  # None = auto-detect by geometric envelope; True = force; False = disable
    is_cylinder: bool = False
    is_rounded: bool = True
    corner_radius: Optional[float] = None  # px; None preserves default rounded radius (14px)
    shadow: bool = False
    valign: Literal["middle", "top", "bottom"] = "middle"
    align: Literal["center", "left", "right"] = "center"
    _unit: Optional[str] = PrivateAttr(default=None)

    @model_validator(mode="before")
    @classmethod
    def _unpack_box_and_aliases(cls, data: Any) -> Any:
        if isinstance(data, dict):
            data = dict(data)
            if "container" in data and "container_id" not in data:
                data["container_id"] = data["container"]
            box_val = data.get("box")
            if box_val is not None:
                if isinstance(box_val, str) and box_val.strip().lower() == "auto":
                    data["box"] = None
                elif isinstance(box_val, (list, tuple)):
                    if len(box_val) == 4:
                        data.setdefault("x", box_val[0])
                        data.setdefault("y", box_val[1])
                        data.setdefault("w", box_val[2])
                        data.setdefault("h", box_val[3])
                        data["box"] = None
                    else:
                        raise ValueError(
                            f"NodeSpec 'box' must be 'auto' or a 4-element [x, y, w, h] sequence, got length {len(box_val)}."
                        )
        return data

    def resolved_title_pt(self, w_in: Optional[float] = None, h_in: Optional[float] = None) -> float:
        """Returns explicitly declared title_pt or canonical tier-based default."""
        if self.title_pt is not None:
            return float(self.title_pt)
        raw_w = w_in if w_in is not None else self.w
        raw_h = h_in if h_in is not None else self.h
        w_unit = "in" if w_in is not None else self._unit
        h_unit = "in" if h_in is not None else self._unit
        eff_w, eff_h = _normalize_dim_pair_to_in(raw_w, raw_h, 2.0, 1.25, w_unit=w_unit, h_unit=h_unit)
        tier = classify_geometric_tier(eff_w, eff_h)
        return CANONICAL_TYPOGRAPHIC_SCALE[tier]["title_pt"]

    def resolved_subtitle_pt(self, w_in: Optional[float] = None, h_in: Optional[float] = None) -> float:
        """Returns explicitly declared subtitle_pt or canonical tier-based default."""
        if self.subtitle_pt is not None:
            return float(self.subtitle_pt)
        raw_w = w_in if w_in is not None else self.w
        raw_h = h_in if h_in is not None else self.h
        w_unit = "in" if w_in is not None else self._unit
        h_unit = "in" if h_in is not None else self._unit
        eff_w, eff_h = _normalize_dim_pair_to_in(raw_w, raw_h, 2.0, 1.25, w_unit=w_unit, h_unit=h_unit)
        tier = classify_geometric_tier(eff_w, eff_h)
        return CANONICAL_TYPOGRAPHIC_SCALE[tier].get("subtitle_pt", 9.0)

    @field_validator("is_cylinder", mode="before")
    @classmethod
    def _validate_is_cylinder(cls, v: Any, info: Any) -> bool:
        if isinstance(v, bool):
            return v
        return False

    def resolved_dash_style(self) -> ResolvedDashStyle:
        """Resolves border dash style consistently across PPTX, SVG, and Draw.io."""
        return resolve_dash_style(
            self.dashed,
            self.dash_pattern,
            default_pattern="6 4",
            infer_from_pattern=True,
        )

    def apply_contrast_auto_inversion(self) -> None:
        """Auto-inverts title, subtitle, and icon colors on perceptually dark background fills."""
        if _is_dark_hex(self.fill_hex):
            if self.title_color == "#0F172A" or self.title_color.upper() == "#0F172A":
                self.title_color = "#FFFFFF"
            if self.subtitle_color == "#64748B" or self.subtitle_color.upper() == "#64748B":
                self.subtitle_color = "#94A3B8"
            if not self.icon_color and (not self.stroke_hex or self.stroke_hex.upper() in ("#000000", "#0F172A", "#1E293B")):
                self.icon_color = "#FFFFFF"

    def model_post_init(self, __context: Any) -> None:
        if self.role and self.role.lower() in DIAGNOSTIC_ROLE_PALETTES:
            palette = DIAGNOSTIC_ROLE_PALETTES[self.role.lower()]
            if self.stroke_hex == "#3B82F6":
                self.stroke_hex = palette["stroke"]
            if self.fill_hex == "#FFFFFF":
                self.fill_hex = palette["fill"]

        if self.shape in ("cylinder", "database"):
            self.is_cylinder = True
            if self.icon_layout == "auto":
                self.icon_layout = "side"
        elif self.shape == "rect":
            self.is_rounded = False

        self.dashed = self.resolved_dash_style().is_dashed
        self.apply_contrast_auto_inversion()


def resolve_node_fonts(
    node: NodeSpec,
    w_in: Optional[float] = None,
    h_in: Optional[float] = None,
) -> Tuple[float, float, float]:
    """
    Resolves final rendered (title_pt, subtitle_pt, space_before_pt) for a node.
    Applies canonical tier defaults and Elastic Typography Auto-Fill when qualified.
    """
    raw_w = w_in if w_in is not None else node.w
    raw_h = h_in if h_in is not None else node.h
    w_unit = "in" if w_in is not None else getattr(node, "_unit", None)
    h_unit = "in" if h_in is not None else getattr(node, "_unit", None)
    eff_w, eff_h = _normalize_dim_pair_to_in(raw_w, raw_h, 2.0, 1.25, w_unit=w_unit, h_unit=h_unit)

    t_pt = node.resolved_title_pt(eff_w, eff_h)
    s_pt = node.resolved_subtitle_pt(eff_w, eff_h)
    space_before_pt = 2.0

    # If elastic_text is explicitly False, retain baseline
    if node.elastic_text is False:
        return (t_pt, s_pt, space_before_pt)

    # Collect content lines
    title_lines = [seg.strip() for seg in node.title.split("\n") if seg.strip()]
    sub_lines = [seg.strip() for seg in node.subtitle.split("\n") if seg.strip()] if node.subtitle else []
    bullet_items = [str(b).strip() for b in node.bullets] if node.bullets else []
    all_bullet_lines = sub_lines + bullet_items
    total_lines = len(title_lines) + len(all_bullet_lines)

    # Check Elastic Activation Envelope
    is_forced = node.elastic_text is True
    if not is_forced:
        if node.elastic_text is None and (node.title_pt is not None or node.subtitle_pt is not None):
            return (t_pt, s_pt, space_before_pt)
        if eff_h < 1.80:
            return (t_pt, s_pt, space_before_pt)
        if getattr(node, "align", "center") not in ("left", "center") or getattr(node, "valign", "middle") not in ("top", "middle"):
            return (t_pt, s_pt, space_before_pt)
        if total_lines > 6:
            return (t_pt, s_pt, space_before_pt)

    # Geometric inner text bounds
    ss = min(eff_w, eff_h)
    pad_v = max(0.10, min(0.20, 0.11 * ss))
    pad_h = max(0.08, min(0.18, 0.07 * eff_w))
    is_cylinder = node.is_cylinder or node.shape in ("cylinder", "database")
    if is_cylinder:
        pv = pad_v * 0.6
        region_top = 0.25 * ss + pv
        region_bottom = eff_h - 0.125 * ss - pv
    else:
        region_top = pad_v
        region_bottom = eff_h - pad_v
    region_h = max(0.10, region_bottom - region_top)

    has_icon = bool(node.icon or node.icon_emoji)
    icon_sz = max(0.28, min(0.40, 0.26 * ss)) if has_icon else 0.0
    icon_gap = max(0.04, min(0.08, 0.05 * ss)) if has_icon else 0.0
    inner_w = eff_w - 2 * pad_h
    if node.icon_layout == "side" and has_icon:
        text_w = max(0.10, inner_w - icon_sz - icon_gap * 1.5)
    else:
        text_w = max(0.10, inner_w)

    def _line_width_in(text: str, pt: float, bold: bool) -> float:
        em = 0.55 if bold else 0.52
        return len(text) * pt * em / 72.0

    def _calc_content_h(cur_t_pt: float, cur_s_pt: float, cur_sp_pt: float) -> float:
        t_h = sum(max(1, math.ceil(_line_width_in(line, cur_t_pt, True) / text_w)) * cur_t_pt * 1.25 / 72.0 for line in title_lines) if title_lines else (cur_t_pt * 1.25 / 72.0)
        b_h = 0.0
        if all_bullet_lines:
            for b_line in all_bullet_lines:
                lines_cnt = max(1, math.ceil(_line_width_in(b_line, cur_s_pt, False) / text_w))
                b_h += (lines_cnt * cur_s_pt * 1.20 + cur_sp_pt) / 72.0
        kicker_h = (8.0 * 1.25 + 2.0) / 72.0 if node.kicker else 0.0
        if node.icon_layout == "side" and has_icon:
            return max(icon_sz, kicker_h + t_h + b_h)
        else:
            return (icon_sz + icon_gap if has_icon else 0.0) + kicker_h + t_h + b_h

    initial_content_h = _calc_content_h(t_pt, s_pt, space_before_pt)
    occupancy = initial_content_h / region_h

    # Check underfill threshold: initial occupancy < 0.55 (or < 0.85 if forced)
    threshold = 0.85 if is_forced else 0.55
    if occupancy >= threshold:
        return (t_pt, s_pt, space_before_pt)

    # Elastic Upward Scaling Loop
    cur_t = t_pt
    cur_s = s_pt
    cur_sp = space_before_pt

    while cur_s < 12.0:
        cand_s = cur_s + 0.5
        cand_t = min(16.5, cur_t + 0.5)
        # Zero-wrapping check
        wraps = False
        for line in title_lines:
            if _line_width_in(line, cand_t, True) > text_w:
                wraps = True
                break
        if wraps:
            break
        for line in all_bullet_lines:
            if _line_width_in(line, cand_s, False) > text_w:
                wraps = True
                break
        if wraps:
            break

        cand_sp = max(2.0, min(4.0, 2.0 + 2.0 * (cand_s - 9.0) / (12.0 - 9.0)))
        cand_content_h = _calc_content_h(cand_t, cand_s, cand_sp)
        if cand_content_h > 0.85 * region_h:
            break

        cur_s = cand_s
        cur_t = cand_t
        cur_sp = cand_sp

    return (cur_t, cur_s, cur_sp)



class FlowSpec(BaseModel):
    """Routed connector flow, inter-zone channel, or data exchange arrow."""
    id: Optional[str] = None
    source: Optional[str] = None
    target: Optional[str] = None
    role: Optional[str] = None
    source_port: Optional[str] = None  # "right", "left", "top", "bottom", "right_at(2.5)", or (x, y)
    target_port: Optional[str] = None  # "left", "right", "top", "bottom", "left_at(2.5)", or (x, y)
    points: List[List[float]] = Field(default_factory=list)  # explicit waypoints [[x1, y1], [x2, y2], ...]
    stroke_hex: str = "#2563EB"
    stroke_width: float = 2.5
    dashed: bool = False
    dash_pattern: Optional[str] = None
    has_arrow: bool = True
    arrow_type: str = "triangle"
    curve: str = "orthogonal"  # "straight", "orthogonal", "curved"
    label: Optional[str] = None
    label_at: Optional[List[float]] = None  # [x, y]
    label_position: Literal["center", "above", "below", "side", "left", "right", "auto"] = "auto"
    label_offset: Optional[float] = None
    label_bg_hex: Optional[str] = None
    label_text_hex: Optional[str] = None
    label_border_hex: Optional[str] = None
    font_pt: float = 9.0

    def resolved_dash_style(self) -> ResolvedDashStyle:
        """Resolves connector dash style consistently across PPTX, SVG, and Draw.io."""
        return resolve_dash_style(
            self.dashed,
            self.dash_pattern,
            default_pattern="5 3",
            infer_from_pattern=True,
        )

    def model_post_init(self, __context: Any) -> None:
        self.dashed = self.resolved_dash_style().is_dashed
        if self.role and self.role.lower() in DIAGNOSTIC_ROLE_PALETTES:
            palette = DIAGNOSTIC_ROLE_PALETTES[self.role.lower()]
            if self.stroke_hex == "#2563EB":
                self.stroke_hex = palette["stroke"]
            if not self.label_bg_hex:
                self.label_bg_hex = palette["kicker_bg"]
            if not self.label_text_hex:
                self.label_text_hex = palette["text"]
            if not self.label_border_hex:
                self.label_border_hex = palette["stroke"]

        if not self.label_bg_hex or not self.label_text_hex or not self.label_border_hex:
            stroke_upper = (self.stroke_hex or "").upper()
            if stroke_upper in ("#DC2626", "#EF4444", "#B91C1C", "#E11D48"):
                self.label_bg_hex = self.label_bg_hex or "#FEF2F2"
                self.label_text_hex = self.label_text_hex or "#991B1B"
                self.label_border_hex = self.label_border_hex or self.stroke_hex
            elif stroke_upper in ("#D97706", "#F59E0B", "#F97316", "#EA580C"):
                self.label_bg_hex = self.label_bg_hex or "#FFFBEB"
                self.label_text_hex = self.label_text_hex or "#92400E"
                self.label_border_hex = self.label_border_hex or self.stroke_hex
            elif stroke_upper in ("#0284C7", "#0369A1", "#38BDF8"):
                self.label_bg_hex = self.label_bg_hex or "#F0F9FF"
                self.label_text_hex = self.label_text_hex or "#0369A1"
                self.label_border_hex = self.label_border_hex or self.stroke_hex
            elif stroke_upper in ("#16A34A", "#10B981", "#059669"):
                self.label_bg_hex = self.label_bg_hex or "#ECFDF5"
                self.label_text_hex = self.label_text_hex or "#065F46"
                self.label_border_hex = self.label_border_hex or self.stroke_hex
            elif stroke_upper in ("#8B5CF6", "#7C3AED", "#9333EA"):
                self.label_bg_hex = self.label_bg_hex or "#F5F3FF"
                self.label_text_hex = self.label_text_hex or "#6D28D9"
                self.label_border_hex = self.label_border_hex or self.stroke_hex
            else:
                self.label_bg_hex = self.label_bg_hex or "#EFF6FF"
                self.label_text_hex = self.label_text_hex or "#1E40AF"
                self.label_border_hex = self.label_border_hex or self.stroke_hex or "#2563EB"


class BadgeSpec(BaseModel):
    """Standalone warning pill, status indicator, or tag badge."""
    id: Optional[str] = None
    x: float
    y: float
    w: float = 1.4
    h: float = 0.28
    text: str
    bg_hex: str = "#FEF3C7"
    text_hex: str = "#B45309"
    border_hex: str = "#FDE68A"
    font_pt: float = 9.0


class BulletListSpec(BaseModel):
    """Standalone bullet list box for execution steps, milestones, or notes."""
    id: Optional[str] = None
    x: float
    y: float
    w: float = 2.9
    h: float = 1.55
    items: List[str] = Field(default_factory=list)
    font_size: float = 11.5
    font_color: str = "#0F172A"


class DiagramSpec(BaseModel):
    """Top-level declarative diagram architecture specification."""
    id: str = "diagram"
    name: str = "Architecture Diagram"
    theme: str = "metrodata"
    bundle: Optional[str] = None
    lifecycle_status: Optional[Literal["LATEST", "OUTDATED", "SCRATCH"]] = None
    canvas: CanvasConfig = Field(default_factory=CanvasConfig)
    header: HeaderConfig = Field(default_factory=HeaderConfig)
    containers: List[ContainerSpec] = Field(default_factory=list)
    nodes: List[NodeSpec] = Field(default_factory=list)
    flows: List[FlowSpec] = Field(default_factory=list)
    badges: List[BadgeSpec] = Field(default_factory=list)
    bullet_lists: List[BulletListSpec] = Field(default_factory=list)
    layout: Optional[Literal["horizontal", "vertical", "grid", "auto"]] = None
    container_gap: float = 0.55
    allow_dense_typography: bool = False  # Global diagram-level bypass valve for dense appendix slides

    @model_validator(mode="before")
    @classmethod
    def _remap_aliases(cls, data: Any) -> Any:
        if isinstance(data, dict):
            # Remap 'connectors' or 'arrows' to 'flows' if flows is omitted or empty
            if not data.get("flows"):
                if data.get("connectors"):
                    data["flows"] = data["connectors"]
                elif data.get("arrows"):
                    data["flows"] = data["arrows"]
        return data

    def model_post_init(self, __context: Any) -> None:
        unit = (self.canvas.unit or "in").lower().strip()
        for node in self.nodes:
            node._unit = unit
        for container in self.containers:
            container._unit = unit

        try:
            from src.ppt_engine.theme_engine import load_theme
        except ImportError:
            try:
                from ppt_engine.theme_engine import load_theme
            except ImportError:
                load_theme = None

        try:
            from src.ppt_engine.icon_engine import resolve_brand_color
        except ImportError:
            try:
                from ppt_engine.icon_engine import resolve_brand_color
            except ImportError:
                resolve_brand_color = None

        if self.theme and resolve_brand_color is not None:
            loaded_theme = None
            if load_theme is not None:
                try:
                    loaded_theme = load_theme(self.theme)
                except Exception:
                    loaded_theme = None

            def _resolve_color(val: Optional[str]) -> Optional[str]:
                if val and isinstance(val, str) and not val.strip().startswith("#"):
                    try:
                        return resolve_brand_color(val, theme=loaded_theme)
                    except Exception:
                        return val
                return val

            for node in self.nodes:
                if node.stroke_hex and isinstance(node.stroke_hex, str) and not node.stroke_hex.strip().startswith("#"):
                    node.stroke_hex = _resolve_color(node.stroke_hex) or node.stroke_hex
                if node.fill_hex and isinstance(node.fill_hex, str) and not node.fill_hex.strip().startswith("#"):
                    node.fill_hex = _resolve_color(node.fill_hex) or node.fill_hex
                if node.title_color and isinstance(node.title_color, str) and not node.title_color.strip().startswith("#"):
                    node.title_color = _resolve_color(node.title_color) or node.title_color
                if node.subtitle_color and isinstance(node.subtitle_color, str) and not node.subtitle_color.strip().startswith("#"):
                    node.subtitle_color = _resolve_color(node.subtitle_color) or node.subtitle_color
                if node.icon_color and isinstance(node.icon_color, str) and not node.icon_color.strip().startswith("#"):
                    node.icon_color = _resolve_color(node.icon_color)

            for container in self.containers:
                if container.border_hex and isinstance(container.border_hex, str) and not container.border_hex.strip().startswith("#"):
                    container.border_hex = _resolve_color(container.border_hex) or container.border_hex
                if container.fill_hex and isinstance(container.fill_hex, str) and not container.fill_hex.strip().startswith("#"):
                    container.fill_hex = _resolve_color(container.fill_hex) or container.fill_hex
                if container.font_color and isinstance(container.font_color, str) and not container.font_color.strip().startswith("#"):
                    container.font_color = _resolve_color(container.font_color) or container.font_color

            for flow in self.flows:
                if flow.stroke_hex and isinstance(flow.stroke_hex, str) and not flow.stroke_hex.strip().startswith("#"):
                    flow.stroke_hex = _resolve_color(flow.stroke_hex) or flow.stroke_hex
                if flow.label_bg_hex and isinstance(flow.label_bg_hex, str) and not flow.label_bg_hex.strip().startswith("#"):
                    flow.label_bg_hex = _resolve_color(flow.label_bg_hex)
                if flow.label_text_hex and isinstance(flow.label_text_hex, str) and not flow.label_text_hex.strip().startswith("#"):
                    flow.label_text_hex = _resolve_color(flow.label_text_hex)
                if flow.label_border_hex and isinstance(flow.label_border_hex, str) and not flow.label_border_hex.strip().startswith("#"):
                    flow.label_border_hex = _resolve_color(flow.label_border_hex)

            # Run perceptual contrast auto-inversion pass on all nodes and containers after token resolution
            for node in self.nodes:
                if hasattr(node, "apply_contrast_auto_inversion"):
                    node.apply_contrast_auto_inversion()

            for container in self.containers:
                if hasattr(container, "apply_contrast_auto_inversion"):
                    container.apply_contrast_auto_inversion()

        # Run 2D constraint & flexbox auto-layout solver if coordinates are omitted
        try:
            from src.ppt_engine.diagram_v2.layout_solver import needs_auto_layout, solve_diagram_layout
        except ImportError:
            try:
                from .layout_solver import needs_auto_layout, solve_diagram_layout
            except ImportError:
                needs_auto_layout = None  # type: ignore[assignment]
                solve_diagram_layout = None  # type: ignore[assignment]

        if needs_auto_layout is not None and solve_diagram_layout is not None:
            if needs_auto_layout(self):
                solve_diagram_layout(self)

        for node in self.nodes:
            node._unit = unit
        for container in self.containers:
            container._unit = unit

        # Apply comprehensive Readability & Contrast Subsystem pass (WCAG 2.1 compliance,
        # faded text elimination on light backgrounds, borderless layout protection)
        try:
            from src.ppt_engine.diagram_v2.contrast import harmonize_diagram_contrast
        except ImportError:
            try:
                from ppt_engine.diagram_v2.contrast import harmonize_diagram_contrast
            except ImportError:
                try:
                    from .contrast import harmonize_diagram_contrast
                except ImportError:
                    harmonize_diagram_contrast = None

        if harmonize_diagram_contrast is not None:
            try:
                harmonize_diagram_contrast(self)
            except Exception:
                pass


# Backward compatibility and ergonomic aliases
Node = NodeSpec

