"""
Diagram Engine V3 (Sandbox) - Industry Color-Grammar & Luminance Token Engine
=============================================================================
Replaces ad-hoc rainbow role colors with disciplined, theme-aware color grammars:
  - `executive`       : MBB 60-30-10 rule (white canvas, cool-slate structure,
                        1 brand accent on focal nodes, crimson strictly for alerts)
  - `c4_tiered`       : Simon Brown C4 Model (grey external, slate supporting,
                        brand primary core, subtle neutral dashed trust boundaries)
  - `diagnostic`      : Strict RAG status overlay (everything neutral slate except
                        explicit health/risk/migration status roles; never red for security)
  - `categorical_cud` : Okabe-Ito Color Universal Design (colorblind-safe categorical
                        hues mapped to Radix-style fill/kicker/border/text tokens)
  - `legacy`          : Pass-through preserving raw V2 rainbow role colors (for Before demos)

Also generates an automatic, zero-clutter bottom legend bar explaining active color semantics.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Dict, List, Literal, Optional, Sequence, Tuple

from src.ppt_engine.diagram_v2.geometry import GeometryNormalizer
from src.ppt_engine.diagram_v2.models import BadgeSpec, DiagramSpec

ColorMode = Literal["legacy", "executive", "c4_tiered", "diagnostic", "categorical_cud"]
LegendPosition = Literal["auto", "header_strip", "above_footer", "bottom_right", "none"]


@dataclass(frozen=True)
class LuminanceTokenSet:
    """Radix-inspired 5-step accessible token set derived from a single base hue."""

    surface_fill: str   # Step 1-2: Ultra-light card surface tint
    kicker_bg: str      # Step 3-4: Soft kicker/badge pill fill
    border: str         # Step 7-8: Crisp card border & connector stroke
    text_primary: str   # Step 12:  High-contrast title text
    text_muted: str     # Step 11:  Secondary subtitle / badge text


def _parse_rgb(hex_color: Optional[str], default: Tuple[int, int, int] = (37, 99, 235)) -> Tuple[int, int, int]:
    raw = re.sub(r"[^0-9a-fA-F]", "", str(hex_color or ""))
    if len(raw) == 3:
        raw = "".join(c * 2 for c in raw)
    if len(raw) != 6:
        return default
    return int(raw[0:2], 16), int(raw[2:4], 16), int(raw[4:6], 16)


def _blend_hex(c1: str, c2: str, w1: float) -> str:
    """Blends two hex colors: w1 * c1 + (1 - w1) * c2."""
    r1, g1, b1 = _parse_rgb(c1)
    r2, g2, b2 = _parse_rgb(c2)
    w2 = 1.0 - w1
    r = max(0, min(255, int(round(r1 * w1 + r2 * w2))))
    g = max(0, min(255, int(round(g1 * w1 + g2 * w2))))
    b = max(0, min(255, int(round(b1 * w1 + b2 * w2))))
    return f"#{r:02X}{g:02X}{b:02X}"


def make_luminance_tokens(base_hex: str, *, surface_strength: float = 0.06) -> LuminanceTokenSet:
    """Generates WCAG-friendly surface, kicker, border, and text tokens from one core hue."""
    return LuminanceTokenSet(
        surface_fill=_blend_hex(base_hex, "#FFFFFF", surface_strength),
        kicker_bg=_blend_hex(base_hex, "#FFFFFF", 0.14),
        border=base_hex.upper(),
        text_primary="#0F172A",
        text_muted=_blend_hex(base_hex, "#1E293B", 0.45),
    )


# Neutral structural tokens (the 30% backbone of 60-30-10)
_NEUTRAL_CARD = LuminanceTokenSet(
    surface_fill="#FFFFFF",
    kicker_bg="#F1F5F9",
    border="#94A3B8",
    text_primary="#0F172A",
    text_muted="#475569",
)
_EXTERNAL_CARD = LuminanceTokenSet(
    surface_fill="#F8FAFC",
    kicker_bg="#E2E8F0",
    border="#94A3B8",
    text_primary="#1E293B",
    text_muted="#64748B",
)
_SUPPORTING_CARD = LuminanceTokenSet(
    surface_fill="#FFFFFF",
    kicker_bg="#F1F5F9",
    border="#64748B",
    text_primary="#0F172A",
    text_muted="#475569",
)

# Okabe-Ito Color Universal Design (CUD) 2008 — validated colorblind-safe categorical palette
OKABE_ITO: Dict[str, str] = {
    "blue": "#0072B2",
    "bluish_green": "#009E73",
    "orange": "#E69F00",
    "vermilion": "#D55E00",
    "reddish_purple": "#CC79A7",
    "sky_blue": "#56B4E9",
}


def _load_theme_colors(theme_name: Optional[str]) -> Dict[str, str]:
    """Extracts primary brand accent, secondary accent, alert, success, and warning from theme YAML."""
    defaults = {
        "primary": "#0F172A",
        "accent": "#0052CC",
        "accent_secondary": "#0284C7",
        "success": "#059669",
        "warning": "#D97706",
        "danger": "#DC2626",
        "border": "#CBD5E1",
        "surface_muted": "#F8FAFC",
    }
    if not theme_name:
        return defaults
    try:
        from src.ppt_engine.theme_engine import load_theme

        t = load_theme(theme_name)
        if t is not None:
            for k in list(defaults.keys()):
                val = t.get_hex(k, "")
                if val:
                    defaults[k] = val
    except Exception:
        pass
    return defaults


def _box_overlaps(a: Tuple[float, float, float, float], b: Tuple[float, float, float, float], pad: float = 0.04) -> bool:
    ax1, ay1, ax2, ay2 = a
    bx1, by1, bx2, by2 = b
    return not (ax2 + pad <= bx1 or bx2 + pad <= ax1 or ay2 + pad <= by1 or by2 + pad <= ay1)


def _stamp_legend_bar(
    spec: DiagramSpec,
    entries: Sequence[Tuple[str, str, str]],
    *,
    legend_position: LegendPosition = "auto",
    footer_clearance_in: float = 0.45,
) -> Optional[str]:
    """
    Stamps a sleek, collision-aware horizontal Legend bar without overlapping
    long titles, containers/nodes, step indicators, or reserved bottom footers.
    Returns the chosen dock slot name (or None if skipped/no collision-free slot).
    """
    if not entries or legend_position == "none":
        return None
    # Remove any prior auto legend badges
    spec.badges = [b for b in spec.badges if not (b.id or "").startswith("v3_legend_")]

    norm = GeometryNormalizer(
        canvas_width=spec.canvas.width,
        canvas_height=spec.canvas.height,
        canvas_unit=spec.canvas.unit,
    )
    cw_in = norm.canvas_width * norm.scale_to_in_x
    ch_in = norm.canvas_height * norm.scale_to_in_y
    inv_x = 1.0 / (norm.scale_to_in_x or 1.0)
    inv_y = 1.0 / (norm.scale_to_in_y or 1.0)

    chip_h_in = 0.24
    gap_in = 0.10

    chips: List[Tuple[str, str, str, float]] = []
    for label, border_h, fill_h in entries[:5]:
        w_in = max(1.10, min(2.35, len(label) * 0.065 + 0.28))
        chips.append((label, border_h, fill_h, w_in))

    total_w = sum(c[3] for c in chips) + gap_in * max(0, len(chips) - 1)
    # Shrink proportionally if wider than usable horizontal span
    max_span = max(2.0, cw_in - 0.90)
    if total_w > max_span:
        scale_f = max_span / total_w
        chips = [(lbl, bh, fh, round(w * scale_f, 3)) for lbl, bh, fh, w in chips]
        total_w = sum(c[3] for c in chips) + gap_in * max(0, len(chips) - 1)

    # Gather existing obstacle bounding boxes in inches
    obstacles: List[Tuple[float, float, float, float]] = []
    for c in spec.containers:
        if None not in (c.x, c.y, c.w, c.h):
            b = norm.to_inches(c.x, c.y, c.w, c.h)
            obstacles.append((b.x, b.y, b.x2, b.y2))
    for n in spec.nodes:
        if None not in (n.x, n.y, n.w, n.h):
            b = norm.to_inches(n.x, n.y, n.w, n.h)
            obstacles.append((b.x, b.y, b.x2, b.y2))
    for bdg in spec.badges:
        b = norm.to_inches(bdg.x, bdg.y, bdg.w, bdg.h)
        obstacles.append((b.x, b.y, b.x2, b.y2))

    # Candidate docks: (slot_name, x_in, y_in)
    right_x = max(0.45, cw_in - total_w - 0.45)
    left_x = 0.45
    footer_limit_y = ch_in - max(0.0, float(footer_clearance_in))

    candidate_docks: Dict[str, Tuple[float, float]] = {
        # Tucked neatly below subtitle (~1.05") and above standard container top (~1.40")
        "header_strip": (right_x, 1.07),
        # Strictly above the reserved footer/takeaway band
        "above_footer": (right_x, max(1.10, footer_limit_y - chip_h_in - 0.04)),
        # Bottom-right fallback (used when no footer band is reserved or requested explicitly)
        "bottom_right": (right_x, max(1.10, ch_in - chip_h_in - 0.12)),
    }

    if legend_position == "auto":
        order = ["header_strip", "above_footer", "bottom_right"]
    else:
        order = [legend_position]

    chosen_slot: Optional[str] = None
    chosen_xy: Optional[Tuple[float, float]] = None

    for slot in order:
        cx, cy = candidate_docks[slot]
        # Respect footer clearance automatically in 'auto' mode for bottom_right
        if legend_position == "auto" and slot == "bottom_right" and (cy + chip_h_in) > footer_limit_y + 0.02:
            # Allow bottom_right only if containers leave room and user has minimal footer
            if footer_clearance_in >= 0.40:
                continue
        rect = (cx, cy, cx + total_w, cy + chip_h_in)
        if not any(_box_overlaps(rect, obs, pad=0.03) for obs in obstacles):
            chosen_slot = slot
            chosen_xy = (cx, cy)
            break
        # Try left-aligned variant of the same strip if right-aligned collided with a badge
        rect_l = (left_x, cy, left_x + total_w, cy + chip_h_in)
        if not any(_box_overlaps(rect_l, obs, pad=0.03) for obs in obstacles):
            chosen_slot = slot
            chosen_xy = (left_x, cy)
            break

    # If user explicitly forced a non-auto slot, place it there even if tight; in 'auto', skip on collision!
    if chosen_xy is None:
        if legend_position != "auto":
            chosen_slot = legend_position
            chosen_xy = candidate_docks[legend_position]
        else:
            return None

    cur_x, y_in = chosen_xy
    for idx, (label, border_h, fill_h, w_in) in enumerate(chips):
        text_hex = _blend_hex(border_h, "#0F172A", 0.55)
        spec.badges.append(
            BadgeSpec(
                id=f"v3_legend_{idx}",
                x=round(cur_x * inv_x, 3),
                y=round(y_in * inv_y, 3),
                w=round(w_in * inv_x, 3),
                h=round(chip_h_in * inv_y, 3),
                text=label,
                bg_hex=fill_h,
                text_hex=text_hex,
                border_hex=border_h,
                font_pt=8.0,
            )
        )
        cur_x += w_in + gap_in
    return chosen_slot


def apply_color_grammar(
    spec: DiagramSpec,
    mode: ColorMode = "executive",
    *,
    colorblind_safe: bool = False,
    show_legend: bool = True,
    legend_position: LegendPosition = "auto",
    footer_clearance_in: float = 0.45,
) -> DiagramSpec:
    """
    Applies a disciplined, industry-standard color grammar to a copy of `spec`.
    Respects `spec.theme` so switching themes cleanly re-skins the entire diagram.
    When `colorblind_safe=True`, overrides `mode` with Okabe-Ito `categorical_cud`.
    """
    out = spec.model_copy(deep=True)
    effective_mode: ColorMode = "categorical_cud" if colorblind_safe else mode
    if effective_mode == "legacy":
        return out

    theme_cols = _load_theme_colors(out.theme)
    brand_accent = theme_cols["accent"]
    brand_secondary = theme_cols["accent_secondary"]
    alert_hex = theme_cols["danger"]
    warn_hex = theme_cols["warning"]
    ok_hex = theme_cols["success"]
    # If the brand's own primary accent is already red (e.g. brickred), separate alerts into burnt amber
    br, bg, bb = _parse_rgb(brand_accent)
    if br > 180 and bg < 70 and bb < 70:
        alert_hex = warn_hex

    brand_tok = make_luminance_tokens(brand_accent, surface_strength=0.07)
    sec_tok = make_luminance_tokens(brand_secondary, surface_strength=0.05)
    alert_tok = make_luminance_tokens(alert_hex, surface_strength=0.07)
    warn_tok = make_luminance_tokens(warn_hex, surface_strength=0.07)
    ok_tok = make_luminance_tokens(ok_hex, surface_strength=0.07)

    legend_map: Dict[str, Tuple[str, str]] = {}

    def _apply_tok_to_node(node, tok: LuminanceTokenSet, stroke_w: Optional[float] = None) -> None:
        node.role = None  # Prevent legacy rainbow lookup from overriding token
        node.stroke_hex = tok.border
        node.fill_hex = tok.surface_fill
        node.title_color = tok.text_primary
        node.subtitle_color = "#475569"
        if stroke_w is not None:
            node.stroke_width = stroke_w

    def _apply_flow_color(flow, stroke_hex: str, *, width: Optional[float] = None) -> None:
        flow.role = None
        flow.stroke_hex = stroke_hex
        flow.label_border_hex = stroke_hex
        flow.label_bg_hex = _blend_hex(stroke_hex, "#FFFFFF", 0.12)
        flow.label_text_hex = _blend_hex(stroke_hex, "#0F172A", 0.50)
        if width is not None:
            flow.stroke_width = width

    # --- MODE 1: EXECUTIVE CONSULTING (MBB 60-30-10) ---
    if effective_mode == "executive":
        out.canvas.background = "#FFFFFF"
        out.header.red_hex = alert_hex
        out.header.blue_hex = brand_accent

        # Containers: restrained neutral slate boundaries (only hero/boundary gets subtle brand tint)
        for c in out.containers:
            role_l = (c.role or "").lower()
            if role_l in ("boundary", "active", "core", "target"):
                c.border_hex = _blend_hex(brand_accent, "#94A3B8", 0.55)
                c.fill_hex = _blend_hex(brand_accent, "#FFFFFF", 0.03)
                c.font_color = _blend_hex(brand_accent, "#334155", 0.50)
                if c.tag_badge:
                    c.tag_bg_hex = brand_tok.kicker_bg
                    c.tag_text_hex = brand_tok.text_muted
            else:
                c.border_hex = "#CBD5E1"
                c.fill_hex = "#F8FAFC"
                c.font_color = "#64748B"
                if c.tag_badge:
                    c.tag_bg_hex = "#F1F5F9"
                    c.tag_text_hex = "#475569"

        # Nodes: 30% neutral slate structure, ONLY 10% brand focal + <5% alert
        hero_roles = {"gateway", "orchestration", "compute", "active", "target", "core"}
        alert_roles = {"defect", "bottleneck", "p1"}

        for n in out.nodes:
            role_l = (n.role or "").lower()
            if role_l in alert_roles:
                _apply_tok_to_node(n, alert_tok, stroke_w=2.6)
                legend_map["Risk / Alert"] = (alert_tok.border, alert_tok.surface_fill)
            elif role_l in hero_roles:
                _apply_tok_to_node(n, brand_tok, stroke_w=2.4)
                legend_map["Core Platform (Focus)"] = (brand_tok.border, brand_tok.surface_fill)
            else:
                _apply_tok_to_node(n, _NEUTRAL_CARD, stroke_w=1.6)
                legend_map["Supporting / External"] = (_NEUTRAL_CARD.border, _NEUTRAL_CARD.surface_fill)

        for fl in out.flows:
            role_l = (fl.role or "").lower()
            if role_l in alert_roles or fl.dashed:
                _apply_flow_color(fl, alert_hex, width=2.4)
                legend_map["Exception / Risk Flow"] = (alert_hex, alert_tok.surface_fill)
            else:
                _apply_flow_color(fl, brand_accent, width=2.0)

    # --- MODE 2: C4 MODEL / STRUCTURAL TIERING ---
    elif effective_mode == "c4_tiered":
        out.canvas.background = "#FFFFFF"
        out.header.red_hex = alert_hex
        out.header.blue_hex = brand_accent

        for c in out.containers:
            c.border_hex = "#CBD5E1"
            c.fill_hex = "#F8FAFC"
            c.font_color = "#475569"
            if c.tag_badge:
                c.tag_bg_hex = "#F1F5F9"
                c.tag_text_hex = "#475569"

        for n in out.nodes:
            role_l = (n.role or "").lower()
            if role_l in ("ingress", "neutral", "source"):
                _apply_tok_to_node(n, _EXTERNAL_CARD, stroke_w=1.5)
                legend_map["External System"] = (_EXTERNAL_CARD.border, _EXTERNAL_CARD.surface_fill)
            elif role_l in ("database", "lakehouse", "security", "wait"):
                _apply_tok_to_node(n, _SUPPORTING_CARD, stroke_w=1.8)
                legend_map["Data & Governance"] = (_SUPPORTING_CARD.border, _SUPPORTING_CARD.surface_fill)
            elif role_l in ("defect", "bottleneck", "p1"):
                _apply_tok_to_node(n, alert_tok, stroke_w=2.5)
                legend_map["Bottleneck / Issue"] = (alert_tok.border, alert_tok.surface_fill)
            else:
                _apply_tok_to_node(n, brand_tok, stroke_w=2.3)
                legend_map["Core Platform Tier"] = (brand_tok.border, brand_tok.surface_fill)

        for fl in out.flows:
            role_l = (fl.role or "").lower()
            if role_l in ("defect", "bottleneck", "p1") or fl.dashed:
                _apply_flow_color(fl, alert_hex, width=2.3)
            else:
                _apply_flow_color(fl, "#475569", width=1.9)

    # --- MODE 3: DIAGNOSTIC / STRICT RAG STATUS ---
    elif effective_mode == "diagnostic":
        out.canvas.background = "#FFFFFF"
        for c in out.containers:
            c.border_hex = "#CBD5E1"
            c.fill_hex = "#F8FAFC"
            c.font_color = "#64748B"

        for n in out.nodes:
            role_l = (n.role or "").lower()
            if role_l in ("defect", "bottleneck", "p1"):
                _apply_tok_to_node(n, alert_tok, stroke_w=2.6)
                legend_map["Defect / Outage"] = (alert_tok.border, alert_tok.surface_fill)
            elif role_l in ("wait", "sync", "boundary"):
                _apply_tok_to_node(n, warn_tok, stroke_w=2.2)
                legend_map["Attention / Gate"] = (warn_tok.border, warn_tok.surface_fill)
            elif role_l in ("target", "reconciled", "code"):
                _apply_tok_to_node(n, ok_tok, stroke_w=2.4)
                legend_map["Target / Healthy"] = (ok_tok.border, ok_tok.surface_fill)
            elif role_l in ("active",):
                _apply_tok_to_node(n, brand_tok, stroke_w=2.3)
                legend_map["Active Change"] = (brand_tok.border, brand_tok.surface_fill)
            else:
                # Security, databases, gateways, sources stay calm neutral slate!
                _apply_tok_to_node(n, _NEUTRAL_CARD, stroke_w=1.5)
                legend_map["Unchanged Baseline"] = (_NEUTRAL_CARD.border, _NEUTRAL_CARD.surface_fill)

        for fl in out.flows:
            role_l = (fl.role or "").lower()
            if role_l in ("defect", "bottleneck", "p1"):
                _apply_flow_color(fl, alert_hex, width=2.5)
            elif role_l in ("target", "reconciled"):
                _apply_flow_color(fl, ok_hex, width=2.4)
            else:
                _apply_flow_color(fl, "#64748B", width=1.8)

    # --- MODE 4: CATEGORICAL COLORBLIND-SAFE (OKABE-ITO CUD) ---
    elif effective_mode == "categorical_cud":
        out.canvas.background = "#FFFFFF"
        out.header.red_hex = OKABE_ITO["vermilion"]
        out.header.blue_hex = OKABE_ITO["blue"]

        for c in out.containers:
            c.border_hex = "#CBD5E1"
            c.fill_hex = "#F8FAFC"
            c.font_color = "#475569"
            if c.tag_badge:
                c.tag_bg_hex = "#F1F5F9"
                c.tag_text_hex = "#475569"

        cud_blue = make_luminance_tokens(OKABE_ITO["blue"], surface_strength=0.07)
        cud_teal = make_luminance_tokens(OKABE_ITO["bluish_green"], surface_strength=0.07)
        cud_orange = make_luminance_tokens(OKABE_ITO["orange"], surface_strength=0.08)
        cud_purple = make_luminance_tokens(OKABE_ITO["reddish_purple"], surface_strength=0.08)
        cud_verm = make_luminance_tokens(OKABE_ITO["vermilion"], surface_strength=0.07)

        for n in out.nodes:
            role_l = (n.role or "").lower()
            if role_l in ("ingress", "source"):
                _apply_tok_to_node(n, cud_blue, stroke_w=2.0)
                legend_map["Producers (CUD Blue)"] = (cud_blue.border, cud_blue.surface_fill)
            elif role_l in ("gateway", "orchestration", "compute", "active"):
                _apply_tok_to_node(n, cud_purple, stroke_w=2.2)
                legend_map["Core Routing (CUD Purple)"] = (cud_purple.border, cud_purple.surface_fill)
            elif role_l in ("wait", "boundary", "sync"):
                _apply_tok_to_node(n, cud_orange, stroke_w=2.0)
                legend_map["Governance (CUD Amber)"] = (cud_orange.border, cud_orange.surface_fill)
            elif role_l in ("defect", "bottleneck", "p1", "security"):
                _apply_tok_to_node(n, cud_verm, stroke_w=2.2)
                legend_map["Compliance / Alert (CUD Vermilion)"] = (cud_verm.border, cud_verm.surface_fill)
            else:
                _apply_tok_to_node(n, cud_teal, stroke_w=2.0)
                legend_map["Storage & ML (CUD Teal)"] = (cud_teal.border, cud_teal.surface_fill)

        for fl in out.flows:
            role_l = (fl.role or "").lower()
            if role_l in ("defect", "bottleneck", "p1") or fl.dashed:
                _apply_flow_color(fl, OKABE_ITO["vermilion"], width=2.5)
            else:
                _apply_flow_color(fl, OKABE_ITO["blue"], width=2.0)

    if show_legend and legend_map and legend_position != "none":
        _stamp_legend_bar(
            out,
            [(lbl, b_hex, f_hex) for lbl, (b_hex, f_hex) in legend_map.items()],
            legend_position=legend_position,
            footer_clearance_in=footer_clearance_in,
        )

    return out
