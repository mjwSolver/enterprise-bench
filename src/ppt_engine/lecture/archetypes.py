"""Lecture Archetype Renderers (`src/ppt_engine/lecture/archetypes.py`).

[MJW/AGY]
- Full parity for all 14 golden Week 12 baseline archetypes, upgraded to:
  * Locked Slide Master layouts (`Lecture Cover`, `Lecture Content`, `Lecture Dark`)
  * `CanvasSlot(x, y, w, h)` decoupled vertical reclamation
  * Inline rich text (`**bold**`, `` `code` ``, automatic `Term: definition` bolding)
  * Native OOXML tables with crisp 0.75 pt hairlines and auto-sized rows
  * Monospace syntax-highlighted Python code blocks & monospace Excel formulas
  * Hybrid visual slots: pass through prepared PNGs OR render native OOXML charts
- Plus new v0.1 Week 13 Capstone open-editorial & pacing archetypes:
  * `section_divider` (full-bleed Cobalt `#1B4EC4` module breather)
  * `open_concept` (borderless asymmetric split with vertical accent hairline)
  * `open_statement` (high-impact classroom question / thesis breather)
  * `chart_full` / `chart_and_note` (explicit native OOXML chart aliases)
"""

from __future__ import annotations

from pathlib import Path
from typing import Any, Callable, Dict, List, Optional

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Pt

from src.ppt_engine.theme_engine import Theme

from .brand import add_logo_strip_left, get_image_ratio, resolve_asset_path
from .chrome import (
    add_rect,
    apply_content_chrome,
    fit_image_cover,
    fit_image_in_box,
    new_slide,
    write_speaker_notes,
)
from .models import DEFAULT_MARGIN_X, SLIDE_H_IN, SLIDE_W_IN, BrandPack
from .ooxml_helpers import build_clean_native_table, build_native_chart
from .typography import (
    add_highlighted_code_box,
    add_rich_bullets,
    add_rich_textbox,
    enforce_projector_floor,
    estimate_text_height_in,
)
from .vector_geom import (
    COBALT_HEX,
    NAVY_HEX,
    PERIWINKLE_HEX,
    draw_bottom_left_hex_cluster,
    draw_icon_ring,
    draw_micro_hex_bullet,
    draw_periwinkle_rule,
)

ArchetypeRenderer = Callable[[Presentation, Theme, BrandPack, Dict[str, Any], List[Path]], None]


def _new_content_slide(
    prs: Presentation,
    theme: Theme,
    brand: BrandPack,
    spec: Dict[str, Any],
    default_mode: str = "content_hex_top",
    title_pt: float = 24.0,
) -> Any:
    """Create a content slide using `spec['layout_mode']` or `default_mode` and return `(slide, slot)`."""
    layout_mode = spec.get("layout_mode", default_mode)
    slide = new_slide(prs, theme, brand, mode=layout_mode)
    slot = apply_content_chrome(slide, theme, brand, spec, layout_mode=layout_mode, title_pt=title_pt)
    return slide, slot


def _apply_adjustable_bottom_hex(slide: Any, spec: Dict[str, Any], default_mode: str = "content_hex_bl") -> str:
    """Resolve layout mode for bottom-left hex slides and draw editable hexes when customized."""
    show_hex = bool(spec.get("bottom_hex", True))
    offset = spec.get("bottom_hex_offset")
    scale = spec.get("bottom_hex_scale")
    has_custom = offset is not None or scale is not None
    if not show_hex or has_custom:
        return "content_minimal"
    return spec.get("layout_mode", default_mode)


def _draw_custom_bottom_hex_if_needed(slide: Any, spec: Dict[str, Any]) -> None:
    show_hex = bool(spec.get("bottom_hex", True))
    offset = spec.get("bottom_hex_offset")
    scale = spec.get("bottom_hex_scale")
    if show_hex and (offset is not None or scale is not None):
        dx = float(offset[0]) if isinstance(offset, (list, tuple)) and len(offset) >= 1 else 0.0
        dy = float(offset[1]) if isinstance(offset, (list, tuple)) and len(offset) >= 2 else 0.0
        sc = float(scale) if scale is not None else 1.0
        draw_bottom_left_hex_cluster(
            slide.shapes,
            dark=False,
            x_offset=dx,
            y_offset=dy,
            scale=sc,
            name_prefix="brand_hex_bl",
        )


def _is_open_style(spec: Dict[str, Any]) -> bool:
    """Return True when deck/slide style is `open` (default), False for `wireframe`."""
    return str(spec.get("style", "open")).strip().lower() != "wireframe"


def _render_visual_in_box(
    slide: Any,
    theme: Theme,
    spec: Dict[str, Any],
    search_dirs: List[Path],
    x: float,
    y: float,
    w: float,
    h: float,
    pad: float = 0.14,
    framed: bool = True,
) -> None:
    """Hybrid visual slot: renders prepared PNG if `image` is provided, else native OOXML `chart`."""
    if framed:
        add_rect(
            slide,
            x,
            y,
            w,
            h,
            fill_color=theme.get_rgb("surface"),
            border_color=theme.get_rgb("border"),
            border_pt=1.0,
            name="visual_frame",
        )
    if spec.get("image"):
        img_path = resolve_asset_path(spec["image"], search_dirs)
        fit_image_in_box(slide, img_path, x, y, w, h, pad=pad, name="visual_plot_png")
    elif spec.get("chart"):
        build_native_chart(slide, theme, x + pad, y + pad, w - 2 * pad, h - 2 * pad, spec["chart"])


# ---------------------------------------------------------------------------
# 1. Cover & Section / Open-Editorial Archetypes
# ---------------------------------------------------------------------------

def render_cover(
    prs: Presentation, theme: Theme, brand: BrandPack, spec: Dict[str, Any], search_dirs: List[Path]
) -> None:
    """Capstone S01-faithful open white cover with right multi-hex cascade & bottom-left Cobalt wedge."""
    slide = new_slide(prs, theme, brand, mode="cover")
    hdr_font = theme.ppt_font_family_header
    body_font = theme.ppt_font_family
    min_pt = enforce_projector_floor(12.0, theme)

    if not brand.has_master:
        add_logo_strip_left(slide.shapes, brand.logos_light, x_start=0.28, y=0.18, height=0.52, gap=0.22)

    # Clear of right-edge multi-hex cascade (x < 9.15") and bottom-left Cobalt wedge (y < 6.20")
    x0 = 0.78
    text_w = 8.10

    if spec.get("eyebrow"):
        add_rich_textbox(slide, x0, 1.28, text_w, 0.36, str(spec["eyebrow"]).upper(), body_font, 13.0, theme.get_rgb("accent"), bold=True, rich=False, name="cover_eyebrow")

    title_y = 1.65 if spec.get("eyebrow") else 1.48
    add_rich_textbox(slide, x0, title_y, text_w, 2.38, spec.get("title", ""), hdr_font, 44.0, theme.get_rgb("primary"), bold=True, line_spacing=1.06, rich=False, name="cover_title")

    course_y = 4.10
    if spec.get("course_line"):
        add_rich_textbox(slide, x0, course_y, text_w, 0.48, spec["course_line"], hdr_font, 20.0, theme.get_rgb("accent"), bold=True, rich=False, name="cover_course")
        course_y += 0.56
    if spec.get("subtitle"):
        add_rich_textbox(slide, x0, course_y, text_w, 0.72, spec["subtitle"], body_font, 15.5, theme.get_rgb("secondary"), line_spacing=1.22, name="cover_subtitle")
        course_y += 0.78
    if spec.get("callout_text"):
        # Size callout bar tightly to text height and vertically center text against the bar
        callout_w = text_w - 0.30
        est_c_h = estimate_text_height_in(str(spec["callout_text"]), 13.5, callout_w, line_spacing=1.20, buffer=1.10)
        callout_h = max(0.46, min(0.86, est_c_h + 0.10))
        bar_y = course_y + 0.04
        add_rect(slide, x0, bar_y, 0.07, callout_h, fill_color=theme.get_rgb("accent"), name="cover_callout_bar")
        add_rich_textbox(
            slide,
            x0 + 0.22,
            bar_y,
            callout_w,
            callout_h,
            spec["callout_text"],
            body_font,
            13.5,
            theme.get_rgb("primary"),
            bold=True,
            valign=MSO_ANCHOR.MIDDLE,
            line_spacing=1.20,
            rich=False,
            name="cover_callout_text",
        )
    elif spec.get("portal_line") and not brand.cover_wedge_text:
        add_rich_textbox(slide, x0, 5.55, text_w, 0.38, spec["portal_line"], body_font, 14.0, theme.get_rgb("muted"), bold=True, rich=False, name="cover_portal")

    write_speaker_notes(slide, spec.get("notes"))


def render_section_divider(
    prs: Presentation, theme: Theme, brand: BrandPack, spec: Dict[str, Any], search_dirs: List[Path]
) -> None:
    """Full-bleed Cobalt `#1B4EC4` section/module breather (Week 13 Capstone S09/S11 DNA)."""
    slide = new_slide(prs, theme, brand, mode="cobalt_statement")
    hdr_font = theme.ppt_font_family_header
    body_font = theme.ppt_font_family
    min_pt = enforce_projector_floor(12.0, theme)

    if not brand.has_master:
        add_logo_strip_left(slide.shapes, brand.logos_dark, x_start=0.28, y=0.16, height=0.38, gap=0.16)

    module_num = spec.get("module_num", "")
    eyebrow = spec.get("eyebrow") or spec.get("tracker") or ""
    if module_num:
        add_rich_textbox(slide, 0.85, 1.55, 3.0, 0.90, str(module_num), hdr_font, 52.0, RGBColor(0xBF, 0xDB, 0xFE), bold=True, rich=False, name="divider_num")
    if eyebrow:
        add_rich_textbox(slide, 0.85, 2.55 if module_num else 2.15, 10.5, 0.40, str(eyebrow).upper(), body_font, 14.0, RGBColor(0xBF, 0xDB, 0xFE), bold=True, rich=False, name="divider_eyebrow")

    title_y = 3.00 if module_num else 2.65
    add_rich_textbox(
        slide,
        0.85,
        title_y,
        11.2,
        1.55,
        spec.get("title", ""),
        hdr_font,
        42.0,
        RGBColor(0xFF, 0xFF, 0xFF),
        bold=True,
        line_spacing=1.08,
        rich=False,
        name="divider_title",
    )
    # Signature Capstone S11 thin horizontal white/periwinkle accent rule
    draw_periwinkle_rule(slide, 0.85, title_y + 1.62, 11.6, 0.025, color_hex="93C5FD", name="divider_rule")
    if spec.get("subtitle"):
        add_rich_textbox(
            slide,
            0.85,
            title_y + 1.88,
            10.2,
            0.95,
            spec["subtitle"],
            body_font,
            17.0,
            RGBColor(0xE0, 0xF2, 0xFE),
            line_spacing=1.25,
            rich=False,
            name="divider_subtitle",
        )
    if "id" in spec:
        add_rich_textbox(
            slide,
            DEFAULT_MARGIN_X,
            7.04,
            0.90,
            0.34,
            f"{int(spec['id']):02d}",
            body_font,
            min_pt,
            RGBColor(0xBF, 0xDB, 0xFE),
            bold=True,
            align=PP_ALIGN.LEFT,
            rich=False,
            name="divider_page_num",
        )
    write_speaker_notes(slide, spec.get("notes"))


def render_open_concept(
    prs: Presentation, theme: Theme, brand: BrandPack, spec: Dict[str, Any], search_dirs: List[Path]
) -> None:
    """Week 13 open-editorial borderless split: oversized concept left, thin rule, open points/visual right."""
    slide, slot = _new_content_slide(prs, theme, brand, spec)
    hdr_font = theme.ppt_font_family_header
    body_font = theme.ppt_font_family
    mono_font = theme.ppt_font_family_mono

    left_slot, right_slot = slot.split_horizontal(left_ratio=float(spec.get("split_ratio", 0.44)), gap=0.55)

    # Left open typographic column (zero border box)
    if spec.get("left_eyebrow"):
        add_rich_textbox(slide, left_slot.x, left_slot.y + 0.15, left_slot.w, 0.34, spec["left_eyebrow"].upper(), body_font, 12.5, theme.get_rgb("accent"), bold=True, rich=False, name="open_left_eyebrow")
    add_rich_textbox(
        slide,
        left_slot.x,
        left_slot.y + 0.60,
        left_slot.w,
        1.80,
        spec.get("left_heading", ""),
        hdr_font,
        30.0,
        theme.get_rgb("primary"),
        bold=True,
        line_spacing=1.12,
        rich=False,
        name="open_left_heading",
    )
    if spec.get("left_body"):
        add_rich_textbox(
            slide,
            left_slot.x,
            left_slot.y + 2.50,
            left_slot.w,
            max(1.0, left_slot.h - 2.60),
            spec["left_body"],
            body_font,
            15.0,
            theme.get_rgb("secondary"),
            lead_color=theme.get_rgb("primary"),
            mono_font=mono_font,
            line_spacing=1.32,
            name="open_left_body",
        )

    # Thin vertical cobalt rule (replaces heavy card borders)
    rule_x = left_slot.right + 0.25
    add_rect(slide, rule_x, slot.y + 0.20, 0.03, slot.h - 0.40, fill_color=theme.get_rgb("accent"), name="open_vertical_rule")

    # Right open column: either visual (PNG/native chart) or borderless bullets
    if spec.get("image") or spec.get("chart"):
        _render_visual_in_box(slide, theme, spec, search_dirs, right_slot.x, right_slot.y + 0.10, right_slot.w, right_slot.h - 0.20, pad=0.08, framed=False)
    else:
        cur_y = right_slot.y + 0.20
        if spec.get("right_heading"):
            add_rich_textbox(slide, right_slot.x, cur_y, right_slot.w, 0.50, spec["right_heading"], hdr_font, 20.0, theme.get_rgb("primary"), bold=True, rich=False, name="open_right_heading")
            cur_y += 0.66
        if spec.get("bullets"):
            add_rich_bullets(
                slide,
                right_slot.x,
                cur_y,
                right_slot.w,
                max(1.0, right_slot.bottom - cur_y - 0.10),
                spec["bullets"],
                body_font,
                14.5,
                theme.get_rgb("secondary"),
                lead_color=theme.get_rgb("primary"),
                mono_font=mono_font,
                space_after_pt=14.0,
                line_spacing=1.28,
                name="open_right_bullets",
            )


def render_open_statement(
    prs: Presentation, theme: Theme, brand: BrandPack, spec: Dict[str, Any], search_dirs: List[Path]
) -> None:
    """High-impact borderless question / thesis breather (light or Cobalt `#1B4EC4` surface)."""
    dark = bool(spec.get("dark", False))
    override = theme.get_rgb("accent") if dark else None
    slide = new_slide(prs, theme, brand, mode="dark" if dark else "content", override_bg=override)
    hdr_font = theme.ppt_font_family_header
    body_font = theme.ppt_font_family

    fg_main = RGBColor(0xFF, 0xFF, 0xFF) if dark else theme.get_rgb("primary")
    fg_sub = RGBColor(0xE0, 0xF2, 0xFE) if dark else theme.get_rgb("secondary")
    fg_accent = theme.get_rgb("border") if dark else theme.get_rgb("accent")

    if spec.get("eyebrow"):
        add_rich_textbox(slide, 1.10, 1.85, 11.1, 0.42, spec["eyebrow"].upper(), body_font, 14.0, fg_accent, bold=True, rich=False, name="stmt_eyebrow")
    add_rich_textbox(slide, 1.10, 2.40, 11.1, 2.40, spec.get("statement", spec.get("title", "")), hdr_font, 38.0, fg_main, bold=True, line_spacing=1.12, rich=False, name="stmt_headline")
    if spec.get("supporting"):
        add_rich_textbox(slide, 1.10, 5.05, 10.2, 1.10, spec["supporting"], body_font, 16.0, fg_sub, line_spacing=1.30, rich=False, name="stmt_supporting")
    write_speaker_notes(slide, spec.get("notes"))


# ---------------------------------------------------------------------------
# 2. Golden Baseline Archetypes (100% Parity + Upgraded Primitives)
# ---------------------------------------------------------------------------

def render_three_cards(
    prs: Presentation, theme: Theme, brand: BrandPack, spec: Dict[str, Any], search_dirs: List[Path]
) -> None:
    slide, slot = _new_content_slide(prs, theme, brand, spec)
    min_pt = enforce_projector_floor(12.0, theme)

    cards = spec["cards"]
    open_style = _is_open_style(spec) or bool(spec.get("open_style", False))
    gap = 0.64 if open_style else 0.36
    card_w = (slot.w - gap * (len(cards) - 1)) / max(1, len(cards))
    card_y = slot.y + 0.14
    card_h = min(4.35, slot.h - 0.24)
    has_any_meta = any(bool(c.get("meta")) for c in cards)
    if open_style:
        max_body_h = max(
            (estimate_text_height_in(str(c.get("body") or ""), 13.0, max(1.5, card_w), line_spacing=1.28) for c in cards),
            default=1.0,
        )
        rule_h = card_h - 0.36 if has_any_meta else min(card_h - 0.36, max(1.85, 1.55 + max_body_h))
    else:
        rule_h = card_h - 0.36

    for i, c in enumerate(cards):
        x = slot.x + i * (card_w + gap)
        focal = bool(c.get("focal"))
        if open_style:
            if i > 0:
                draw_periwinkle_rule(slide, x - gap / 2.0 - 0.0125, card_y + 0.18, 0.025, rule_h, color_hex=PERIWINKLE_HEX, name=f"card_{i}_rule")
            pad_x = 0.0
        else:
            fill = theme.get_rgb("surface_muted") if focal else theme.get_rgb("surface")
            border = theme.get_rgb("accent") if focal else theme.get_rgb("border")
            add_rect(slide, x, card_y, card_w, card_h, fill_color=fill, border_color=border, border_pt=1.75 if focal else 1.0, name=f"card_{i}_bg")
            pad_x = 0.26

        add_rich_textbox(slide, x + pad_x, card_y + 0.28, card_w - 2 * pad_x, 0.34, c["eyebrow"], theme.ppt_font_family, min_pt, theme.get_rgb("accent"), bold=True, rich=False, name=f"card_{i}_eyebrow")
        add_rich_textbox(slide, x + pad_x, card_y + 0.74, card_w - 2 * pad_x, 0.56, c["heading"], theme.ppt_font_family_header, 19.0, theme.get_rgb("primary"), bold=True, rich=False, name=f"card_{i}_heading")
        add_rich_textbox(
            slide,
            x + pad_x,
            card_y + 1.48,
            card_w - 2 * pad_x,
            max(0.8, card_h - 2.30),
            c["body"],
            theme.ppt_font_family,
            13.0,
            theme.get_rgb("secondary"),
            lead_color=theme.get_rgb("primary"),
            mono_font=theme.ppt_font_family_mono,
            line_spacing=1.28,
            name=f"card_{i}_body",
        )
        if c.get("meta"):
            add_rect(slide, x + pad_x, card_y + card_h - 0.76, card_w - 2 * pad_x, 0.015, fill_color=theme.get_rgb("border"), name=f"card_{i}_meta_rule")
            add_rich_textbox(slide, x + pad_x, card_y + card_h - 0.62, card_w - 2 * pad_x, 0.42, c["meta"], theme.ppt_font_family, min_pt, theme.get_rgb("primary"), bold=True, rich=False, name=f"card_{i}_meta")


def render_two_cards(
    prs: Presentation, theme: Theme, brand: BrandPack, spec: Dict[str, Any], search_dirs: List[Path]
) -> None:
    slide, slot = _new_content_slide(prs, theme, brand, spec)
    min_pt = enforce_projector_floor(12.0, theme)

    cards = spec["cards"]
    open_style = _is_open_style(spec)
    gap = 0.80 if open_style else 0.42
    card_w = (slot.w - gap) / 2.0
    card_y = slot.y + 0.12
    card_h = min(4.55, slot.h - 0.22)

    for i, c in enumerate(cards):
        x = slot.x + i * (card_w + gap)
        focal = bool(c.get("focal"))
        if open_style:
            pad_x = 0.0
        else:
            fill = theme.get_rgb("surface_muted") if focal else theme.get_rgb("surface")
            border = theme.get_rgb("accent") if focal else theme.get_rgb("border")
            add_rect(slide, x, card_y, card_w, card_h, fill_color=fill, border_color=border, border_pt=1.75 if focal else 1.0, name=f"two_card_{i}_bg")
            pad_x = 0.32

        add_rich_textbox(slide, x + pad_x, card_y + 0.28, card_w - 2 * pad_x, 0.32, c["eyebrow"], theme.ppt_font_family, min_pt, theme.get_rgb("accent"), bold=True, rich=False, name=f"two_card_{i}_eyebrow")
        add_rich_textbox(slide, x + pad_x, card_y + 0.70, card_w - 2 * pad_x, 0.54, c["heading"], theme.ppt_font_family_header, 19.5, theme.get_rgb("primary"), bold=True, rich=False, name=f"two_card_{i}_heading")
        add_rect(slide, x + pad_x, card_y + 1.32, card_w - 2 * pad_x, 0.015, fill_color=theme.get_rgb("border"), name=f"two_card_{i}_rule")
        add_rich_bullets(
            slide,
            x + pad_x,
            card_y + 1.54,
            card_w - 2 * pad_x,
            max(0.8, card_h - 1.82),
            c["bullets"],
            theme.ppt_font_family,
            13.0,
            theme.get_rgb("secondary"),
            lead_color=theme.get_rgb("primary"),
            mono_font=theme.ppt_font_family_mono,
            space_after_pt=12.0,
            name=f"two_card_{i}_bullets",
        )


def render_numbered_rows(
    prs: Presentation, theme: Theme, brand: BrandPack, spec: Dict[str, Any], search_dirs: List[Path]
) -> None:
    slide, slot = _new_content_slide(prs, theme, brand, spec)
    min_pt = enforce_projector_floor(12.0, theme)

    rows = spec["rows"]
    avail_h = slot.h - 0.12
    open_style = _is_open_style(spec)
    gap = 0.08 if open_style else 0.16
    row_h = min(0.96, (avail_h - gap * max(0, len(rows) - 1)) / max(1, len(rows)))
    start_y = slot.y + 0.06
    hairline = RGBColor(0xCB, 0xD5, 0xE1)
    pill_bg = RGBColor(0xEA, 0xF0, 0xFB)

    if open_style:
        add_rect(slide, slot.x, start_y - 0.02, slot.w, 0.015, fill_color=hairline, name="rows_top_rule")
    for idx, r in enumerate(rows):
        y = start_y + idx * (row_h + gap)
        if open_style:
            if idx % 2 == 0:
                add_rect(slide, slot.x, y, slot.w, row_h, fill_color=RGBColor(0xF8, 0xFA, 0xFC), border_color=None, name=f"row_{idx}_bg")
            badge_h = min(0.50, row_h - 0.18)
            badge_y = y + (row_h - badge_h) / 2.0
            add_rect(slide, slot.x + 0.10, badge_y, 0.64, badge_h, fill_color=pill_bg, border_color=None, name=f"row_{idx}_num_bg")
            add_rich_textbox(slide, slot.x + 0.10, badge_y, 0.64, badge_h, r["num"], theme.ppt_font_family_header, 16.5, theme.get_rgb("accent"), bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, rich=False, name=f"row_{idx}_num")
            add_rich_textbox(slide, slot.x + 0.96, y, 3.25, row_h, r["label"], theme.ppt_font_family_header, 15.5, theme.get_rgb("primary"), bold=True, valign=MSO_ANCHOR.MIDDLE, rich=False, name=f"row_{idx}_label")
            add_rich_textbox(
                slide,
                slot.x + 4.35,
                y,
                slot.w - 4.55,
                row_h,
                r["desc"],
                theme.ppt_font_family,
                min_pt,
                theme.get_rgb("secondary"),
                lead_color=theme.get_rgb("primary"),
                mono_font=theme.ppt_font_family_mono,
                valign=MSO_ANCHOR.MIDDLE,
                name=f"row_{idx}_desc",
            )
            add_rect(slide, slot.x, y + row_h + 0.02, slot.w, 0.012, fill_color=hairline, name=f"row_{idx}_rule")
        else:
            add_rect(slide, slot.x, y, slot.w, row_h, fill_color=theme.get_rgb("surface"), border_color=theme.get_rgb("border"), border_pt=1.0, name=f"row_{idx}_bg")
            add_rect(slide, slot.x, y, 0.92, row_h, fill_color=theme.get_rgb("surface_muted"), border_color=theme.get_rgb("border"), border_pt=1.0, name=f"row_{idx}_num_bg")
            add_rich_textbox(slide, slot.x, y, 0.92, row_h, r["num"], theme.ppt_font_family_header, 18.0, theme.get_rgb("accent"), bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, rich=False, name=f"row_{idx}_num")
            add_rich_textbox(slide, slot.x + 1.15, y, 3.15, row_h, r["label"], theme.ppt_font_family_header, 15.5, theme.get_rgb("primary"), bold=True, valign=MSO_ANCHOR.MIDDLE, rich=False, name=f"row_{idx}_label")
            add_rich_textbox(
                slide,
                slot.x + 4.45,
                y,
                slot.w - 4.70,
                row_h,
                r["desc"],
                theme.ppt_font_family,
                min_pt,
                theme.get_rgb("secondary"),
                lead_color=theme.get_rgb("primary"),
                mono_font=theme.ppt_font_family_mono,
                valign=MSO_ANCHOR.MIDDLE,
                name=f"row_{idx}_desc",
            )


def render_two_tables(
    prs: Presentation, theme: Theme, brand: BrandPack, spec: Dict[str, Any], search_dirs: List[Path]
) -> None:
    slide, slot = _new_content_slide(prs, theme, brand, spec)
    min_pt = enforce_projector_floor(12.0, theme)

    open_style = _is_open_style(spec)
    gap = 0.60 if open_style else 0.42
    left_slot, right_slot = slot.split_horizontal(0.5, gap=gap)
    if open_style:
        draw_periwinkle_rule(slide, left_slot.right + gap / 2.0, slot.y + 0.12, 0.025, min(3.85, slot.h - 0.30), color_hex=PERIWINKLE_HEX, name="two_tbl_col_rule")
    for key, s_slot in (("left", left_slot), ("right", right_slot)):
        side = spec.get(key) or {}
        if not isinstance(side, dict):
            side = {}
        focal = bool(side.get("focal"))
        card_h = s_slot.h - 0.08
        if open_style:
            pad_x = 0.06
        else:
            fill = theme.get_rgb("surface_muted") if focal else theme.get_rgb("surface")
            border = theme.get_rgb("accent") if focal else theme.get_rgb("border")
            add_rect(slide, s_slot.x, s_slot.y, s_slot.w, card_h, fill_color=fill, border_color=border, border_pt=1.75 if focal else 1.0, name=f"two_tbl_{key}_bg")
            pad_x = 0.26
        if side.get("heading"):
            add_rich_textbox(slide, s_slot.x + pad_x, s_slot.y + 0.18, s_slot.w - 2 * pad_x, 0.34, str(side["heading"]), theme.ppt_font_family, 12.5, theme.get_rgb("accent") if focal else theme.get_rgb("muted"), bold=True, rich=False, name=f"two_tbl_{key}_hdr")
        build_clean_native_table(
            slide,
            theme,
            s_slot.x + pad_x,
            s_slot.y + 0.62,
            s_slot.w - 2 * pad_x,
            2.45,
            side.get("headers") or [],
            side.get("rows") or [],
            side.get("col_widths"),
            font_size=min_pt,
            name=f"two_tbl_{key}",
        )
        if side.get("caption"):
            add_rich_textbox(
                slide,
                s_slot.x + pad_x,
                s_slot.y + 3.28,
                s_slot.w - 2 * pad_x,
                max(0.5, card_h - 3.44),
                str(side["caption"]),
                theme.ppt_font_family,
                min_pt,
                theme.get_rgb("primary") if focal else theme.get_rgb("secondary"),
                bold=focal,
                name=f"two_tbl_{key}_cap",
            )


def render_kpi_and_two_cards(
    prs: Presentation, theme: Theme, brand: BrandPack, spec: Dict[str, Any], search_dirs: List[Path]
) -> None:
    slide, slot = _new_content_slide(prs, theme, brand, spec)
    min_pt = enforce_projector_floor(12.0, theme)

    open_style = _is_open_style(spec)
    top_slot, bottom_slot = slot.split_vertical(top_h=1.42 if open_style else 1.56, gap=0.32 if open_style else 0.30)
    kpis = list(spec.get("kpis") or [])
    kpi_gap = 0.32 if open_style else 0.36
    kpi_w = (top_slot.w - kpi_gap * max(0, len(kpis) - 1)) / max(1, len(kpis))
    for i, k in enumerate(kpis):
        if not isinstance(k, dict):
            continue
        x = top_slot.x + i * (kpi_w + kpi_gap)
        focal = bool(k.get("focal"))
        if open_style:
            # Soft borderless tonal stat tiles (no borders, no stripes)
            tile_fill = RGBColor(0xEE, 0xF3, 0xFC) if focal else theme.get_rgb("surface_muted")
            add_rect(slide, x, top_slot.y + 0.04, kpi_w, 1.26, fill_color=tile_fill, name=f"kpi_{i}_bg")
            pad_x = 0.24
            add_rich_textbox(slide, x + pad_x, top_slot.y + 0.16, kpi_w - 2 * pad_x, 0.64, str(k.get("value") or ""), theme.ppt_font_family_header, 32.0, theme.get_rgb("accent") if focal else theme.get_rgb("primary"), bold=True, rich=False, name=f"kpi_{i}_val")
            add_rich_textbox(slide, x + pad_x, top_slot.y + 0.84, kpi_w - 2 * pad_x, 0.36, str(k.get("label") or ""), theme.ppt_font_family, min_pt, theme.get_rgb("secondary"), name=f"kpi_{i}_lbl")
        else:
            add_rect(slide, x, top_slot.y + 0.04, kpi_w, 1.50, fill_color=theme.get_rgb("surface_muted") if focal else theme.get_rgb("surface"), border_color=theme.get_rgb("accent") if focal else theme.get_rgb("border"), border_pt=1.75 if focal else 1.0, name=f"kpi_{i}_bg")
            pad_x = 0.24
            add_rich_textbox(slide, x + pad_x, top_slot.y + 0.16, kpi_w - 2 * pad_x, 0.72, str(k.get("value") or ""), theme.ppt_font_family_header, 32.0, theme.get_rgb("accent") if focal else theme.get_rgb("primary"), bold=True, rich=False, name=f"kpi_{i}_val")
            add_rect(slide, x + pad_x, top_slot.y + 0.94, kpi_w - 2 * pad_x, 0.015, fill_color=theme.get_rgb("border"), name=f"kpi_{i}_rule")
            add_rich_textbox(slide, x + pad_x, top_slot.y + 1.04, kpi_w - 2 * pad_x, 0.36, str(k.get("label") or ""), theme.ppt_font_family, min_pt, theme.get_rgb("secondary"), name=f"kpi_{i}_lbl")

    cards = list(spec.get("cards") or [])
    c_gap = 0.80 if open_style else 0.42
    c_w = (bottom_slot.w - c_gap) / 2.0
    c_h = bottom_slot.h - 0.06
    for i, c in enumerate(cards):
        if not isinstance(c, dict):
            continue
        x = bottom_slot.x + i * (c_w + c_gap)
        focal = bool(c.get("focal"))
        if open_style:
            pad_x = 0.0
        else:
            add_rect(slide, x, bottom_slot.y, c_w, c_h, fill_color=theme.get_rgb("surface_muted") if focal else theme.get_rgb("surface"), border_color=theme.get_rgb("accent") if focal else theme.get_rgb("border"), border_pt=1.5 if focal else 1.0, name=f"kpi_card_{i}_bg")
            pad_x = 0.28
        add_rich_textbox(slide, x + pad_x, bottom_slot.y + 0.20, c_w - 2 * pad_x, 0.32, str(c.get("eyebrow") or ""), theme.ppt_font_family, min_pt, theme.get_rgb("accent"), bold=True, rich=False, name=f"kpi_card_{i}_eyebrow")
        add_rich_textbox(slide, x + pad_x, bottom_slot.y + 0.56, c_w - 2 * pad_x, 0.44, str(c.get("heading") or ""), theme.ppt_font_family_header, 16.5, theme.get_rgb("primary"), bold=True, rich=False, name=f"kpi_card_{i}_heading")
        add_rich_bullets(
            slide,
            x + pad_x,
            bottom_slot.y + 1.10,
            c_w - 2 * pad_x,
            max(0.6, c_h - 1.28),
            c.get("bullets") or [],
            theme.ppt_font_family,
            min_pt,
            theme.get_rgb("secondary"),
            lead_color=theme.get_rgb("primary"),
            mono_font=theme.ppt_font_family_mono,
            space_after_pt=8.0,
            name=f"kpi_card_{i}_bullets",
        )


def render_plot_full(
    prs: Presentation, theme: Theme, brand: BrandPack, spec: Dict[str, Any], search_dirs: List[Path]
) -> None:
    slide, slot = _new_content_slide(prs, theme, brand, spec)
    min_pt = enforce_projector_floor(12.0, theme)

    has_cap = bool(spec.get("caption"))
    cap_h = 0.50 if has_cap else 0.0
    frame_h = slot.h - cap_h - (0.14 if has_cap else 0.06)
    _render_visual_in_box(slide, theme, spec, search_dirs, slot.x, slot.y, slot.w, frame_h, pad=0.16, framed=not _is_open_style(spec))

    if has_cap:
        add_rich_textbox(slide, slot.x + 0.05, slot.y + frame_h + 0.12, slot.w - 0.10, cap_h, spec["caption"], theme.ppt_font_family, min_pt, theme.get_rgb("primary"), bold=True, rich=False, name="plot_caption")


def render_plot_and_note(
    prs: Presentation, theme: Theme, brand: BrandPack, spec: Dict[str, Any], search_dirs: List[Path]
) -> None:
    slide, slot = _new_content_slide(prs, theme, brand, spec)
    min_pt = enforce_projector_floor(12.0, theme)

    open_style = _is_open_style(spec)
    gap = 0.42 if open_style else 0.34
    plot_slot, note_slot = slot.split_horizontal(float(spec.get("plot_ratio", 0.65)), gap=gap)
    h = slot.h - 0.06
    _render_visual_in_box(slide, theme, spec, search_dirs, plot_slot.x, plot_slot.y, plot_slot.w, h, pad=0.10 if open_style else 0.14, framed=not open_style)

    if open_style:
        pad_x = 0.04
    else:
        add_rect(slide, note_slot.x, note_slot.y, note_slot.w, h, fill_color=theme.get_rgb("surface_muted"), border_color=theme.get_rgb("accent"), border_pt=1.5, name="plot_note_bg")
        pad_x = 0.26
    add_rich_textbox(slide, note_slot.x + pad_x, note_slot.y + 0.24, note_slot.w - 2 * pad_x, 0.32, str(spec.get("note_eyebrow") or ""), theme.ppt_font_family, min_pt, theme.get_rgb("accent"), bold=True, rich=False, name="plot_note_eyebrow")
    add_rich_textbox(slide, note_slot.x + pad_x, note_slot.y + 0.64, note_slot.w - 2 * pad_x, 0.48, str(spec.get("note_heading") or ""), theme.ppt_font_family_header, 17.5, theme.get_rgb("primary"), bold=True, rich=False, name="plot_note_heading")
    add_rect(slide, note_slot.x + pad_x, note_slot.y + 1.20, note_slot.w - 2 * pad_x, 0.015, fill_color=theme.get_rgb("border"), name="plot_note_rule")
    add_rich_bullets(
        slide,
        note_slot.x + pad_x,
        note_slot.y + 1.40,
        note_slot.w - 2 * pad_x,
        max(0.8, h - 1.58),
        spec.get("note_bullets") or [],
        theme.ppt_font_family,
        min_pt,
        theme.get_rgb("secondary"),
        lead_color=theme.get_rgb("primary"),
        mono_font=theme.ppt_font_family_mono,
        space_after_pt=10.0,
        name="plot_note_bullets",
    )


def render_table_and_formula(
    prs: Presentation, theme: Theme, brand: BrandPack, spec: Dict[str, Any], search_dirs: List[Path]
) -> None:
    slide, slot = _new_content_slide(prs, theme, brand, spec)
    min_pt = enforce_projector_floor(12.0, theme)

    gap = 0.36
    tbl_w = 7.35
    card_w = slot.w - gap - tbl_w
    avail_h = slot.h - 0.08
    rows_data = list(spec.get("rows") or [])
    tbl_h = min(avail_h, max(2.40, (len(rows_data) + 1) * 0.52))

    build_clean_native_table(
        slide,
        theme,
        slot.x,
        slot.y,
        tbl_w,
        tbl_h,
        spec.get("headers") or [],
        rows_data,
        spec.get("col_widths"),
        font_size=min_pt,
        name="formula_left_table",
    )

    open_style = _is_open_style(spec)
    cx = slot.x + tbl_w + gap
    card_h = min(avail_h, max(tbl_h, 4.30))
    if open_style:
        draw_periwinkle_rule(slide, slot.x + tbl_w + gap / 2.0, slot.y + 0.08, 0.025, min(4.0, card_h - 0.16), color_hex=PERIWINKLE_HEX, name="formula_col_rule")
        pad_x = 0.08
    else:
        add_rect(slide, cx, slot.y, card_w, card_h, fill_color=theme.get_rgb("surface_muted"), border_color=theme.get_rgb("accent"), border_pt=1.5, name="formula_card_bg")
        pad_x = 0.28
    add_rich_textbox(slide, cx + pad_x, slot.y + 0.22, card_w - 2 * pad_x, 0.32, str(spec.get("formula_eyebrow") or ""), theme.ppt_font_family, min_pt, theme.get_rgb("accent"), bold=True, rich=False, name="formula_eyebrow")
    add_rich_textbox(slide, cx + pad_x, slot.y + 0.62, card_w - 2 * pad_x, 0.36, str(spec.get("formula_intro") or ""), theme.ppt_font_family, 12.5, theme.get_rgb("primary"), bold=True, rich=False, name="formula_intro")

    # Monospace formula box (or native editable OMML math when `formula_latex` / `latex` is supplied)
    add_rect(slide, cx + pad_x, slot.y + 1.08, card_w - 2 * pad_x, 0.72, fill_color=theme.get_rgb("primary"), name="formula_pill_bg")
    latex_expr = str(spec.get("formula_latex") or spec.get("latex") or "").strip()
    if latex_expr:
        from .omml_math import add_omml_math_textbox

        add_omml_math_textbox(
            slide,
            cx + pad_x + 0.06,
            slot.y + 1.12,
            card_w - 2 * pad_x - 0.12,
            0.64,
            latex_expr,
            font_pt=16.0,
            color=RGBColor(0xFF, 0xFF, 0xFF),
            name="formula_pill_omml",
        )
    else:
        add_rich_textbox(
            slide,
            cx + pad_x + 0.06,
            slot.y + 1.16,
            card_w - 2 * pad_x - 0.12,
            0.52,
            str(spec.get("formula") or ""),
            theme.ppt_font_family_mono,
            13.0,
            RGBColor(0xFF, 0xFF, 0xFF),
            bold=True,
            align=PP_ALIGN.CENTER,
            valign=MSO_ANCHOR.MIDDLE,
            rich=False,
            name="formula_pill_text",
        )
    add_rich_bullets(
        slide,
        cx + pad_x,
        slot.y + 1.96,
        card_w - 2 * pad_x,
        max(0.8, card_h - 2.16),
        spec.get("formula_notes") or [],
        theme.ppt_font_family,
        min_pt,
        theme.get_rgb("secondary"),
        lead_color=theme.get_rgb("primary"),
        mono_font=theme.ppt_font_family_mono,
        space_after_pt=10.0,
        name="formula_notes",
    )


def render_split_diagram(
    prs: Presentation, theme: Theme, brand: BrandPack, spec: Dict[str, Any], search_dirs: List[Path]
) -> None:
    slide, slot = _new_content_slide(prs, theme, brand, spec)
    min_pt = enforce_projector_floor(12.0, theme)

    p1_y = slot.y + 0.08
    p1_h = 1.95
    add_rect(slide, slot.x, p1_y, slot.w, p1_h, fill_color=theme.get_rgb("surface"), border_color=theme.get_rgb("danger"), border_pt=1.25, name="split_wrong_bg")
    add_rich_textbox(slide, slot.x + 0.26, p1_y + 0.20, slot.w - 0.52, 0.34, str(spec.get("wrong_label") or ""), theme.ppt_font_family, min_pt, theme.get_rgb("danger"), bold=True, rich=False, name="split_wrong_lbl")

    blocks = list(spec.get("wrong_blocks") or [])
    bx0 = slot.x + 0.26
    bw_total = slot.w - 0.52
    bgap = 0.08
    bw = (bw_total - bgap * max(0, len(blocks) - 1)) / max(1, len(blocks))
    for idx, b in enumerate(blocks):
        bx = bx0 + idx * (bw + bgap)
        is_test = b == "TE"
        b_fill = theme.get_rgb("badge_red_fill") if is_test else theme.get_rgb("badge_slate_fill")
        b_border = theme.get_rgb("danger") if is_test else theme.get_rgb("border")
        b_fg = theme.get_rgb("danger") if is_test else theme.get_rgb("secondary")
        add_rect(slide, bx, p1_y + 0.68, bw, 0.92, fill_color=b_fill, border_color=b_border, border_pt=1.0, name=f"split_blk_{idx}_bg")
        add_rich_textbox(slide, bx, p1_y + 0.68, bw, 0.92, "TEST" if is_test else "TRAIN", theme.ppt_font_family, min_pt, b_fg, bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, rich=False, name=f"split_blk_{idx}_txt")

    p2_y = p1_y + p1_h + 0.26
    p2_h = slot.bottom - p2_y - 0.06
    add_rect(slide, slot.x, p2_y, slot.w, p2_h, fill_color=theme.get_rgb("surface_muted"), border_color=theme.get_rgb("accent"), border_pt=1.75, name="split_right_bg")
    add_rich_textbox(slide, slot.x + 0.26, p2_y + 0.20, slot.w - 0.52, 0.34, str(spec.get("right_label") or ""), theme.ppt_font_family, min_pt, theme.get_rgb("accent"), bold=True, rich=False, name="split_right_lbl")

    bar_y = p2_y + 0.66
    bar_h = 0.92
    train_w = bw_total * 0.78
    test_w = bw_total - train_w - 0.14

    add_rect(slide, bx0, bar_y, train_w, bar_h, fill_color=theme.get_rgb("primary"), name="split_train_bar")
    add_rich_textbox(slide, bx0, bar_y, train_w, bar_h, str(spec.get("train_title") or ""), theme.ppt_font_family_header, 16.0, RGBColor(0xFF, 0xFF, 0xFF), bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, rich=False, name="split_train_txt")

    add_rect(slide, bx0 + train_w + 0.14, bar_y, test_w, bar_h, fill_color=theme.get_rgb("accent"), name="split_test_bar")
    add_rich_textbox(slide, bx0 + train_w + 0.14, bar_y, test_w, bar_h, str(spec.get("test_title") or ""), theme.ppt_font_family_header, 14.5, RGBColor(0xFF, 0xFF, 0xFF), bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, rich=False, name="split_test_txt")

    add_rich_textbox(slide, bx0, bar_y + bar_h + 0.10, train_w, 0.36, str(spec.get("train_dates") or ""), theme.ppt_font_family, min_pt, theme.get_rgb("primary"), bold=True, align=PP_ALIGN.CENTER, rich=False, name="split_train_dates")
    add_rich_textbox(slide, bx0 + train_w + 0.14, bar_y + bar_h + 0.10, test_w, 0.36, str(spec.get("test_dates") or ""), theme.ppt_font_family, min_pt, theme.get_rgb("accent"), bold=True, align=PP_ALIGN.CENTER, rich=False, name="split_test_dates")


def render_code_and_note(
    prs: Presentation, theme: Theme, brand: BrandPack, spec: Dict[str, Any], search_dirs: List[Path]
) -> None:
    slide, slot = _new_content_slide(prs, theme, brand, spec)
    min_pt = enforce_projector_floor(12.0, theme)

    open_style = _is_open_style(spec)
    gap = 0.42 if open_style else 0.34
    code_w = 7.85
    note_w = slot.w - gap - code_w
    h = min(5.20, slot.h - 0.08)

    # Dark Code Card with monospace syntax-highlighted Python
    add_rect(slide, slot.x, slot.y + 0.06, code_w, h, fill_color=RGBColor(0x0F, 0x17, 0x2A), border_color=None if open_style else theme.get_rgb("primary"), border_pt=1.5, name="code_card_bg")
    add_rich_textbox(slide, slot.x + 0.26, slot.y + 0.22, code_w - 0.52, 0.32, str(spec.get("code_title") or ""), theme.ppt_font_family, min_pt, theme.get_rgb("border"), bold=True, rich=False, name="code_card_title")
    code_fs = enforce_projector_floor(float(spec.get("code_font_size", 12.0)), theme)
    add_highlighted_code_box(
        slide,
        slot.x + 0.26,
        slot.y + 0.64,
        code_w - 0.52,
        h - 0.76,
        str(spec.get("code") or ""),
        mono_font=theme.ppt_font_family_mono,
        font_size=code_fs,
        line_spacing=1.18,
    )

    # Right Note / Output Panel
    nx = slot.x + code_w + gap
    if open_style:
        pad_x = 0.06
    else:
        add_rect(slide, nx, slot.y + 0.06, note_w, h, fill_color=theme.get_rgb("surface"), border_color=theme.get_rgb("border"), border_pt=1.0, name="code_note_bg")
        pad_x = 0.26
    add_rich_textbox(slide, nx + pad_x, slot.y + 0.26, note_w - 2 * pad_x, 0.32, str(spec.get("note_eyebrow") or ""), theme.ppt_font_family, min_pt, theme.get_rgb("accent"), bold=True, rich=False, name="code_note_eyebrow")

    body_y = slot.y + 0.68
    if spec.get("output_box"):
        add_rect(slide, nx + pad_x, body_y, note_w - 2 * pad_x, 0.96, fill_color=theme.get_rgb("surface_muted"), border_color=None if open_style else theme.get_rgb("border"), border_pt=1.0, name="code_output_bg")
        add_rich_textbox(slide, nx + pad_x + 0.14, body_y + 0.10, note_w - 2 * pad_x - 0.28, 0.76, str(spec["output_box"]), theme.ppt_font_family_mono, 12.5, theme.get_rgb("primary"), bold=True, line_spacing=1.22, rich=False, name="code_output_text")
        body_y += 1.22
    elif spec.get("note_heading"):
        add_rich_textbox(slide, nx + pad_x, body_y, note_w - 2 * pad_x, 0.46, str(spec["note_heading"]), theme.ppt_font_family_header, 17.5, theme.get_rgb("primary"), bold=True, rich=False, name="code_note_heading")
        add_rect(slide, nx + pad_x, body_y + 0.52, note_w - 2 * pad_x, 0.015, fill_color=theme.get_rgb("border"), name="code_note_rule")
        body_y += 0.70

    add_rich_bullets(
        slide,
        nx + pad_x,
        body_y,
        note_w - 2 * pad_x,
        max(0.6, (slot.y + 0.06 + h) - body_y - 0.16),
        spec.get("note_bullets") or [],
        theme.ppt_font_family,
        min_pt,
        theme.get_rgb("secondary"),
        lead_color=theme.get_rgb("primary"),
        mono_font=theme.ppt_font_family_mono,
        space_after_pt=10.0,
        name="code_note_bullets",
    )


def render_formula_and_cards(
    prs: Presentation, theme: Theme, brand: BrandPack, spec: Dict[str, Any], search_dirs: List[Path]
) -> None:
    slide, slot = _new_content_slide(prs, theme, brand, spec)
    min_pt = enforce_projector_floor(12.0, theme)

    f_y = slot.y + 0.08
    f_h = 1.05
    add_rect(slide, slot.x, f_y, slot.w, f_h, fill_color=theme.get_rgb("primary"), name="formula_strip_bg")
    latex_expr = str(spec.get("formula_latex") or spec.get("latex") or "").strip()
    if latex_expr:
        from .omml_math import add_omml_math_textbox

        add_omml_math_textbox(
            slide,
            slot.x + 0.15,
            f_y + 0.05,
            slot.w - 0.30,
            f_h - 0.10,
            latex_expr,
            font_pt=26.0,
            color=RGBColor(0xFF, 0xFF, 0xFF),
            name="formula_strip_omml",
        )
    else:
        add_rich_textbox(slide, slot.x, f_y, slot.w, f_h, str(spec.get("formula") or ""), theme.ppt_font_family_header, 28.0, RGBColor(0xFF, 0xFF, 0xFF), bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, rich=False, name="formula_strip_text")

    open_style = _is_open_style(spec)
    cards = list(spec.get("cards") or [])
    gap = 0.50 if open_style else 0.38
    card_w = (slot.w - gap * max(0, len(cards) - 1)) / max(1, len(cards))
    c_y = f_y + f_h + 0.36
    c_h = min(3.45, slot.bottom - c_y - 0.12)

    for i, c in enumerate(cards):
        if not isinstance(c, dict):
            continue
        x = slot.x + i * (card_w + gap)
        focal = bool(c.get("focal"))
        if open_style:
            if i > 0:
                draw_periwinkle_rule(slide, x - gap / 2.0, c_y + 0.12, 0.025, min(2.85, c_h - 0.24), color_hex=PERIWINKLE_HEX, name=f"fc_card_{i}_col_rule")
            pad_x = 0.08
        else:
            add_rect(slide, x, c_y, card_w, c_h, fill_color=theme.get_rgb("surface_muted") if focal else theme.get_rgb("surface"), border_color=theme.get_rgb("accent") if focal else theme.get_rgb("border"), border_pt=1.75 if focal else 1.0, name=f"fc_card_{i}_bg")
            pad_x = 0.28
        add_rich_textbox(slide, x + pad_x, c_y + 0.24, card_w - 2 * pad_x, 0.34, str(c.get("eyebrow") or ""), theme.ppt_font_family, min_pt, theme.get_rgb("accent"), bold=True, rich=False, name=f"fc_card_{i}_eyebrow")
        add_rich_textbox(slide, x + pad_x, c_y + 0.68, card_w - 2 * pad_x, 0.54, str(c.get("heading") or ""), theme.ppt_font_family_header, 20.0, theme.get_rgb("primary"), bold=True, rich=False, name=f"fc_card_{i}_heading")
        add_rich_textbox(
            slide,
            x + pad_x,
            c_y + 1.42,
            card_w - 2 * pad_x,
            max(0.6, c_h - 1.62),
            str(c.get("body") or ""),
            theme.ppt_font_family,
            12.5,
            theme.get_rgb("secondary"),
            lead_color=theme.get_rgb("primary"),
            mono_font=theme.ppt_font_family_mono,
            line_spacing=1.28,
            name=f"fc_card_{i}_body",
        )


def render_plot_and_table(
    prs: Presentation, theme: Theme, brand: BrandPack, spec: Dict[str, Any], search_dirs: List[Path]
) -> None:
    slide, slot = _new_content_slide(prs, theme, brand, spec)
    min_pt = enforce_projector_floor(12.0, theme)

    open_style = _is_open_style(spec)
    gap = 0.36 if open_style else 0.30
    plot_w = 6.45
    right_w = slot.w - gap - plot_w
    h = slot.h - 0.06

    _render_visual_in_box(slide, theme, spec, search_dirs, slot.x, slot.y, plot_w, h, pad=0.10 if open_style else 0.14, framed=not open_style)

    rx = slot.x + plot_w + gap
    add_rich_textbox(slide, rx, slot.y + 0.02, right_w, 0.32, str(spec.get("table_eyebrow") or ""), theme.ppt_font_family, min_pt, theme.get_rgb("accent"), bold=True, rich=False, name="pt_table_eyebrow")
    build_clean_native_table(
        slide,
        theme,
        rx,
        slot.y + 0.40,
        right_w,
        2.56,
        spec.get("headers") or [],
        spec.get("rows") or [],
        spec.get("col_widths"),
        highlight_last_row=bool(spec.get("highlight_last_row")),
        font_size=min_pt,
        name="pt_table",
    )
    if spec.get("insight"):
        iy = slot.y + 3.12
        ih = max(0.6, h - 3.12)
        if open_style:
            draw_periwinkle_rule(slide, rx, iy + 0.08, right_w, 0.02, color_hex=PERIWINKLE_HEX, name="pt_insight_rule")
            pad_x = 0.0
        else:
            add_rect(slide, rx, iy, right_w, ih, fill_color=theme.get_rgb("surface_muted"), border_color=theme.get_rgb("accent"), border_pt=1.5, name="pt_insight_bg")
            pad_x = 0.22
        add_rich_textbox(
            slide,
            rx + pad_x,
            iy + 0.14,
            right_w - 2 * pad_x,
            ih - 0.28,
            spec["insight"],
            theme.ppt_font_family,
            min_pt,
            theme.get_rgb("primary"),
            bold=True,
            valign=MSO_ANCHOR.MIDDLE,
            line_spacing=1.22,
            rich=False,
            name="pt_insight_text",
        )


def render_dark_wrapup(
    prs: Presentation, theme: Theme, brand: BrandPack, spec: Dict[str, Any], search_dirs: List[Path]
) -> None:
    slide = new_slide(prs, theme, brand, mode="cobalt_statement", override_bg=theme.get_rgb("primary"))
    slot = apply_content_chrome(slide, theme, brand, spec, dark=True, layout_mode="cobalt_statement")

    rows = spec["rows"]
    gap = 0.24
    row_h = min(1.24, (slot.h - 0.20 - gap * max(0, len(rows) - 1)) / max(1, len(rows)))
    start_y = slot.y + 0.14

    for idx, r in enumerate(rows):
        y = start_y + idx * (row_h + gap)
        add_rect(slide, slot.x, y, slot.w, row_h, fill_color=theme.get_rgb("accent"), border_color=theme.get_rgb("border"), border_pt=1.0, name=f"wrapup_row_{idx}_bg")
        add_rich_textbox(slide, slot.x + 0.28, y, 0.90, row_h, r["num"], theme.ppt_font_family_header, 28.0, theme.get_rgb("border"), bold=True, valign=MSO_ANCHOR.MIDDLE, rich=False, name=f"wrapup_row_{idx}_num")
        add_rich_textbox(slide, slot.x + 1.32, y, 4.10, row_h, r["label"], theme.ppt_font_family_header, 17.5, RGBColor(0xFF, 0xFF, 0xFF), bold=True, valign=MSO_ANCHOR.MIDDLE, rich=False, name=f"wrapup_row_{idx}_lbl")
        add_rich_textbox(slide, slot.x + 5.60, y, slot.w - 5.90, row_h, r["desc"], theme.ppt_font_family, 13.0, RGBColor(0xE0, 0xF2, 0xFE), valign=MSO_ANCHOR.MIDDLE, rich=False, name=f"wrapup_row_{idx}_desc")


# ---------------------------------------------------------------------------
# 2. Capstone-Faithful Open-Editorial Archetypes (v0.2 — Zero Consulting Boxes)
# ---------------------------------------------------------------------------


def render_editorial_bullets(
    prs: Presentation, theme: Theme, brand: BrandPack, spec: Dict[str, Any], search_dirs: List[Path]
) -> None:
    """Capstone S02/S03: Open white canvas, top-right hexes, large bold title, spacious 18pt hierarchy."""
    layout_mode = spec.get("layout_mode", "content_hex_top")
    slide = new_slide(prs, theme, brand, mode=layout_mode)
    slot = apply_content_chrome(slide, theme, brand, spec, layout_mode=layout_mode, title_pt=32.0)

    body_font = theme.ppt_font_family
    mono_font = theme.ppt_font_family_mono
    y_cur = slot.y + 0.16

    if spec.get("lead"):
        add_rich_textbox(
            slide,
            slot.x,
            y_cur,
            min(10.5, slot.w),
            0.52,
            str(spec["lead"]),
            body_font,
            19.0,
            theme.get_rgb("primary"),
            bold=True,
            mono_font=mono_font,
            name="ed_lead",
        )
        y_cur += 0.62

    items = spec.get("bullets") or spec.get("paragraphs") or []
    if items:
        add_rich_bullets(
            slide,
            slot.x + 0.12,
            y_cur,
            min(10.6, slot.w - 0.12),
            max(0.8, slot.bottom - y_cur - 0.10),
            items,
            body_font,
            17.5,
            RGBColor(0x1E, 0x29, 0x3B),
            lead_color=theme.get_rgb("primary"),
            mono_font=mono_font,
            space_after_pt=14.0,
            line_spacing=1.28,
            name="ed_items",
        )


def render_editorial_columns(
    prs: Presentation, theme: Theme, brand: BrandPack, spec: Dict[str, Any], search_dirs: List[Path]
) -> None:
    """Capstone S06/S07/S15: Borderless 2- or 3-column layout separated ONLY by thin periwinkle rules."""
    cols = spec.get("columns") or spec.get("cards") or []
    n = max(1, len(cols))
    default_mode = "content_hex_top" if n == 2 else "content_hex_top_footer"
    layout_mode = spec.get("layout_mode", default_mode)
    slide = new_slide(prs, theme, brand, mode=layout_mode)
    slot = apply_content_chrome(slide, theme, brand, spec, layout_mode=layout_mode, title_pt=30.0)

    hdr_font = theme.ppt_font_family_header
    body_font = theme.ppt_font_family
    mono_font = theme.ppt_font_family_mono

    gap = 0.62
    col_w = (slot.w - gap * max(0, n - 1)) / n
    top_y = slot.y + 0.22
    col_h = max(1.2, slot.bottom - top_y - 0.16)

    for idx, col in enumerate(cols):
        cx = slot.x + idx * (col_w + gap)
        if idx > 0:
            rule_x = cx - gap / 2.0
            draw_periwinkle_rule(slide, rule_x, top_y + 0.04, 0.03, min(3.95, col_h - 0.10), color_hex=PERIWINKLE_HEX, name=f"ed_col_rule_{idx}")

        y_cur = top_y
        heading = col.get("heading") or col.get("title") or ""
        if heading:
            add_rich_textbox(
                slide,
                cx,
                y_cur,
                col_w,
                0.50,
                str(heading),
                hdr_font,
                21.0 if n == 2 else 18.0,
                theme.get_rgb("primary"),
                bold=True,
                rich=False,
                name=f"ed_col_{idx}_hdr",
            )
            y_cur += 0.62

        if col.get("bullets"):
            add_rich_bullets(
                slide,
                cx,
                y_cur,
                col_w,
                max(0.8, slot.bottom - y_cur - 0.10),
                col["bullets"],
                body_font,
                16.0 if n == 2 else 14.5,
                RGBColor(0x1E, 0x29, 0x3B),
                lead_color=theme.get_rgb("primary"),
                mono_font=mono_font,
                space_after_pt=12.0,
                line_spacing=1.26,
                name=f"ed_col_{idx}_bullets",
            )
        elif col.get("body"):
            add_rich_textbox(
                slide,
                cx,
                y_cur,
                col_w,
                max(0.8, slot.bottom - y_cur - 0.10),
                str(col["body"]),
                body_font,
                16.5 if n == 2 else 15.0,
                RGBColor(0x1E, 0x29, 0x3B),
                lead_color=theme.get_rgb("primary"),
                mono_font=mono_font,
                line_spacing=1.30,
                name=f"ed_col_{idx}_body",
            )


def render_hex_quadrant(
    prs: Presentation, theme: Theme, brand: BrandPack, spec: Dict[str, Any], search_dirs: List[Path]
) -> None:
    """Capstone S08: Open 2x2 grid on pure white with micro Cobalt hexagon bullets."""
    layout_mode = spec.get("layout_mode", "content_open")
    slide = new_slide(prs, theme, brand, mode=layout_mode)
    slot = apply_content_chrome(slide, theme, brand, spec, layout_mode=layout_mode, title_pt=28.0)

    items = (spec.get("items") or [])[:4]
    hdr_font = theme.ppt_font_family_header
    body_font = theme.ppt_font_family
    mono_font = theme.ppt_font_family_mono

    col_gap = 0.72
    row_gap = 0.42
    cell_w = (slot.w - col_gap) / 2.0
    cell_h = (slot.h - 0.24 - row_gap) / 2.0
    start_y = slot.y + 0.20

    for idx, item in enumerate(items):
        r, c = divmod(idx, 2)
        cx = slot.x + c * (cell_w + col_gap)
        cy = start_y + r * (cell_h + row_gap)

        draw_micro_hex_bullet(slide, cx, cy + 0.08, size_in=0.25, fill_hex=COBALT_HEX, name=f"hex_q_{idx}_bullet")
        tx = cx + 0.44
        tw = cell_w - 0.44
        add_rich_textbox(slide, tx, cy, tw, 0.42, str(item.get("heading", "")), hdr_font, 18.5, theme.get_rgb("primary"), bold=True, rich=False, name=f"hex_q_{idx}_hdr")
        add_rich_textbox(
            slide,
            tx,
            cy + 0.48,
            tw,
            max(0.6, cell_h - 0.52),
            str(item.get("body", "")),
            body_font,
            15.0,
            RGBColor(0x1E, 0x29, 0x3B),
            lead_color=theme.get_rgb("primary"),
            mono_font=mono_font,
            line_spacing=1.28,
            name=f"hex_q_{idx}_body",
        )


def render_hex_stack(
    prs: Presentation, theme: Theme, brand: BrandPack, spec: Dict[str, Any], search_dirs: List[Path]
) -> None:
    """Capstone S18: Asymmetric left title anchored over bottom-left hexes + right hex-bullet stack."""
    layout_mode = _apply_adjustable_bottom_hex(None, spec, default_mode="content_hex_bl")
    slide = new_slide(prs, theme, brand, mode=layout_mode)
    # Render minimal chrome without top title (title sits in left editorial column)
    chrome_spec = {k: v for k, v in spec.items() if k not in ("title", "subtitle")}
    slot = apply_content_chrome(slide, theme, brand, chrome_spec, layout_mode=layout_mode)
    _draw_custom_bottom_hex_if_needed(slide, spec)

    hdr_font = theme.ppt_font_family_header
    body_font = theme.ppt_font_family
    mono_font = theme.ppt_font_family_mono

    # Left column (x: 0.65 -> 4.95, clears bottom-left hexes y < 5.30)
    add_rich_textbox(slide, 0.68, 1.05, 4.35, 1.85, str(spec.get("title", "")), hdr_font, 36.0, theme.get_rgb("primary"), bold=True, line_spacing=1.08, rich=False, name="hex_stack_title")
    if spec.get("subtitle"):
        add_rich_textbox(slide, 0.68, 3.05, 4.25, 1.80, str(spec["subtitle"]), body_font, 16.0, theme.get_rgb("secondary"), line_spacing=1.28, name="hex_stack_sub")

    # Right column stack
    items = (spec.get("items") or [])[:4]
    rx = 5.65
    rw = SLIDE_W_IN - rx - 0.65
    n = max(1, len(items))
    avail_h = 5.45
    step_h = avail_h / n
    start_y = 1.05

    for idx, item in enumerate(items):
        iy = start_y + idx * step_h
        draw_micro_hex_bullet(slide, rx, iy + 0.08, size_in=0.25, fill_hex=COBALT_HEX, name=f"hex_s_{idx}_bullet")
        add_rich_textbox(slide, rx + 0.44, iy, rw - 0.44, 0.42, str(item.get("heading", "")), hdr_font, 18.0, theme.get_rgb("primary"), bold=True, rich=False, name=f"hex_s_{idx}_hdr")
        add_rich_textbox(
            slide,
            rx + 0.44,
            iy + 0.46,
            rw - 0.44,
            max(0.55, step_h - 0.58),
            str(item.get("body", "")),
            body_font,
            14.5,
            RGBColor(0x1E, 0x29, 0x3B),
            lead_color=theme.get_rgb("primary"),
            mono_font=mono_font,
            line_spacing=1.26,
            name=f"hex_s_{idx}_body",
        )


def render_icon_pillars(
    prs: Presentation, theme: Theme, brand: BrandPack, spec: Dict[str, Any], search_dirs: List[Path]
) -> None:
    """Capstone S16: Pure white minimal canvas, 3 open columns headed by circular vector icon rings."""
    layout_mode = spec.get("layout_mode", "content_minimal")
    slide = new_slide(prs, theme, brand, mode=layout_mode)
    slot = apply_content_chrome(slide, theme, brand, spec, layout_mode=layout_mode, title_pt=32.0)

    items = (spec.get("items") or spec.get("cards") or [])[:4]
    n = max(1, len(items))
    hdr_font = theme.ppt_font_family_header
    body_font = theme.ppt_font_family
    mono_font = theme.ppt_font_family_mono

    gap = 0.56
    col_w = (slot.w - gap * max(0, n - 1)) / n
    top_y = slot.y + 0.24

    for idx, item in enumerate(items):
        cx = slot.x + idx * (col_w + gap)
        draw_icon_ring(
            slide,
            cx,
            top_y,
            diameter_in=0.72,
            stroke_hex=NAVY_HEX,
            icon_name=item.get("icon"),
            label=item.get("num") or str(idx + 1),
            font_name=hdr_font,
            name=f"icon_pillar_{idx}_ring",
        )
        add_rich_textbox(slide, cx, top_y + 0.90, col_w, 0.46, str(item.get("heading", "")), hdr_font, 18.5, theme.get_rgb("primary"), bold=True, rich=False, name=f"icon_pillar_{idx}_hdr")
        add_rich_textbox(
            slide,
            cx,
            top_y + 1.46,
            col_w,
            max(0.8, slot.bottom - (top_y + 1.46) - 0.10),
            str(item.get("body", "")),
            body_font,
            15.0,
            RGBColor(0x1E, 0x29, 0x3B),
            lead_color=theme.get_rgb("primary"),
            mono_font=mono_font,
            line_spacing=1.28,
            name=f"icon_pillar_{idx}_body",
        )


def render_icon_stack(
    prs: Presentation, theme: Theme, brand: BrandPack, spec: Dict[str, Any], search_dirs: List[Path]
) -> None:
    """Capstone S17: Asymmetric left title + intro, right vertical stack with circular icon rings."""
    layout_mode = spec.get("layout_mode", "content_minimal")
    slide = new_slide(prs, theme, brand, mode=layout_mode)
    chrome_spec = {k: v for k, v in spec.items() if k not in ("title", "subtitle")}
    apply_content_chrome(slide, theme, brand, chrome_spec, layout_mode=layout_mode)

    hdr_font = theme.ppt_font_family_header
    body_font = theme.ppt_font_family
    mono_font = theme.ppt_font_family_mono

    add_rich_textbox(slide, 0.68, 1.35, 4.40, 1.50, str(spec.get("title", "")), hdr_font, 36.0, theme.get_rgb("primary"), bold=True, line_spacing=1.08, rich=False, name="icon_stack_title")
    if spec.get("subtitle"):
        add_rich_textbox(slide, 0.68, 3.25, 4.35, 2.00, str(spec["subtitle"]), body_font, 16.5, RGBColor(0x1E, 0x29, 0x3B), line_spacing=1.28, name="icon_stack_sub")

    items = (spec.get("items") or [])[:4]
    rx = 5.55
    rw = SLIDE_W_IN - rx - 0.65
    n = max(1, len(items))
    step_h = 5.45 / n
    start_y = 1.05

    for idx, item in enumerate(items):
        iy = start_y + idx * step_h
        draw_icon_ring(
            slide,
            rx,
            iy + 0.04,
            diameter_in=0.62,
            stroke_hex=NAVY_HEX,
            icon_name=item.get("icon"),
            label=item.get("num") or str(idx + 1),
            font_name=hdr_font,
            name=f"icon_stack_{idx}_ring",
        )
        tx = rx + 0.86
        tw = rw - 0.86
        add_rich_textbox(slide, tx, iy, tw, 0.42, str(item.get("heading", "")), hdr_font, 18.0, theme.get_rgb("primary"), bold=True, rich=False, name=f"icon_stack_{idx}_hdr")
        add_rich_textbox(
            slide,
            tx,
            iy + 0.46,
            tw,
            max(0.55, step_h - 0.58),
            str(item.get("body", "")),
            body_font,
            14.5,
            RGBColor(0x1E, 0x29, 0x3B),
            lead_color=theme.get_rgb("primary"),
            mono_font=mono_font,
            line_spacing=1.26,
            name=f"icon_stack_{idx}_body",
        )


def render_kpi_stack(
    prs: Presentation, theme: Theme, brand: BrandPack, spec: Dict[str, Any], search_dirs: List[Path]
) -> None:
    """Capstone S14: Left title + context over bottom-left hexes; right stack of Cobalt hero KPIs + hairlines."""
    layout_mode = _apply_adjustable_bottom_hex(None, spec, default_mode="content_hex_bl")
    slide = new_slide(prs, theme, brand, mode=layout_mode)
    chrome_spec = {k: v for k, v in spec.items() if k not in ("title", "subtitle")}
    apply_content_chrome(slide, theme, brand, chrome_spec, layout_mode=layout_mode)
    _draw_custom_bottom_hex_if_needed(slide, spec)

    hdr_font = theme.ppt_font_family_header
    body_font = theme.ppt_font_family

    add_rich_textbox(slide, 0.68, 1.05, 5.45, 2.05, str(spec.get("title", "")), hdr_font, 36.0, theme.get_rgb("primary"), bold=True, line_spacing=1.08, rich=False, name="kpi_stack_title")
    if spec.get("subtitle"):
        add_rich_textbox(slide, 0.68, 3.25, 5.20, 2.05, str(spec["subtitle"]), body_font, 16.5, RGBColor(0x1E, 0x29, 0x3B), line_spacing=1.30, name="kpi_stack_sub")

    metrics = (spec.get("metrics") or spec.get("items") or [])[:4]
    rx = 6.75
    rw = SLIDE_W_IN - rx - 0.65
    n = max(1, len(metrics))
    step_h = 5.55 / n
    start_y = 0.85

    for idx, m in enumerate(metrics):
        iy = start_y + idx * step_h
        if idx > 0:
            draw_periwinkle_rule(slide, rx, iy - 0.14, rw, 0.02, color_hex=PERIWINKLE_HEX, name=f"kpi_stack_rule_{idx}")
        add_rich_textbox(slide, rx, iy, rw, 0.72, str(m.get("value", "")), hdr_font, 38.0, theme.get_rgb("accent"), bold=True, rich=False, name=f"kpi_stack_{idx}_val")
        add_rich_textbox(slide, rx, iy + 0.78, rw, max(0.50, step_h - 0.96), str(m.get("label", "")), body_font, 16.0, RGBColor(0x1E, 0x29, 0x3B), line_spacing=1.22, name=f"kpi_stack_{idx}_lbl")


def render_cobalt_split(
    prs: Presentation, theme: Theme, brand: BrandPack, spec: Dict[str, Any], search_dirs: List[Path]
) -> None:
    """Capstone S05/S11: Full Cobalt `#1B4EC4` canvas with left visual/photo + right oversized white editorial."""
    has_img = bool(spec.get("image"))
    layout_mode = spec.get("layout_mode", "cobalt_split" if has_img else "cobalt_statement")
    slide = new_slide(prs, theme, brand, mode=layout_mode)
    hdr_font = theme.ppt_font_family_header
    body_font = theme.ppt_font_family

    if has_img:
        img_path = resolve_asset_path(spec["image"], search_dirs)
        # Full-bleed edge-to-edge left visual down to the bottom white strip (y = 6.96")
        fit_image_cover(slide, img_path, 0.0, 0.0, 5.15, 6.96, name="cobalt_split_visual")
        rx, rw = 5.85, 6.75
    else:
        rx, rw = 0.90, 11.40

    if spec.get("eyebrow"):
        add_rich_textbox(slide, rx, 1.85, rw, 0.38, str(spec["eyebrow"]).upper(), body_font, 14.0, RGBColor(0xBF, 0xDB, 0xFE), bold=True, rich=False, name="cobalt_split_eyebrow")

    title_y = 2.35 if spec.get("eyebrow") else 2.15
    add_rich_textbox(slide, rx, title_y, rw, 1.55, str(spec.get("title", "")), hdr_font, 40.0, RGBColor(0xFF, 0xFF, 0xFF), bold=True, line_spacing=1.08, rich=False, name="cobalt_split_title")
    draw_periwinkle_rule(slide, rx, title_y + 1.64, min(rw, 6.20), 0.025, color_hex="93C5FD", name="cobalt_split_rule")

    if spec.get("subtitle"):
        add_rich_textbox(slide, rx, title_y + 1.92, rw, 1.40, str(spec["subtitle"]), body_font, 17.5, RGBColor(0xE0, 0xF2, 0xFE), line_spacing=1.28, name="cobalt_split_sub")
    write_speaker_notes(slide, spec.get("notes"))


def render_navy_stack(
    prs: Presentation, theme: Theme, brand: BrandPack, spec: Dict[str, Any], search_dirs: List[Path]
) -> None:
    """Capstone S19: Deep Navy `#183883` + bottom-left white/Cobalt hexes + left title + right 3 white points."""
    layout_mode = spec.get("layout_mode", "navy_dark")
    slide = new_slide(prs, theme, brand, mode=layout_mode)
    chrome_spec = {k: v for k, v in spec.items() if k not in ("title", "subtitle")}
    apply_content_chrome(slide, theme, brand, chrome_spec, dark=True, layout_mode=layout_mode)

    hdr_font = theme.ppt_font_family_header
    body_font = theme.ppt_font_family

    add_rich_textbox(slide, 0.65, 1.05, 5.10, 1.55, str(spec.get("title", "")), hdr_font, 38.0, RGBColor(0xFF, 0xFF, 0xFF), bold=True, line_spacing=1.08, rich=False, name="navy_stack_title")
    if spec.get("subtitle"):
        add_rich_textbox(slide, 0.65, 2.85, 5.05, 1.80, str(spec["subtitle"]), body_font, 17.0, RGBColor(0xE0, 0xF2, 0xFE), line_spacing=1.28, name="navy_stack_sub")

    items = (spec.get("items") or spec.get("rows") or [])[:4]
    rx = 6.45
    rw = SLIDE_W_IN - rx - 0.65
    n = max(1, len(items))
    step_h = 5.40 / n
    start_y = 1.05

    for idx, item in enumerate(items):
        iy = start_y + idx * step_h
        heading = item.get("heading") or item.get("label") or ""
        body = item.get("body") or item.get("desc") or ""
        add_rich_textbox(slide, rx, iy, rw, 0.42, str(heading), hdr_font, 18.5, RGBColor(0xFF, 0xFF, 0xFF), bold=True, rich=False, name=f"navy_stack_{idx}_hdr")
        add_rich_textbox(slide, rx, iy + 0.48, rw, max(0.55, step_h - 0.60), str(body), body_font, 15.0, RGBColor(0xE0, 0xF2, 0xFE), line_spacing=1.26, name=f"navy_stack_{idx}_body")


def render_navy_closing(
    prs: Presentation, theme: Theme, brand: BrandPack, spec: Dict[str, Any], search_dirs: List[Path]
) -> None:
    """Capstone S20: Deep Navy `#183883` closing / lecturer contact card with right white/Cobalt hexes."""
    slide = new_slide(prs, theme, brand, mode="navy_closing")
    hdr_font = theme.ppt_font_family_header
    body_font = theme.ppt_font_family

    # Large white institutional logos centered over left-center contact block
    if brand.logos_dark:
        add_logo_strip_left(slide.shapes, brand.logos_dark, x_start=0.82, y=2.15, height=0.68, gap=0.35)

    lines = spec.get("contact_lines") or []
    if not lines:
        for k in ("lecturer", "title", "email", "subtitle"):
            if spec.get(k):
                lines.append(str(spec[k]))

    y_cur = 3.45
    for idx, line in enumerate(lines[:5]):
        add_rich_textbox(
            slide,
            0.82,
            y_cur,
            7.85,
            0.52,
            str(line),
            hdr_font if idx == 0 else body_font,
            24.0 if idx == 0 else 18.5,
            RGBColor(0xFF, 0xFF, 0xFF),
            bold=(idx == 0),
            align=PP_ALIGN.LEFT,
            rich=False,
            name=f"closing_line_{idx}",
        )
        y_cur += 0.58 if idx == 0 else 0.50

    write_speaker_notes(slide, spec.get("notes"))


def render_photo_grid(
    prs: Presentation, theme: Theme, brand: BrandPack, spec: Dict[str, Any], search_dirs: List[Path]
) -> None:
    """Capstone S13: 2-4 column cropped photo profile / teamwork grid with bold name & role captions."""
    mode = str(spec.get("chrome", "content_open"))
    slide = new_slide(prs, theme, brand, mode=mode)
    slot = apply_content_chrome(slide, theme, brand, spec, layout_mode=mode)
    hdr_font = theme.ppt_font_family_header
    body_font = theme.ppt_font_family
    primary = theme.get_rgb("primary")
    body_col = theme.get_rgb("secondary")
    muted_col = theme.get_rgb("muted")
    surface = theme.get_rgb("surface_muted")
    border = theme.get_rgb("border")

    members = spec.get("members") or spec.get("items") or spec.get("photos") or []
    if not members:
        return
    members = members[:4]
    n = len(members)

    gap = 0.40 if n <= 3 else 0.28
    col_w = (slot.w - gap * (n - 1)) / n
    caption_h = 1.15
    photo_h = min(3.45, max(1.80, slot.h - caption_h - 0.16))
    y_photo = slot.y + max(0.0, (slot.h - (photo_h + caption_h)) / 2.0)

    for idx, m in enumerate(members):
        if isinstance(m, str):
            m = {"name": m}
        cx = slot.x + idx * (col_w + gap)
        img_ref = m.get("image") or m.get("photo")
        img_path = resolve_asset_path(str(img_ref), search_dirs) if img_ref else None
        if img_path:
            fit_image_cover(slide, img_path, cx, y_photo, col_w, photo_h, name=f"member_photo_{idx}")
        else:
            # Clean bordered placeholder card so YAML works even before photos are dropped in
            ph = add_rect(slide, cx, y_photo, col_w, photo_h, surface, border_color=border, border_pt=1.0, name=f"member_placeholder_{idx}")
            initials = "".join(w[0].upper() for w in str(m.get("name", "M")).split()[:2]) or "P"
            tf = ph.text_frame
            tf.word_wrap = True
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            r = p.add_run()
            r.text = initials
            r.font.name = hdr_font
            r.font.size = Pt(28.0)
            r.font.bold = True
            r.font.color.rgb = muted_col

        name_txt = str(m.get("name") or m.get("title") or "")
        role_txt = str(m.get("role") or m.get("subtitle") or m.get("caption") or "")
        if name_txt:
            add_rich_textbox(
                slide,
                cx,
                y_photo + photo_h + 0.16,
                col_w,
                0.42,
                name_txt,
                hdr_font,
                18.0,
                primary,
                bold=True,
                align=PP_ALIGN.CENTER,
                rich=False,
                name=f"member_name_{idx}",
            )
        if role_txt:
            add_rich_textbox(
                slide,
                cx,
                y_photo + photo_h + 0.58,
                col_w,
                0.52,
                role_txt,
                body_font,
                14.0,
                body_col,
                align=PP_ALIGN.CENTER,
                line_spacing=1.18,
                name=f"member_role_{idx}",
            )


def render_title_only(
    prs: Presentation, theme: Theme, brand: BrandPack, spec: Dict[str, Any], search_dirs: List[Path]
) -> None:
    """Capstone S04: Title-only canvas on bottom-left hex layout (`content_hex_bl` by default)."""
    mode = str(spec.get("chrome", "content_hex_bl"))
    slide = new_slide(prs, theme, brand, mode=mode)
    slot = apply_content_chrome(slide, theme, brand, spec, layout_mode=mode, title_pt=30.0)
    img_ref = spec.get("image")
    if img_ref:
        img_path = resolve_asset_path(str(img_ref), search_dirs)
        if img_path:
            # Keep clear of bottom-left hexes if using content_hex_bl
            img_x = slot.x + (2.60 if mode == "content_hex_bl" else 0.0)
            img_w = slot.x + slot.w - img_x
            fit_image_in_box(slide, img_path, img_x, slot.y, img_w, slot.h, name="title_only_image")


def render_blank(
    prs: Presentation, theme: Theme, brand: BrandPack, spec: Dict[str, Any], search_dirs: List[Path]
) -> None:
    """Capstone S10: Clean branded open canvas (logos + bottom Cobalt banner), optional centered visual/note."""
    mode = str(spec.get("chrome", "content_open"))
    slide = new_slide(prs, theme, brand, mode=mode)
    slot = apply_content_chrome(slide, theme, brand, spec, layout_mode=mode)
    img_ref = spec.get("image")
    if img_ref:
        img_path = resolve_asset_path(str(img_ref), search_dirs)
        if img_path:
            fit_image_in_box(slide, img_path, slot.x, slot.y, slot.w, slot.h, name="blank_canvas_image")
    elif spec.get("body"):
        add_rich_textbox(
            slide,
            slot.x + 0.60,
            slot.y + 0.40,
            slot.w - 1.20,
            slot.h - 0.80,
            str(spec["body"]),
            theme.ppt_font_family,
            18.0,
            theme.get_rgb("secondary"),
            align=PP_ALIGN.CENTER,
            valign=MSO_ANCHOR.MIDDLE,
            line_spacing=1.28,
            name="blank_canvas_body",
        )


LECTURE_ARCHETYPES: Dict[str, ArchetypeRenderer] = {
    # Golden baseline (14)
    "cover": render_cover,
    "three_cards": render_three_cards,
    "two_cards": render_two_cards,
    "numbered_rows": render_numbered_rows,
    "two_tables": render_two_tables,
    "kpi_and_two_cards": render_kpi_and_two_cards,
    "plot_full": render_plot_full,
    "plot_and_note": render_plot_and_note,
    "table_and_formula": render_table_and_formula,
    "split_diagram": render_split_diagram,
    "code_and_note": render_code_and_note,
    "formula_and_cards": render_formula_and_cards,
    "plot_and_table": render_plot_and_table,
    "dark_wrapup": render_dark_wrapup,
    # v0.1 open-editorial, pacing & native chart archetypes (5)
    "section_divider": render_section_divider,
    "open_concept": render_open_concept,
    "open_statement": render_open_statement,
    "chart_full": render_plot_full,
    "chart_and_note": render_plot_and_note,
    # v0.2 Capstone-faithful open-editorial archetypes (10)
    "editorial_bullets": render_editorial_bullets,
    "editorial_columns": render_editorial_columns,
    "hex_quadrant": render_hex_quadrant,
    "hex_stack": render_hex_stack,
    "icon_pillars": render_icon_pillars,
    "icon_stack": render_icon_stack,
    "kpi_stack": render_kpi_stack,
    "cobalt_split": render_cobalt_split,
    "navy_stack": render_navy_stack,
    "navy_closing": render_navy_closing,
    # v1.0 Complete Capstone parity archetypes (4: photo_grid + team_grid alias, title_only, blank)
    "photo_grid": render_photo_grid,
    "team_grid": render_photo_grid,
    "title_only": render_title_only,
    "blank": render_blank,
}
