"""Master-aware slide chrome, CanvasSlot allocator, and speaker notes writer.

[MJW/AGY]
- When `BrandPack.has_master` is True, slides are instantiated directly from the locked
  Slide Master layouts (`Lecture Cover`, `Lecture Content`, `Lecture Dark`), keeping
  institutional logos, canvas background, and cropped hex motifs off the foreground shape tree.
- When no `master.pptx` is present (inline `branding:` dict), falls back cleanly to
  rendering chrome dynamically with dynamic `logo_strip_end_x` tracker alignment.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any, Dict, Optional

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from src.ppt_engine.theme_engine import Theme, strip_shape_shadows

from .brand import add_logo_strip_left, get_image_ratio
from .models import (
    DEFAULT_CONTENT_W,
    DEFAULT_MARGIN_X,
    SLIDE_H_IN,
    SLIDE_W_IN,
    BrandPack,
    CanvasSlot,
)
from .typography import add_rich_textbox, enforce_projector_floor, estimate_text_height_in


def add_rect(
    slide: Any,
    x: float,
    y: float,
    w: float,
    h: float,
    fill_color: Optional[RGBColor] = None,
    border_color: Optional[RGBColor] = None,
    border_pt: float = 1.0,
    name: Optional[str] = None,
) -> Any:
    """Add a shadow-free sharp rectangle."""
    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        sh.name = name
    if fill_color is not None:
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill_color
    else:
        sh.fill.background()
    if border_color is not None:
        sh.line.color.rgb = border_color
        sh.line.width = Pt(border_pt)
    else:
        sh.line.fill.background()
    strip_shape_shadows(sh)
    return sh


def fit_image_in_box(
    slide: Any,
    img_path: Optional[Path],
    box_x: float,
    box_y: float,
    box_w: float,
    box_h: float,
    pad: float = 0.14,
    name: str = "lecture_image",
) -> Optional[Any]:
    """Place an image aspect-ratio-safely centered inside a bounding box."""
    if img_path is None or not img_path.exists():
        return None
    ratio = get_image_ratio(img_path)
    avail_w = max(0.2, box_w - 2 * pad)
    avail_h = max(0.2, box_h - 2 * pad)
    if avail_w / avail_h > ratio:
        draw_h = avail_h
        draw_w = draw_h * ratio
    else:
        draw_w = avail_w
        draw_h = draw_w / ratio
    cx = box_x + (box_w - draw_w) / 2.0
    cy = box_y + (box_h - draw_h) / 2.0
    pic = slide.shapes.add_picture(str(img_path), Inches(cx), Inches(cy), width=Inches(draw_w), height=Inches(draw_h))
    pic.name = name
    return pic


def fit_image_cover(
    slide: Any,
    img_path: Optional[Path],
    box_x: float,
    box_y: float,
    box_w: float,
    box_h: float,
    name: str = "lecture_cover_image",
) -> Optional[Any]:
    """Place an image edge-to-edge (`object-fit: cover`) using exact OOXML crop percentages."""
    if img_path is None or not img_path.exists():
        return None
    img_ratio = get_image_ratio(img_path)
    box_ratio = box_w / max(0.01, box_h)
    pic = slide.shapes.add_picture(str(img_path), Inches(box_x), Inches(box_y), width=Inches(box_w), height=Inches(box_h))
    pic.name = name
    if img_ratio > box_ratio:
        # Image is wider than box -> crop left & right evenly
        keep = box_ratio / img_ratio
        crop = (1.0 - keep) / 2.0
        pic.crop_left = crop
        pic.crop_right = crop
    elif img_ratio < box_ratio:
        # Image is taller than box -> crop top & bottom evenly
        keep = img_ratio / box_ratio
        crop = (1.0 - keep) / 2.0
        pic.crop_top = crop
        pic.crop_bottom = crop
    return pic


def create_lecture_presentation(brand: BrandPack) -> Presentation:
    """Open the locked Brand Pack `master.pptx` if available, else create a clean 16:9 deck."""
    if brand.has_master and brand.master_pptx is not None:
        prs = Presentation(str(brand.master_pptx))
        # Ensure clean 0 slides in case template had a sample slide
        while len(prs.slides) > 0:
            rId = prs.slides._sldIdLst[0].rId
            prs.part.drop_rel(rId)
            del prs.slides._sldIdLst[0]
        return prs
    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W_IN)
    prs.slide_height = Inches(SLIDE_H_IN)
    return prs


def _find_layout(prs: Presentation, target_name: str) -> Any:
    for layout in prs.slide_layouts:
        if layout.name == target_name:
            return layout
    return prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[0]


def new_slide(
    prs: Presentation,
    theme: Theme,
    brand: BrandPack,
    mode: str = "content",
    override_bg: Optional[RGBColor] = None,
) -> Any:
    """Create a slide using the locked master layout (`cover` | `content` | `dark`)."""
    if brand.has_master:
        layout_name = brand.layout_names.get(mode, "Lecture Content")
        slide = prs.slides.add_slide(_find_layout(prs, layout_name))
        if override_bg is not None:
            fill = slide.background.fill
            fill.solid()
            fill.fore_color.rgb = override_bg
        return slide

    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg = override_bg or (theme.get_rgb("primary") if mode == "dark" else theme.get_rgb("background"))
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = bg
    return slide


def write_speaker_notes(slide: Any, notes: Optional[str]) -> None:
    """Write optional presenter cues into PowerPoint's native `notes_slide`."""
    if not notes:
        return
    notes_slide = slide.notes_slide
    tf = notes_slide.notes_text_frame
    tf.text = str(notes).strip()


def apply_content_chrome(
    slide: Any,
    theme: Theme,
    brand: BrandPack,
    spec: Dict[str, Any],
    dark: bool = False,
    layout_mode: str = "content_open",
    title_pt: float = 24.0,
) -> CanvasSlot:
    """Apply header, dynamic tracker, optional takeaway bar, and page number; return `CanvasSlot`.

    If `brand.has_master` is True, logos, clipped vector hex clusters, background, and
    trapezoid/text footer live on the locked Slide Master and are NOT duplicated as foreground shapes.
    """
    hdr_font = theme.ppt_font_family_header
    body_font = theme.ppt_font_family
    mono_font = theme.ppt_font_family_mono
    min_pt = enforce_projector_floor(12.0, theme)

    has_top_right_hex = layout_mode in ("content_hex_top", "content_hex_top_footer")
    has_banner_footer = layout_mode in ("content", "content_open", "content_hex_top")
    is_cobalt = layout_mode in ("cobalt_split", "cobalt_statement")
    is_dark = dark or is_cobalt or layout_mode in ("dark", "navy_dark", "navy_closing")

    tracker_color = RGBColor(0xBF, 0xDB, 0xFE) if is_dark else theme.get_rgb("accent")
    title_color = RGBColor(0xFF, 0xFF, 0xFF) if is_dark else theme.get_rgb("primary")
    sub_color = RGBColor(0xE0, 0xF2, 0xFE) if is_dark else theme.get_rgb("secondary")
    muted_color = RGBColor(0xBF, 0xDB, 0xFE) if is_dark else theme.get_rgb("muted")

    # Fallback chrome when no locked master.pptx is active
    logo_end_x = brand.logo_strip_end_x
    if not brand.has_master:
        logos = brand.logos_dark if is_dark else brand.logos_light
        logo_end_x = add_logo_strip_left(slide.shapes, logos, x_start=0.28, y=0.16, height=0.38, gap=0.16)
        line_color = theme.get_rgb("accent_secondary") if is_dark else theme.get_rgb("border")
        add_rect(slide, DEFAULT_MARGIN_X, 6.96, DEFAULT_CONTENT_W, 0.015, fill_color=line_color, name="chrome_footer_rule")

    # Dynamic tracker separator placed immediately after the measured logo strip
    tracker = spec.get("tracker", "")
    if tracker:
        has_logos = bool(brand.logos_dark if is_dark else brand.logos_light)
        if has_logos and logo_end_x and logo_end_x > DEFAULT_MARGIN_X:
            sep_x = logo_end_x + 0.16
            sep_color = RGBColor(0x93, 0xC5, 0xFD) if is_dark else theme.get_rgb("border")
            add_rect(slide, sep_x, 0.21, 0.018, 0.28, fill_color=sep_color, name="chrome_tracker_sep")
            tracker_x = sep_x + 0.14
        else:
            tracker_x = DEFAULT_MARGIN_X
        max_tracker_right = 8.85 if has_top_right_hex else 12.60
        tracker_w = max(2.2, max_tracker_right - tracker_x)
        add_rich_textbox(
            slide,
            tracker_x,
            0.20,
            tracker_w,
            0.32,
            str(tracker).upper(),
            body_font,
            min_pt,
            tracker_color,
            bold=True,
            rich=False,
            name="chrome_tracker",
        )

    # Adaptive Action / Concept Title (clears top-right hexes when present & grows cleanly for 2-line titles)
    title = spec.get("title", "")
    title_y = 0.68
    content_top = 1.24
    if title:
        title_w = 8.20 if has_top_right_hex else DEFAULT_CONTENT_W
        est_h = estimate_text_height_in(str(title), title_pt, title_w, line_spacing=1.08, buffer=1.12)
        title_h = max(0.48, min(1.20, est_h))
        add_rich_textbox(
            slide,
            DEFAULT_MARGIN_X,
            title_y,
            title_w,
            title_h,
            str(title),
            hdr_font,
            title_pt,
            title_color,
            bold=True,
            line_spacing=1.08,
            rich=False,
            name="chrome_title",
        )
        content_top = title_y + title_h + 0.06

    subtitle = spec.get("subtitle", "")
    if subtitle:
        sub_w = 8.40 if has_top_right_hex else DEFAULT_CONTENT_W
        sub_pt = max(min_pt, 13.0)
        est_sub_h = estimate_text_height_in(str(subtitle), sub_pt, sub_w, line_spacing=1.15, buffer=1.18)
        sub_h = max(0.36, min(0.85, est_sub_h + 0.04))
        add_rich_textbox(
            slide,
            DEFAULT_MARGIN_X,
            content_top - 0.02,
            sub_w,
            sub_h,
            str(subtitle),
            body_font,
            sub_pt,
            sub_color,
            lead_color=title_color,
            mono_font=mono_font,
            name="chrome_subtitle",
        )
        content_top = content_top + sub_h + 0.12

    # Footer text (only when no master provides the locked trapezoid/right-footer chrome)
    if not brand.has_master:
        footer_text = spec.get("footer_text", brand.footer_text)
        if footer_text:
            add_rich_textbox(
                slide,
                DEFAULT_MARGIN_X,
                7.04,
                10.80,
                0.34,
                str(footer_text),
                body_font,
                min_pt,
                muted_color,
                rich=False,
                name="chrome_footer_text",
            )

    # Crisp slide number — positioned cleanly so it never collides with master trapezoid or right footer
    if "id" in spec:
        if brand.has_master and has_banner_footer:
            # Tucked cleanly inside the right edge of the Cobalt trapezoid banner in white
            num_x = 11.55
            num_w = 0.80
            num_color = RGBColor(0xFF, 0xFF, 0xFF)
            num_align = PP_ALIGN.RIGHT
        elif brand.has_master:
            # Right-footer layouts: place page number at bottom-left (or skip if bottom-left hex covers it)
            if layout_mode in ("content_hex_bl", "dark", "navy_dark"):
                num_x = 4.10
                num_w = 0.80
                num_color = muted_color
                num_align = PP_ALIGN.LEFT
            else:
                num_x = DEFAULT_MARGIN_X
                num_w = 0.80
                num_color = muted_color
                num_align = PP_ALIGN.LEFT
        else:
            num_x = SLIDE_W_IN - DEFAULT_MARGIN_X - 0.90
            num_w = 0.90
            num_color = tracker_color
            num_align = PP_ALIGN.RIGHT

        add_rich_textbox(
            slide,
            num_x,
            7.04,
            num_w,
            0.34,
            f"{int(spec['id']):02d}",
            body_font,
            min_pt,
            num_color,
            bold=True,
            align=num_align,
            rich=False,
            name="chrome_page_num",
        )

    # Optional takeaway bar — reclaims 0.78" automatically when omitted
    takeaway = spec.get("takeaway")
    if takeaway:
        bar_bg = theme.get_rgb("accent") if is_dark else RGBColor(0xF1, 0xF5, 0xF9)
        bar_border = None if is_dark else theme.get_rgb("border")
        bar_fg = RGBColor(0xFF, 0xFF, 0xFF) if is_dark else theme.get_rgb("primary")
        add_rect(slide, DEFAULT_MARGIN_X, 6.20, DEFAULT_CONTENT_W, 0.58, fill_color=bar_bg, border_color=bar_border, border_pt=0.75, name="chrome_takeaway_bg")
        add_rect(slide, DEFAULT_MARGIN_X, 6.20, 0.08, 0.58, fill_color=RGBColor(0x93, 0xC5, 0xFD) if is_dark else theme.get_rgb("accent"), name="chrome_takeaway_stripe")
        add_rich_textbox(
            slide,
            DEFAULT_MARGIN_X + 0.22,
            6.24,
            DEFAULT_CONTENT_W - 0.34,
            0.50,
            str(takeaway),
            body_font,
            min_pt,
            bar_fg,
            bold=True,
            valign=MSO_ANCHOR.MIDDLE,
            rich=False,
            name="chrome_takeaway_text",
        )
        content_bottom = 6.06
    else:
        content_bottom = 6.80

    write_speaker_notes(slide, spec.get("notes"))
    return CanvasSlot(
        x=DEFAULT_MARGIN_X,
        y=content_top,
        w=DEFAULT_CONTENT_W,
        h=max(1.0, content_bottom - content_top),
    )
