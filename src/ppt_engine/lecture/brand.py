"""Brand Pack loader, path resolver, and locked Slide Master (`master.pptx`) builder.

[MJW/AGY] Solves:
- Relative asset resolution (no hardcoded `TEMP/...` paths)
- Dynamic logo strip measurement (no hardcoded `x = 4.24"` tracker separator)
- Locked 3-layout `master.pptx` (`Lecture Cover`, `Lecture Content`, `Lecture Dark`)
  so institutional chrome lives on the Slide Master instead of ~230 loose slide shapes
- Explicit `exclusion_zones` for deterministic 2D collision validation
"""

from __future__ import annotations

from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple, Union

import yaml
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.oxml.shapes.autoshape import CT_Shape
from pptx.oxml.shapes.picture import CT_Picture
from pptx.util import Inches

from src.ppt_engine.theme_engine import Theme, load_theme, strip_shape_shadows

from .models import (
    DEFAULT_CONTENT_W,
    DEFAULT_MARGIN_X,
    SLIDE_H_IN,
    SLIDE_W_IN,
    BrandPack,
    Rect,
)
from .vector_geom import (
    COBALT_HEX,
    NAVY_HEX,
    PERIWINKLE_HEX,
    WHITE_HEX,
    add_layout_textbox,
    draw_bottom_left_hex_cluster,
    draw_bottom_trapezoid_banner,
    draw_cover_left_wedge,
    draw_cover_right_hex_cluster,
    draw_right_footer_text,
    draw_split_bottom_bar,
    draw_top_right_hex_cluster,
)


def get_image_ratio(path: Path) -> float:
    """Return width/height aspect ratio of a raster image."""
    with Image.open(path) as im:
        w, h = im.size
        return w / max(1, h)


def resolve_asset_path(raw: Optional[Union[str, Path]], search_dirs: List[Path]) -> Optional[Path]:
    """Resolve an asset path relative to Brand Pack dir, spec dir, or CWD."""
    if not raw:
        return None
    p = Path(raw)
    if p.is_absolute() and p.exists():
        return p
    for base in search_dirs:
        candidate = (base / p).resolve()
        if candidate.exists():
            return candidate
    if p.exists():
        return p.resolve()
    return None


def measure_logo_strip_end_x(
    logo_paths: List[Path],
    x_start: float = DEFAULT_MARGIN_X,
    height: float = 0.32,
    gap: float = 0.12,
) -> float:
    """Measure the exact right edge `x` (inches) of a horizontal logo strip."""
    cur_x = x_start
    placed = 0
    for p in logo_paths:
        if not p.exists():
            continue
        cur_x += height * get_image_ratio(p) + gap
        placed += 1
    if placed == 0:
        return x_start
    return round(cur_x - gap, 3)


def _add_picture_to_container(
    container_shapes: Any,
    img_path: Path,
    x_in: float,
    y_in: float,
    w_in: float,
    h_in: float,
    name: str,
) -> Any:
    """Add a picture to either `SlideShapes` OR `LayoutShapes` cleanly."""
    if hasattr(container_shapes, "add_picture"):
        pic = container_shapes.add_picture(str(img_path), Inches(x_in), Inches(y_in), width=Inches(w_in), height=Inches(h_in))
        pic.name = name
        return pic
    # LayoutShapes path: attach image part via SlideLayoutPart and append CT_Picture
    _image_part, rId = container_shapes.part.get_or_add_image_part(str(img_path))
    shape_id = container_shapes._next_shape_id
    pic_elm = CT_Picture.new_pic(
        shape_id,
        name,
        img_path.name,
        rId,
        int(Inches(x_in)),
        int(Inches(y_in)),
        int(Inches(w_in)),
        int(Inches(h_in)),
    )
    container_shapes._spTree.append(pic_elm)
    return container_shapes._shape_factory(pic_elm)


def _add_rect_to_layout(
    layout_shapes: Any,
    x_in: float,
    y_in: float,
    w_in: float,
    h_in: float,
    fill_color: RGBColor,
    name: str,
) -> Any:
    """Add a shadow-free solid rectangle onto a SlideLayout."""
    shape_id = layout_shapes._next_shape_id
    sp = CT_Shape.new_autoshape_sp(
        shape_id,
        name,
        "rect",
        int(Inches(x_in)),
        int(Inches(y_in)),
        int(Inches(w_in)),
        int(Inches(h_in)),
    )
    layout_shapes._spTree.append(sp)
    sh = layout_shapes._shape_factory(sp)
    sh.fill.solid()
    sh.fill.fore_color.rgb = fill_color
    sh.line.fill.background()
    strip_shape_shadows(sh)
    return sh


def add_logo_strip_left(
    container_shapes: Any,
    logo_paths: List[Path],
    x_start: float,
    y: float,
    height: float,
    gap: float = 0.12,
) -> float:
    """Place a left-aligned logo strip onto a slide or slide layout and return end `x`."""
    cur_x = x_start
    placed = 0
    for p in logo_paths:
        if not p.exists():
            continue
        w = height * get_image_ratio(p)
        _add_picture_to_container(container_shapes, p, cur_x, y, w, height, f"brand_logo_{placed + 1}")
        cur_x += w + gap
        placed += 1
    return round(cur_x - gap, 3) if placed > 0 else x_start


def _crop_edge_image_to_canvas(
    img_path: Path,
    target_w_in: float,
    target_h_in: float,
    x_in: float,
    y_in: float,
    out_cache_path: Path,
) -> Tuple[Path, float, float, float, float]:
    """Crop an edge motif cleanly to slide bounds so nothing overhangs the canvas.

    Returns (saved_path, clamped_x, clamped_y, clamped_w, clamped_h).
    """
    with Image.open(img_path) as im:
        im_rgba = im.convert("RGBA")
        px_w, px_h = im_rgba.size

        vis_x0 = max(0.0, x_in)
        vis_y0 = max(0.0, y_in)
        vis_x1 = min(SLIDE_W_IN, x_in + target_w_in)
        vis_y1 = min(SLIDE_H_IN, y_in + target_h_in)

        if vis_x1 <= vis_x0 or vis_y1 <= vis_y0:
            return img_path, x_in, y_in, target_w_in, target_h_in

        frac_l = (vis_x0 - x_in) / target_w_in
        frac_t = (vis_y0 - y_in) / target_h_in
        frac_r = (vis_x1 - x_in) / target_w_in
        frac_b = (vis_y1 - y_in) / target_h_in

        crop_box = (
            max(0, int(round(frac_l * px_w))),
            max(0, int(round(frac_t * px_h))),
            min(px_w, int(round(frac_r * px_w))),
            min(px_h, int(round(frac_b * px_h))),
        )
        cropped = im_rgba.crop(crop_box)
        out_cache_path.parent.mkdir(parents=True, exist_ok=True)
        cropped.save(out_cache_path, format="PNG")
        return out_cache_path, vis_x0, vis_y0, vis_x1 - vis_x0, vis_y1 - vis_y0


def _clear_layout_placeholders(layout: Any) -> None:
    """Remove default PowerPoint placeholder shapes from a SlideLayout cleanly."""
    sp_tree = layout.shapes._spTree
    for sh in list(layout.shapes):
        sp_tree.remove(sh._element)


def _set_bg_solid(target: Any, color: RGBColor) -> None:
    fill = target.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def build_brand_master(
    brand_dir: Path,
    theme: Union[str, Path, Theme],
    logos_light: List[Path],
    logos_dark: List[Path],
    hex_graphic_light: Optional[Path] = None,
    hex_graphic_dark: Optional[Path] = None,
    footer_text: str = "",
    footer_banner_text: str = "",
    cover_wedge_text: str = "",
    brand_name: str = "lecture_brand",
) -> Tuple[Path, Path]:
    """Generate a locked 10-layout pure-vector `master.pptx` and paired `brand.yaml` inside `brand_dir`.

    All decorative hexagons, trapezoid banners, and angled wedges are emitted as mathematically
    canvas-clipped native DrawingML `<a:custGeom>` polygons (zero raster hex bloat, zero off-canvas
    overflow, razor-sharp at 4K projector resolution).

    Layouts created on the Slide Master (using OOXML layout slots 0..9):
      0. `Lecture Cover`                  (S01: white + right multi-hex cascade + bottom-left Cobalt wedge)
      1. `Lecture Content Hex-Top Banner` (S02/S03/S07: white + top-right 3-tone hex + bottom Cobalt trapezoid)
      2. `Lecture Content Open Banner`    (S08/S10/S12/S13/S21: pure white, no hexes + bottom Cobalt trapezoid)
      3. `Lecture Content Hex-BL Footer`  (S04/S14/S18: white + bottom-left 2-tone hex + right navy text footer)
      4. `Lecture Content Minimal Footer` (S06/S16/S17: pure white, no hexes + right navy text footer)
      5. `Lecture Content Hex-Top Footer` (S15: white + top-right 3-tone hex + right navy text footer)
      6. `Lecture Cobalt Split`           (S05: Cobalt #1B4EC4 + bottom white strip w/ angled left Cobalt wedge)
      7. `Lecture Cobalt Statement`       (S09/S11: full-bleed Cobalt #1B4EC4 + white logos + white text footer)
      8. `Lecture Navy Dark`              (S19: Deep Navy #183883 + bottom-left white/Cobalt hex + white footer)
      9. `Lecture Navy Closing`           (S20: Deep Navy #183883 + right white/Cobalt/Peri hex + wedge text)
    """
    brand_dir = Path(brand_dir).resolve()
    brand_dir.mkdir(parents=True, exist_ok=True)
    assets_dir = brand_dir / "assets"
    assets_dir.mkdir(parents=True, exist_ok=True)

    resolved_theme = load_theme(theme) if not isinstance(theme, Theme) else theme
    font_name = resolved_theme.ppt_font_family
    white_rgb = RGBColor(0xFF, 0xFF, 0xFF)
    navy_rgb = resolved_theme.get_rgb("primary")
    cobalt_rgb = resolved_theme.get_rgb("accent")
    primary_hex = resolved_theme.get_hex("primary") or f"#{NAVY_HEX}"
    cobalt_hex = resolved_theme.get_hex("accent") or f"#{COBALT_HEX}"
    banner_label = footer_banner_text or footer_text

    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W_IN)
    prs.slide_height = Inches(SLIDE_H_IN)

    # Copy logos into brand/assets/ for 100% self-contained portability
    rel_logos_light: List[str] = []
    abs_logos_light: List[Path] = []
    for idx, src in enumerate(logos_light, 1):
        if not src.exists():
            continue
        dst = assets_dir / f"logo_light_{idx}{src.suffix.lower()}"
        if src.resolve() != dst.resolve():
            dst.write_bytes(src.read_bytes())
        rel_logos_light.append(str(dst.relative_to(brand_dir)))
        abs_logos_light.append(dst)

    rel_logos_dark: List[str] = []
    abs_logos_dark: List[Path] = []
    for idx, src in enumerate(logos_dark, 1):
        if not src.exists():
            continue
        dst = assets_dir / f"logo_dark_{idx}{src.suffix.lower()}"
        if src.resolve() != dst.resolve():
            dst.write_bytes(src.read_bytes())
        rel_logos_dark.append(str(dst.relative_to(brand_dir)))
        abs_logos_dark.append(dst)

    # Clean up any legacy cropped raster hex PNGs so the Brand Pack stays pure-vector & lightweight
    for stale_png in ("hex_light.png", "hex_dark.png", "hex_cover_cropped.png", "hex_content_cropped.png", "hex_dark_cropped.png"):
        stale = assets_dir / stale_png
        if stale.exists():
            stale.unlink()

    def _init_layout(slot_idx: int, name: str, bg_rgb: RGBColor) -> Any:
        lay = prs.slide_layouts[slot_idx]
        lay.name = name
        _clear_layout_placeholders(lay)
        _set_bg_solid(lay, bg_rgb)
        return lay

    # 0. Lecture Cover (S01)
    lay_cover = _init_layout(0, "Lecture Cover", white_rgb)
    add_logo_strip_left(lay_cover.shapes, abs_logos_light, x_start=0.28, y=0.18, height=0.52, gap=0.22)
    draw_cover_right_hex_cluster(lay_cover.shapes, dark=False, primary_hex=primary_hex, cobalt_hex=cobalt_hex, periwinkle_hex=PERIWINKLE_HEX)
    draw_cover_left_wedge(lay_cover.shapes, cover_wedge_text, font_name=font_name, fill_hex=cobalt_hex)

    # 1. Lecture Content Hex-Top Banner (S02, S03, S07)
    lay_hex_top_banner = _init_layout(1, "Lecture Content Hex-Top Banner", white_rgb)
    end_x_light = add_logo_strip_left(lay_hex_top_banner.shapes, abs_logos_light, x_start=0.28, y=0.16, height=0.38, gap=0.16)
    draw_top_right_hex_cluster(lay_hex_top_banner.shapes, primary_hex=primary_hex, cobalt_hex=cobalt_hex, periwinkle_hex=PERIWINKLE_HEX)
    draw_bottom_trapezoid_banner(lay_hex_top_banner.shapes, banner_label, font_name=font_name, fill_hex=cobalt_hex)

    # 2. Lecture Content Open Banner (S08, S10, S12, S13, S21 — maximum open canvas, zero corner hexes)
    lay_open_banner = _init_layout(2, "Lecture Content Open Banner", white_rgb)
    add_logo_strip_left(lay_open_banner.shapes, abs_logos_light, x_start=0.28, y=0.16, height=0.38, gap=0.16)
    draw_bottom_trapezoid_banner(lay_open_banner.shapes, banner_label, font_name=font_name, fill_hex=cobalt_hex)

    # 3. Lecture Content Hex-BL Footer (S04, S14, S18 — bottom-left hex + right text footer)
    lay_hex_bl_footer = _init_layout(3, "Lecture Content Hex-BL Footer", white_rgb)
    add_logo_strip_left(lay_hex_bl_footer.shapes, abs_logos_light, x_start=0.28, y=0.16, height=0.38, gap=0.16)
    draw_bottom_left_hex_cluster(lay_hex_bl_footer.shapes, dark=False, primary_hex=primary_hex, cobalt_hex=cobalt_hex)
    draw_right_footer_text(lay_hex_bl_footer.shapes, banner_label, font_name=font_name, color_hex=primary_hex)

    # 4. Lecture Content Minimal Footer (S06, S16, S17 — pure open white + right text footer)
    lay_minimal_footer = _init_layout(4, "Lecture Content Minimal Footer", white_rgb)
    add_logo_strip_left(lay_minimal_footer.shapes, abs_logos_light, x_start=0.28, y=0.16, height=0.38, gap=0.16)
    draw_right_footer_text(lay_minimal_footer.shapes, banner_label, font_name=font_name, color_hex=primary_hex)

    # 5. Lecture Content Hex-Top Footer (S15 — top-right hex + right text footer)
    lay_hex_top_footer = _init_layout(5, "Lecture Content Hex-Top Footer", white_rgb)
    add_logo_strip_left(lay_hex_top_footer.shapes, abs_logos_light, x_start=0.28, y=0.16, height=0.38, gap=0.16)
    draw_top_right_hex_cluster(lay_hex_top_footer.shapes, primary_hex=primary_hex, cobalt_hex=cobalt_hex, periwinkle_hex=PERIWINKLE_HEX)
    draw_right_footer_text(lay_hex_top_footer.shapes, banner_label, font_name=font_name, color_hex=primary_hex)

    # 6. Lecture Cobalt Split (S05 — Cobalt canvas + top-right white logos + bottom white strip w/ left Cobalt wedge)
    lay_cobalt_split = _init_layout(6, "Lecture Cobalt Split", cobalt_rgb)
    # Place white logos aligned on the right half so left half can hold a full-bleed photo/visual
    strip_w = measure_logo_strip_end_x(abs_logos_dark, x_start=0.0, height=0.38, gap=0.16)
    add_logo_strip_left(lay_cobalt_split.shapes, abs_logos_dark, x_start=max(5.8, SLIDE_W_IN - strip_w - 0.35), y=0.18, height=0.38, gap=0.16)
    draw_split_bottom_bar(lay_cobalt_split.shapes, banner_label, font_name=font_name, cobalt_hex=cobalt_hex, navy_hex=primary_hex)

    # 7. Lecture Cobalt Statement (S09, S11 — full-bleed Cobalt #1B4EC4 + top-left white logos + white text footer)
    lay_cobalt_stmt = _init_layout(7, "Lecture Cobalt Statement", cobalt_rgb)
    end_x_dark = add_logo_strip_left(lay_cobalt_stmt.shapes, abs_logos_dark, x_start=0.28, y=0.16, height=0.38, gap=0.16)
    draw_right_footer_text(lay_cobalt_stmt.shapes, banner_label, font_name=font_name, color_hex=WHITE_HEX)

    # 8. Lecture Navy Dark (S19 — Deep Navy #183883 + bottom-left white/Cobalt hex + white text footer)
    lay_navy_dark = _init_layout(8, "Lecture Navy Dark", navy_rgb)
    add_logo_strip_left(lay_navy_dark.shapes, abs_logos_dark, x_start=0.28, y=0.16, height=0.38, gap=0.16)
    draw_bottom_left_hex_cluster(lay_navy_dark.shapes, dark=True, primary_hex=primary_hex, cobalt_hex=cobalt_hex)
    draw_right_footer_text(lay_navy_dark.shapes, banner_label, font_name=font_name, color_hex=WHITE_HEX)

    # 9. Lecture Navy Closing (S20 — Deep Navy #183883 + right white/Cobalt/Peri hex cascade + bottom-left wedge text)
    lay_navy_closing = _init_layout(9, "Lecture Navy Closing", navy_rgb)
    draw_cover_right_hex_cluster(lay_navy_closing.shapes, dark=True, primary_hex=primary_hex, cobalt_hex=cobalt_hex, periwinkle_hex=PERIWINKLE_HEX)
    if cover_wedge_text:
        add_layout_textbox(
            lay_navy_closing.shapes,
            x_in=0.35,
            y_in=6.82,
            w_in=3.60,
            h_in=0.45,
            text=cover_wedge_text,
            font_name=font_name,
            font_size_pt=16.0,
            color_hex=WHITE_HEX,
            bold=True,
            align=PP_ALIGN.LEFT,
            name="master_closing_wedge_text",
        )

    master_path = brand_dir / "master.pptx"
    prs.save(master_path)

    # Exact exclusion zones matching the clipped vector clusters
    top_right_zone = [{"label": "top_right_hex", "x": 8.95, "y": 0.0, "w": 4.383, "h": 1.85}]
    bottom_left_zone = [{"label": "bottom_left_hex", "x": 0.0, "y": 5.55, "w": 3.65, "h": 1.95}]
    cover_zones = [
        {"label": "cover_right_hex", "x": 9.40, "y": 0.0, "w": 3.933, "h": 7.50},
        {"label": "cover_left_wedge", "x": 0.0, "y": 6.36, "w": 4.62, "h": 1.14},
    ]
    closing_zones = [
        {"label": "closing_right_hex", "x": 9.10, "y": 0.0, "w": 4.233, "h": 7.50},
    ]

    layout_names = {
        "cover": "Lecture Cover",
        "content": "Lecture Content Open Banner",
        "content_hex_top": "Lecture Content Hex-Top Banner",
        "content_open": "Lecture Content Open Banner",
        "content_hex_bl": "Lecture Content Hex-BL Footer",
        "content_minimal": "Lecture Content Minimal Footer",
        "content_hex_top_footer": "Lecture Content Hex-Top Footer",
        "cobalt_split": "Lecture Cobalt Split",
        "cobalt_statement": "Lecture Cobalt Statement",
        "dark": "Lecture Navy Dark",
        "navy_dark": "Lecture Navy Dark",
        "navy_closing": "Lecture Navy Closing",
    }

    manifest = {
        "name": brand_name,
        "footer_text": footer_text,
        "footer_banner_text": banner_label,
        "cover_wedge_text": cover_wedge_text,
        "master_pptx": "master.pptx",
        "logo_strip_end_x": round(max(end_x_light, end_x_dark), 3),
        "logos_light": rel_logos_light,
        "logos_dark": rel_logos_dark,
        "layout_names": layout_names,
        "exclusion_zones": {
            "cover": cover_zones,
            "content": [],
            "content_open": [],
            "content_minimal": [],
            "content_hex_top": top_right_zone,
            "content_hex_top_footer": top_right_zone,
            "content_hex_bl": bottom_left_zone,
            "cobalt_split": [],
            "cobalt_statement": [],
            "dark": bottom_left_zone,
            "navy_dark": bottom_left_zone,
            "navy_closing": closing_zones,
        },
    }
    manifest_path = brand_dir / "brand.yaml"
    manifest_path.write_text(yaml.safe_dump(manifest, sort_keys=False), encoding="utf-8")
    return master_path, manifest_path


def load_brand_pack(
    brand_source: Union[str, Path, Dict[str, Any]],
    spec_dir: Optional[Path] = None,
) -> BrandPack:
    """Load a BrandPack from a `brand.yaml` path, directory, or inline spec `branding:` dict."""
    search_dirs: List[Path] = []
    if spec_dir is not None:
        search_dirs.append(Path(spec_dir).resolve())
    search_dirs.append(Path.cwd().resolve())

    if isinstance(brand_source, (str, Path)):
        p = Path(brand_source)
        resolved = resolve_asset_path(p, search_dirs) or p
        if resolved.is_dir():
            yaml_path = resolved / "brand.yaml"
        else:
            yaml_path = resolved
        if not yaml_path.exists():
            raise FileNotFoundError(f"Brand Pack manifest not found: {yaml_path}")
        raw = yaml.safe_load(yaml_path.read_text(encoding="utf-8")) or {}
        base_dir = yaml_path.parent.resolve()
        search_dirs.insert(0, base_dir)
    else:
        raw = dict(brand_source or {})
        base_dir = (Path(spec_dir).resolve() if spec_dir else Path.cwd().resolve())

    def _resolve_list(items: Any) -> List[Path]:
        out: List[Path] = []
        for item in items or []:
            rp = resolve_asset_path(item, search_dirs)
            if rp is not None:
                out.append(rp)
        return out

    logos_light = _resolve_list(raw.get("logos_light"))
    logos_dark = _resolve_list(raw.get("logos_dark"))
    hex_light = resolve_asset_path(raw.get("hex_graphic_light"), search_dirs)
    hex_dark = resolve_asset_path(raw.get("hex_graphic_dark"), search_dirs)
    master_pptx = resolve_asset_path(raw.get("master_pptx"), search_dirs)

    end_x = raw.get("logo_strip_end_x")
    if end_x is None:
        end_x = max(
            measure_logo_strip_end_x(logos_light),
            measure_logo_strip_end_x(logos_dark),
        )

    exclusions: Dict[str, List[Rect]] = {}
    for mode, rect_list in (raw.get("exclusion_zones") or {}).items():
        exclusions[mode] = [
            Rect(
                x=float(r["x"]),
                y=float(r["y"]),
                w=float(r["w"]),
                h=float(r["h"]),
                label=str(r.get("label", mode)),
            )
            for r in (rect_list or [])
        ]

    # Default top-right hex exclusion zone if hex graphic exists and no explicit zones were set
    if not exclusions and (hex_light or hex_dark):
        ref = hex_light or hex_dark
        h_in = 2.45
        w_in = h_in * get_image_ratio(ref)  # type: ignore[arg-type]
        vis_x = max(0.0, SLIDE_W_IN - w_in + 0.55)
        vis_h = max(0.0, h_in - 1.42)
        default_rect = Rect(x=vis_x, y=0.0, w=SLIDE_W_IN - vis_x, h=vis_h, label="top_right_hex")
        exclusions["content"] = [default_rect]
        exclusions["dark"] = [default_rect]

    return BrandPack(
        name=str(raw.get("name", "inline_brand")),
        footer_text=str(raw.get("footer_text", "")),
        footer_banner_text=str(raw.get("footer_banner_text", raw.get("footer_text", ""))),
        cover_wedge_text=str(raw.get("cover_wedge_text", "")),
        base_dir=base_dir,
        master_pptx=master_pptx,
        logos_light=logos_light,
        logos_dark=logos_dark,
        hex_graphic_light=hex_light,
        hex_graphic_dark=hex_dark,
        logo_strip_end_x=float(end_x) if end_x is not None else None,
        layout_names=dict(
            raw.get(
                "layout_names",
                {
                    "cover": "Lecture Cover",
                    "content": "Lecture Content Open Banner",
                    "content_hex_top": "Lecture Content Hex-Top Banner",
                    "content_open": "Lecture Content Open Banner",
                    "content_hex_bl": "Lecture Content Hex-BL Footer",
                    "content_minimal": "Lecture Content Minimal Footer",
                    "content_hex_top_footer": "Lecture Content Hex-Top Footer",
                    "cobalt_split": "Lecture Cobalt Split",
                    "cobalt_statement": "Lecture Cobalt Statement",
                    "dark": "Lecture Navy Dark",
                    "navy_dark": "Lecture Navy Dark",
                    "navy_closing": "Lecture Navy Closing",
                },
            )
        ),
        exclusion_zones=exclusions,
    )
