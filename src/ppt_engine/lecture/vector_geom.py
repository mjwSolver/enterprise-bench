"""Native DrawingML canvas-clipped vector geometry & monochrome icons for Lecture Bench.

[MJW/AGY] Zero raster bloat, zero off-canvas overflow:
- Clips every decorative hexagon cluster and angled trapezoid banner mathematically
  to `[0, SLIDE_W_IN] x [0, SLIDE_H_IN]` using Sutherland-Hodgman polygon clipping.
- Emits lightweight `<a:custGeom>` native DrawingML shapes onto either `SlideLayout`
  or `Slide` (~400 bytes of XML per polygon instead of hundreds of KB of raster PNGs).
- Provides micro Cobalt hex bullets and circular icon rings with pure-vector symbols
  (zero external `requests`/`resvg`/`cairosvg` dependencies for portable ZIPs).
"""

from __future__ import annotations

import math
from typing import Any, List, Optional, Sequence, Tuple

from lxml import etree
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.oxml.shapes.autoshape import CT_Shape
from pptx.util import Inches, Pt

from src.ppt_engine.theme_engine import strip_shape_shadows

from .models import SLIDE_H_IN, SLIDE_W_IN

Point = Tuple[float, float]

# Canonical Capstone / UC-ISB brand vector colors
NAVY_HEX = "183883"
COBALT_HEX = "1B4EC4"
PERIWINKLE_HEX = "6F8FE1"
WHITE_HEX = "FFFFFF"


def _hex_clean(color_hex: str) -> str:
    return color_hex.lstrip("#").upper()


def _rgb(color_hex: str) -> RGBColor:
    c = _hex_clean(color_hex)
    return RGBColor(int(c[0:2], 16), int(c[2:4], 16), int(c[4:6], 16))


# ---------------------------------------------------------------------------
# Sutherland-Hodgman 2D Polygon Clipping to Slide Canvas Bounds
# ---------------------------------------------------------------------------


def _clip_edge(
    poly: List[Point],
    inside_fn: Any,
    intersect_fn: Any,
) -> List[Point]:
    if not poly:
        return []
    out: List[Point] = []
    prev = poly[-1]
    prev_in = inside_fn(prev)
    for curr in poly:
        curr_in = inside_fn(curr)
        if curr_in:
            if not prev_in:
                out.append(intersect_fn(prev, curr))
            out.append(curr)
        elif prev_in:
            out.append(intersect_fn(prev, curr))
        prev = curr
        prev_in = curr_in
    return out


def clip_polygon_to_rect(
    points: Sequence[Point],
    x_min: float = 0.0,
    y_min: float = 0.0,
    x_max: float = SLIDE_W_IN,
    y_max: float = SLIDE_H_IN,
) -> List[Point]:
    """Clip a 2D polygon strictly to `[x_min, x_max] x [y_min, y_max]`."""
    poly = list(points)
    if len(poly) < 3:
        return []

    def _ix(p1: Point, p2: Point, x_val: float) -> Point:
        dx = p2[0] - p1[0]
        if abs(dx) < 1e-9:
            return (x_val, p1[1])
        t = (x_val - p1[0]) / dx
        return (x_val, p1[1] + t * (p2[1] - p1[1]))

    def _iy(p1: Point, p2: Point, y_val: float) -> Point:
        dy = p2[1] - p1[1]
        if abs(dy) < 1e-9:
            return (p1[0], y_val)
        t = (y_val - p1[1]) / dy
        return (p1[0] + t * (p2[0] - p1[0]), y_val)

    poly = _clip_edge(poly, lambda p: p[0] >= x_min, lambda a, b: _ix(a, b, x_min))
    poly = _clip_edge(poly, lambda p: p[0] <= x_max, lambda a, b: _ix(a, b, x_max))
    poly = _clip_edge(poly, lambda p: p[1] >= y_min, lambda a, b: _iy(a, b, y_min))
    poly = _clip_edge(poly, lambda p: p[1] <= y_max, lambda a, b: _iy(a, b, y_max))

    # Deduplicate near-identical consecutive vertices
    cleaned: List[Point] = []
    for pt in poly:
        if not cleaned or abs(pt[0] - cleaned[-1][0]) > 1e-4 or abs(pt[1] - cleaned[-1][1]) > 1e-4:
            cleaned.append(pt)
    if len(cleaned) >= 2 and abs(cleaned[0][0] - cleaned[-1][0]) <= 1e-4 and abs(cleaned[0][1] - cleaned[-1][1]) <= 1e-4:
        cleaned.pop()
    return cleaned if len(cleaned) >= 3 else []


def hexagon_points(cx: float, cy: float, radius: float, angle_deg: float = 0.0) -> List[Point]:
    """Generate 6 vertices of a regular hexagon centered at `(cx, cy)`.

    `angle_deg=0` yields a flat-top hexagon (matching the Capstone hex motif).
    """
    pts: List[Point] = []
    for k in range(6):
        rad = math.radians(angle_deg + 60.0 * k)
        pts.append((cx + radius * math.cos(rad), cy + radius * math.sin(rad)))
    return pts


# ---------------------------------------------------------------------------
# Low-Level Native DrawingML Custom Polygon & Layout Textbox Emitters
# ---------------------------------------------------------------------------


def add_clipped_polygon(
    container_shapes: Any,
    points: Sequence[Point],
    fill_hex: str,
    stroke_hex: Optional[str] = None,
    stroke_pt: float = 0.0,
    name: str = "vector_poly",
    clip_to_canvas: bool = True,
) -> Optional[Any]:
    """Emit a native DrawingML `<a:custGeom>` polygon onto `SlideShapes` or `LayoutShapes`.

    When `clip_to_canvas=True`, only the on-screen intersection with `[0, SLIDE_W_IN] x [0, SLIDE_H_IN]`
    is written to XML, keeping bounding boxes strictly on-canvas and file sizes minimal.
    """
    poly = clip_polygon_to_rect(points) if clip_to_canvas else list(points)
    if len(poly) < 3:
        return None

    min_x = min(p[0] for p in poly)
    min_y = min(p[1] for p in poly)
    max_x = max(p[0] for p in poly)
    max_y = max(p[1] for p in poly)
    w_in = max_x - min_x
    h_in = max_y - min_y
    if w_in < 0.01 or h_in < 0.01:
        return None

    x_emu = int(round(Inches(min_x)))
    y_emu = int(round(Inches(min_y)))
    w_emu = max(1, int(round(Inches(w_in))))
    h_emu = max(1, int(round(Inches(h_in))))

    # Local coordinate space (100000 units per dimension for sub-pixel precision)
    coord_w = 100000
    coord_h = 100000

    shape_id = container_shapes._next_shape_id
    sp = etree.Element(qn("p:sp"))

    nvSpPr = etree.SubElement(sp, qn("p:nvSpPr"))
    cNvPr = etree.SubElement(nvSpPr, qn("p:cNvPr"), id=str(shape_id), name=name)
    _ = cNvPr
    etree.SubElement(nvSpPr, qn("p:cNvSpPr"))
    etree.SubElement(nvSpPr, qn("p:nvPr"))

    spPr = etree.SubElement(sp, qn("p:spPr"))
    xfrm = etree.SubElement(spPr, qn("a:xfrm"))
    etree.SubElement(xfrm, qn("a:off"), x=str(x_emu), y=str(y_emu))
    etree.SubElement(xfrm, qn("a:ext"), cx=str(w_emu), cy=str(h_emu))

    custGeom = etree.SubElement(spPr, qn("a:custGeom"))
    etree.SubElement(custGeom, qn("a:avLst"))
    etree.SubElement(custGeom, qn("a:gdLst"))
    etree.SubElement(custGeom, qn("a:ahLst"))
    etree.SubElement(custGeom, qn("a:cxnLst"))
    etree.SubElement(custGeom, qn("a:rect"), l="0", t="0", r=str(coord_w), b=str(coord_h))
    pathLst = etree.SubElement(custGeom, qn("a:pathLst"))
    path_el = etree.SubElement(pathLst, qn("a:path"), w=str(coord_w), h=str(coord_h))

    for idx, (px, py) in enumerate(poly):
        lx = int(round((px - min_x) / w_in * coord_w))
        ly = int(round((py - min_y) / h_in * coord_h))
        cmd = etree.SubElement(path_el, qn("a:moveTo") if idx == 0 else qn("a:lnTo"))
        etree.SubElement(cmd, qn("a:pt"), x=str(lx), y=str(ly))
    etree.SubElement(path_el, qn("a:close"))

    if fill_hex:
        solidFill = etree.SubElement(spPr, qn("a:solidFill"))
        etree.SubElement(solidFill, qn("a:srgbClr"), val=_hex_clean(fill_hex))
    else:
        etree.SubElement(spPr, qn("a:noFill"))

    if stroke_hex and stroke_pt > 0:
        ln = etree.SubElement(spPr, qn("a:ln"), w=str(int(round(Pt(stroke_pt)))))
        lnFill = etree.SubElement(ln, qn("a:solidFill"))
        etree.SubElement(lnFill, qn("a:srgbClr"), val=_hex_clean(stroke_hex))
    else:
        ln = etree.SubElement(spPr, qn("a:ln"))
        etree.SubElement(ln, qn("a:noFill"))

    # Explicitly zero shadows
    etree.SubElement(spPr, qn("a:effectLst"))

    typed_sp = parse_xml(etree.tostring(sp))
    container_shapes._spTree.append(typed_sp)
    return container_shapes._shape_factory(typed_sp)


def add_layout_textbox(
    container_shapes: Any,
    x_in: float,
    y_in: float,
    w_in: float,
    h_in: float,
    text: str,
    font_name: str = "Aptos",
    font_size_pt: float = 12.0,
    color_hex: str = WHITE_HEX,
    bold: bool = True,
    align: PP_ALIGN = PP_ALIGN.CENTER,
    name: str = "master_label",
) -> Any:
    """Add a clean, borderless textbox to either `LayoutShapes` or `SlideShapes`."""
    if hasattr(container_shapes, "add_textbox"):
        tb = container_shapes.add_textbox(Inches(x_in), Inches(y_in), Inches(w_in), Inches(h_in))
        tb.name = name
    else:
        shape_id = container_shapes._next_shape_id
        sp = CT_Shape.new_textbox_sp(
            shape_id,
            name,
            int(Inches(x_in)),
            int(Inches(y_in)),
            int(Inches(w_in)),
            int(Inches(h_in)),
        )
        container_shapes._spTree.append(sp)
        tb = container_shapes._shape_factory(sp)

    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.04)
    tf.margin_right = Inches(0.04)
    tf.margin_top = Inches(0.01)
    tf.margin_bottom = Inches(0.01)
    p = tf.paragraphs[0]
    p.alignment = align
    r = p.add_run()
    r.text = text
    r.font.name = font_name
    r.font.size = Pt(max(12.0, font_size_pt))
    r.font.bold = bold
    r.font.color.rgb = _rgb(color_hex)
    strip_shape_shadows(tb)
    return tb


# ---------------------------------------------------------------------------
# Capstone-Faithful Clipped Geometric Compositions (13.333" x 7.5" Canvas)
# ---------------------------------------------------------------------------


def draw_top_right_hex_cluster(
    shapes: Any,
    primary_hex: str = NAVY_HEX,
    cobalt_hex: str = COBALT_HEX,
    periwinkle_hex: str = PERIWINKLE_HEX,
) -> None:
    """Draw the signature top-right 3-tone hex cluster (`S02`, `S03`, `S07`, `S15`), clipped to canvas."""
    # Back-to-front layering matching Capstone S02/S03/S07 — tucked cleanly above y <= 1.78":
    add_clipped_polygon(shapes, hexagon_points(10.05, 0.82, 1.08), periwinkle_hex, name="master_hex_tr_peri")
    add_clipped_polygon(shapes, hexagon_points(11.42, -0.30, 1.52), cobalt_hex, name="master_hex_tr_cobalt")
    add_clipped_polygon(shapes, hexagon_points(13.25, -0.32, 1.48), primary_hex, name="master_hex_tr_navy")


def draw_bottom_left_hex_cluster(
    shapes: Any,
    dark: bool = False,
    primary_hex: str = NAVY_HEX,
    cobalt_hex: str = COBALT_HEX,
    x_offset: float = 0.0,
    y_offset: float = 0.0,
    scale: float = 1.0,
    name_prefix: str = "master_hex_bl",
) -> None:
    """Draw the signature bottom-left 2/3-tone hex cluster (`S04`, `S14`, `S18`, and dark `S19`)."""
    s = max(0.3, float(scale))
    if dark:
        # S19 on Deep Navy: white top triangle/hex + white left hex + vibrant Cobalt right hex
        add_clipped_polygon(shapes, hexagon_points(1.48 + x_offset, 5.05 + y_offset, 1.05 * s), WHITE_HEX, name=f"{name_prefix}_white_top")
        add_clipped_polygon(shapes, hexagon_points(0.32 + x_offset, 6.72 + y_offset, 1.25 * s), WHITE_HEX, name=f"{name_prefix}_white_left")
        add_clipped_polygon(shapes, hexagon_points(2.38 + x_offset, 6.82 + y_offset, 1.25 * s), cobalt_hex, name=f"{name_prefix}_cobalt")
    else:
        # S04 / S14 / S18 on White: Navy left hex + Cobalt right hex
        add_clipped_polygon(shapes, hexagon_points(0.35 + x_offset, 6.88 + y_offset, 1.25 * s), primary_hex, name=f"{name_prefix}_navy")
        add_clipped_polygon(shapes, hexagon_points(2.35 + x_offset, 6.95 + y_offset, 1.25 * s), cobalt_hex, name=f"{name_prefix}_cobalt")


def draw_cover_right_hex_cluster(
    shapes: Any,
    dark: bool = False,
    primary_hex: str = NAVY_HEX,
    cobalt_hex: str = COBALT_HEX,
    periwinkle_hex: str = PERIWINKLE_HEX,
) -> None:
    """Draw the bold right-edge multi-hex cascade (`S01` light cover & `S20` dark Navy closing)."""
    if dark:
        # S20 Navy Closing: crisp white, Cobalt, and Periwinkle right-edge cascade
        add_clipped_polygon(shapes, hexagon_points(12.25, 0.72, 1.12), WHITE_HEX, name="master_hex_r_w1")
        add_clipped_polygon(shapes, hexagon_points(10.35, 4.18, 1.08), periwinkle_hex, name="master_hex_r_p1")
        add_clipped_polygon(shapes, hexagon_points(11.35, 4.95, 1.05), WHITE_HEX, name="master_hex_r_w2")
        add_clipped_polygon(shapes, hexagon_points(11.82, 2.75, 1.48), cobalt_hex, name="master_hex_r_c1")
        add_clipped_polygon(shapes, hexagon_points(13.42, 2.75, 1.40), WHITE_HEX, name="master_hex_r_w3")
        add_clipped_polygon(shapes, hexagon_points(9.45, 7.15, 1.05), periwinkle_hex, name="master_hex_r_p2")
        add_clipped_polygon(shapes, hexagon_points(10.95, 6.55, 1.48), cobalt_hex, name="master_hex_r_c2")
        add_clipped_polygon(shapes, hexagon_points(12.95, 6.55, 1.48), WHITE_HEX, name="master_hex_r_w4")
    else:
        # S01 Light Cover: layered Navy, Cobalt, Periwinkle right-edge cascade
        add_clipped_polygon(shapes, hexagon_points(10.75, 3.65, 1.15), periwinkle_hex, name="master_hex_r_p1")
        add_clipped_polygon(shapes, hexagon_points(12.25, 2.35, 1.55), cobalt_hex, name="master_hex_r_c1")
        add_clipped_polygon(shapes, hexagon_points(13.85, 2.35, 1.45), primary_hex, name="master_hex_r_n1")
        add_clipped_polygon(shapes, hexagon_points(9.65, 7.45, 1.15), periwinkle_hex, name="master_hex_r_p2")
        add_clipped_polygon(shapes, hexagon_points(11.15, 6.22, 1.52), cobalt_hex, name="master_hex_r_c2")
        add_clipped_polygon(shapes, hexagon_points(13.18, 6.22, 1.52), primary_hex, name="master_hex_r_n2")


def draw_bottom_trapezoid_banner(
    shapes: Any,
    text: str,
    font_name: str = "Aptos",
    fill_hex: str = COBALT_HEX,
) -> None:
    """Draw the centered bottom Cobalt trapezoid banner (`S02`, `S03`, `S07`, `S08`, `S12`, `S13`, `S21`)."""
    # Exact scaled proportions from Capstone S02: bottom span 0.50" -> 12.833", top inset 0.34", y: 6.96" -> 7.50"
    pts: List[Point] = [
        (0.84, 6.96),
        (12.493, 6.96),
        (12.833, 7.50),
        (0.50, 7.50),
    ]
    add_clipped_polygon(shapes, pts, fill_hex, name="master_trapezoid_banner")
    if text:
        add_layout_textbox(
            shapes,
            x_in=1.40,
            y_in=7.01,
            w_in=10.533,
            h_in=0.44,
            text=text,
            font_name=font_name,
            font_size_pt=12.5,
            color_hex=WHITE_HEX,
            bold=True,
            align=PP_ALIGN.CENTER,
            name="master_trapezoid_text",
        )


def draw_cover_left_wedge(
    shapes: Any,
    text: str,
    font_name: str = "Aptos",
    fill_hex: str = COBALT_HEX,
) -> None:
    """Draw the cover bottom-left angled Cobalt trapezoid (`S01`: `ELEARN.UC.AC.ID`)."""
    pts: List[Point] = [
        (0.0, 6.36),
        (3.92, 6.36),
        (4.62, 7.50),
        (0.0, 7.50),
    ]
    add_clipped_polygon(shapes, pts, fill_hex, name="master_cover_wedge")
    if text:
        add_layout_textbox(
            shapes,
            x_in=0.68,
            y_in=6.62,
            w_in=3.15,
            h_in=0.58,
            text=text,
            font_name=font_name,
            font_size_pt=16.0,
            color_hex=WHITE_HEX,
            bold=True,
            align=PP_ALIGN.LEFT,
            name="master_cover_wedge_text",
        )


def draw_split_bottom_bar(
    shapes: Any,
    text: str,
    font_name: str = "Aptos",
    cobalt_hex: str = COBALT_HEX,
    navy_hex: str = NAVY_HEX,
) -> None:
    """Draw the `S05` Cobalt split-slide bottom white strip + angled left Cobalt wedge."""
    # Bottom white bar (y = 6.96 -> 7.50)
    white_pts: List[Point] = [
        (0.0, 6.96),
        (SLIDE_W_IN, 6.96),
        (SLIDE_W_IN, SLIDE_H_IN),
        (0.0, SLIDE_H_IN),
    ]
    add_clipped_polygon(shapes, white_pts, WHITE_HEX, name="master_split_white_bar")
    # Left angled Cobalt wedge
    wedge_pts: List[Point] = [
        (0.0, 6.96),
        (2.88, 6.96),
        (2.54, SLIDE_H_IN),
        (0.0, SLIDE_H_IN),
    ]
    add_clipped_polygon(shapes, wedge_pts, cobalt_hex, name="master_split_left_wedge")
    if text:
        add_layout_textbox(
            shapes,
            x_in=6.60,
            y_in=7.01,
            w_in=6.30,
            h_in=0.44,
            text=text,
            font_name=font_name,
            font_size_pt=12.5,
            color_hex=navy_hex,
            bold=True,
            align=PP_ALIGN.RIGHT,
            name="master_split_footer_text",
        )


def draw_right_footer_text(
    shapes: Any,
    text: str,
    font_name: str = "Aptos",
    color_hex: str = NAVY_HEX,
) -> None:
    """Draw the right-aligned bold footer text (`S04`, `S06`, `S14`–`S19`)."""
    if not text:
        return
    add_layout_textbox(
        shapes,
        x_in=6.60,
        y_in=7.01,
        w_in=6.30,
        h_in=0.44,
        text=text,
        font_name=font_name,
        font_size_pt=12.5,
        color_hex=color_hex,
        bold=True,
        align=PP_ALIGN.RIGHT,
        name="master_right_footer_text",
    )


# ---------------------------------------------------------------------------
# Slide Content Editorial Micro-Elements (Zero Consulting Boxes!)
# ---------------------------------------------------------------------------


def draw_micro_hex_bullet(
    slide: Any,
    x_in: float,
    y_in: float,
    size_in: float = 0.24,
    fill_hex: str = COBALT_HEX,
    name: str = "hex_bullet",
) -> Optional[Any]:
    """Draw a crisp Cobalt micro-hexagon bullet (`S08`, `S18`)."""
    r = size_in / 2.0
    return add_clipped_polygon(
        slide.shapes,
        hexagon_points(x_in + r, y_in + r, r, angle_deg=0.0),
        fill_hex=fill_hex,
        name=name,
        clip_to_canvas=False,
    )


def draw_periwinkle_rule(
    slide: Any,
    x_in: float,
    y_in: float,
    w_in: float,
    h_in: float,
    color_hex: str = PERIWINKLE_HEX,
    name: str = "editorial_rule",
) -> Any:
    """Draw a thin vertical or horizontal periwinkle editorial divider (`S07`, `S14`, `S15`)."""
    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x_in), Inches(y_in), Inches(w_in), Inches(h_in))
    sh.name = name
    sh.fill.solid()
    sh.fill.fore_color.rgb = _rgb(color_hex)
    sh.line.fill.background()
    strip_shape_shadows(sh)
    return sh


# Pure-vector monochrome classroom glyphs (normalized in 0..100 box, zero external deps!)
_VECTOR_ICON_POLYS: dict[str, List[List[Point]]] = {
    "check": [
        [(18, 54), (38, 74), (84, 28), (76, 20), (38, 58), (26, 46)],
    ],
    "chart": [
        [(16, 55), (32, 55), (32, 82), (16, 82)],
        [(42, 34), (58, 34), (58, 82), (42, 82)],
        [(68, 18), (84, 18), (84, 82), (68, 82)],
    ],
    "trend": [
        [(14, 72), (40, 46), (56, 62), (82, 32), (86, 38), (56, 72), (40, 56), (20, 78)],
        [(66, 24), (88, 24), (88, 46), (80, 46), (80, 32), (66, 32)],
    ],
    "code": [
        [(36, 26), (14, 50), (36, 74), (42, 68), (26, 50), (42, 32)],
        [(64, 26), (86, 50), (64, 74), (58, 68), (74, 50), (58, 32)],
    ],
    "layers": [
        [(50, 18), (86, 36), (50, 54), (14, 36)],
        [(14, 52), (50, 70), (86, 52), (86, 60), (50, 78), (14, 60)],
    ],
    "alert": [
        [(50, 16), (86, 80), (14, 80)],
    ],
    "target": [
        [(50, 14), (86, 50), (50, 86), (14, 50)],
    ],
    "shield": [
        [(50, 14), (82, 26), (78, 58), (50, 86), (22, 58), (18, 26)],
    ],
    "spark": [
        [(50, 12), (60, 40), (88, 50), (60, 60), (50, 88), (40, 60), (12, 50), (40, 40)],
    ],
    "database": [
        [(20, 22), (80, 22), (80, 36), (20, 36)],
        [(20, 44), (80, 44), (80, 58), (20, 58)],
        [(20, 66), (80, 66), (80, 80), (20, 80)],
    ],
    "play": [
        [(28, 20), (80, 50), (28, 80)],
    ],
    "bolt": [
        [(56, 12), (24, 54), (48, 54), (42, 88), (76, 44), (52, 44)],
    ],
    # Capstone S21 Resource Page pure-vector monochrome pack (18 additional -> 30 total)
    "laptop": [
        [(18, 22), (82, 22), (82, 64), (18, 64)],
        [(10, 70), (90, 70), (86, 80), (14, 80)],
    ],
    "mail": [
        [(14, 24), (86, 24), (50, 54)],
        [(14, 32), (50, 62), (86, 32), (86, 76), (14, 76)],
    ],
    "chat": [
        [(14, 20), (86, 20), (86, 68), (44, 68), (24, 86), (24, 68), (14, 68)],
    ],
    "user": [
        [(50, 16), (62, 24), (62, 38), (50, 46), (38, 38), (38, 24)],
        [(20, 82), (26, 58), (42, 52), (58, 52), (74, 58), (80, 82)],
    ],
    "users": [
        [(36, 20), (46, 26), (46, 38), (36, 44), (26, 38), (26, 26)],
        [(14, 78), (20, 56), (36, 50), (52, 56), (58, 78)],
        [(66, 24), (74, 30), (74, 40), (66, 46), (58, 40), (58, 30)],
        [(56, 78), (62, 58), (74, 54), (86, 60), (90, 78)],
    ],
    "lock": [
        [(34, 44), (34, 26), (44, 16), (56, 16), (66, 26), (66, 44), (58, 44), (58, 30), (52, 24), (48, 24), (42, 30), (42, 44)],
        [(22, 44), (78, 44), (78, 84), (22, 84)],
    ],
    "flag": [
        [(22, 16), (30, 16), (30, 84), (22, 84)],
        [(30, 18), (82, 28), (30, 52)],
    ],
    "calendar": [
        [(16, 24), (84, 24), (84, 38), (16, 38)],
        [(16, 44), (84, 44), (84, 82), (16, 82)],
        [(28, 14), (36, 14), (36, 28), (28, 28)],
        [(64, 14), (72, 14), (72, 28), (64, 28)],
    ],
    "globe": [
        [(50, 14), (76, 24), (86, 50), (76, 76), (50, 86), (24, 76), (14, 50), (24, 24)],
    ],
    "cloud": [
        [(24, 74), (14, 62), (20, 46), (34, 42), (44, 26), (62, 26), (72, 40), (84, 46), (86, 62), (76, 74)],
    ],
    "upload": [
        [(50, 16), (74, 42), (58, 42), (58, 68), (42, 68), (42, 42), (26, 42)],
        [(16, 74), (84, 74), (84, 84), (16, 84)],
    ],
    "search": [
        [(42, 16), (62, 24), (68, 42), (60, 60), (42, 68), (24, 60), (16, 42), (24, 24)],
        [(58, 54), (86, 82), (78, 88), (52, 62)],
    ],
    "transfer": [
        [(34, 16), (52, 38), (40, 38), (40, 66), (28, 66), (28, 38), (16, 38)],
        [(66, 84), (48, 62), (60, 62), (60, 34), (72, 34), (72, 62), (84, 62)],
    ],
    "clock": [
        [(50, 14), (76, 24), (86, 50), (76, 76), (50, 86), (24, 76), (14, 50), (24, 24)],
    ],
    "eye": [
        [(12, 50), (32, 28), (68, 28), (88, 50), (68, 72), (32, 72)],
    ],
    "heart": [
        [(50, 84), (16, 50), (16, 30), (32, 18), (50, 32), (68, 18), (84, 30), (84, 50)],
    ],
    "pin": [
        [(50, 14), (74, 26), (78, 48), (50, 86), (22, 48), (26, 26)],
    ],
    "gear": [
        [(42, 12), (58, 12), (62, 24), (74, 20), (84, 32), (76, 42), (88, 48), (88, 58), (76, 62), (80, 74), (68, 84), (58, 76), (52, 88), (42, 88), (38, 76), (26, 80), (16, 68), (24, 58), (12, 52), (12, 42), (24, 38), (20, 26), (32, 16), (42, 24)],
    ],
}

AVAILABLE_ICONS: tuple[str, ...] = tuple(sorted(_VECTOR_ICON_POLYS.keys()))


def draw_icon_ring(
    slide: Any,
    x_in: float,
    y_in: float,
    diameter_in: float = 0.64,
    stroke_hex: str = NAVY_HEX,
    icon_name: Optional[str] = None,
    label: Optional[str] = None,
    font_name: str = "Aptos",
    name: str = "icon_ring",
) -> Any:
    """Draw a thin circular outline ring (`S16`, `S17`) with an optional vector icon or index."""
    ring = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x_in), Inches(y_in), Inches(diameter_in), Inches(diameter_in))
    ring.name = name
    ring.fill.background()
    ring.line.color.rgb = _rgb(stroke_hex)
    ring.line.width = Pt(1.25)
    strip_shape_shadows(ring)

    key = (icon_name or "").strip().lower()
    if key in _VECTOR_ICON_POLYS:
        pad = diameter_in * 0.22
        inner = diameter_in - 2 * pad
        for idx, raw_poly in enumerate(_VECTOR_ICON_POLYS[key]):
            scaled = [(x_in + pad + px / 100.0 * inner, y_in + pad + py / 100.0 * inner) for px, py in raw_poly]
            add_clipped_polygon(
                slide.shapes,
                scaled,
                fill_hex=stroke_hex,
                name=f"{name}_glyph_{idx}",
                clip_to_canvas=False,
            )
    elif label:
        add_layout_textbox(
            slide.shapes,
            x_in=x_in,
            y_in=y_in,
            w_in=diameter_in,
            h_in=diameter_in,
            text=str(label),
            font_name=font_name,
            font_size_pt=max(12.0, min(16.0, diameter_in * 24.0)),
            color_hex=stroke_hex,
            bold=True,
            align=PP_ALIGN.CENTER,
            name=f"{name}_label",
        )
    return ring
