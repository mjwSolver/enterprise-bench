"""
Diagram Engine V2 - Native Editable PowerPoint Connector Builder
================================================================
Emits 100% native PowerPoint `<p:cxnSp>` connectors (`straightConnector1` &
`bentConnector3`) instead of frozen custom freeforms:
  - Magnetic shape glue (`<a:stCxn>` / `<a:endCxn>`) using Office-verified
    shape-aware connection site indices (`rect`/`roundRect` vs `MSO_SHAPE.CAN`).
  - Exact `<a:avLst><a:gd name="adj1" .../>` bend handles so users can drag
    yellow elbow handles and move nodes while glued arrows stay attached.
"""

from __future__ import annotations

from typing import Any, Callable, List, Optional, Sequence, Tuple

from lxml import etree
from pptx.enum.shapes import MSO_CONNECTOR
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

from src.ppt_engine.diagram_v2.geometry import Box, Point
from src.ppt_engine.diagram_v2.models import FlowSpec

_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"


def _set_prst_adj(cxn: Any, prst: str, adj1: Optional[int] = None) -> None:
    """Configures `<a:prstGeom prst="...">` and `<a:avLst>` on a native `<p:cxnSp>`."""
    sp_pr = cxn._element.spPr
    prst_geom = sp_pr.find(f"{{{_A_NS}}}prstGeom")
    if prst_geom is None:
        prst_geom = etree.SubElement(sp_pr, f"{{{_A_NS}}}prstGeom")
    prst_geom.set("prst", prst)

    av_lst = prst_geom.find(f"{{{_A_NS}}}avLst")
    if av_lst is None:
        av_lst = etree.SubElement(prst_geom, f"{{{_A_NS}}}avLst")
    for ch in list(av_lst):
        av_lst.remove(ch)

    if adj1 is not None:
        gd = etree.SubElement(av_lst, f"{{{_A_NS}}}gd")
        gd.set("name", "adj1")
        gd.set("fmla", f"val {int(adj1)}")


def _attach_cxn_glue(cxn: Any, tag_name: str, target_shape: Any, idx: int) -> None:
    """Writes `<a:stCxn id="..." idx="..."/>` or `<a:endCxn .../>` directly into `<p:cNvCxnSpPr>`."""
    nv = cxn._element.find(f"{{{_P_NS}}}nvCxnSpPr")
    if nv is None:
        return
    c_nv_cxn = nv.find(f"{{{_P_NS}}}cNvCxnSpPr")
    if c_nv_cxn is None:
        c_nv_cxn = etree.SubElement(nv, f"{{{_P_NS}}}cNvCxnSpPr")

    for existing in list(c_nv_cxn):
        if etree.QName(existing).localname == tag_name:
            c_nv_cxn.remove(existing)

    el = OxmlElement(f"a:{tag_name}")
    el.set("id", str(target_shape.shape_id))
    el.set("idx", str(int(idx)))
    c_nv_cxn.append(el)


def _infer_port_idx(
    box: Box,
    pt: Point,
    *,
    is_cylinder: bool = False,
    tolerance_in: float = 0.16,
) -> Optional[int]:
    """
    Maps a point near a cardinal center of `box` to the exact ECMA-376 connection site index.
    Verified empirically in Office:
      - rect / roundRect: top=0, left=1, bottom=2, right=3
      - can (cylinder):   top=1, left=2, bottom=3, right=4
    """
    px, py = pt
    candidates: List[Tuple[str, float, float]] = [
        ("top", box.cx, box.y),
        ("left", box.x, box.cy),
        ("bottom", box.cx, box.y2),
        ("right", box.x2, box.cy),
    ]
    best_side, bx, by = min(candidates, key=lambda c: abs(px - c[1]) + abs(py - c[2]))
    if abs(px - bx) > tolerance_in or abs(py - by) > tolerance_in:
        return None

    if is_cylinder:
        return {"top": 1, "left": 2, "bottom": 3, "right": 4}[best_side]
    return {"top": 0, "left": 1, "bottom": 2, "right": 3}[best_side]


def _is_orthogonal(pts: Sequence[Point], tol: float = 0.03) -> bool:
    return all(
        abs(p1[0] - p2[0]) <= tol or abs(p1[1] - p2[1]) <= tol
        for p1, p2 in zip(pts, pts[1:])
    )


def _add_z_or_straight(
    slide: Any,
    pts: Sequence[Point],
    f: FlowSpec,
    *,
    name: str,
    with_arrow: bool,
    style_fn: Callable[[Any, FlowSpec, bool, str], None],
    src_glue: Optional[Tuple[Any, int]] = None,
    tgt_glue: Optional[Tuple[Any, int]] = None,
) -> Any:
    """Emits a single native `<p:cxnSp>` straight or horizontal-first bentConnector3."""
    x1, y1 = pts[0]
    x2, y2 = pts[-1]

    if len(pts) == 2 or abs(x2 - x1) < 1e-3 or abs(y2 - y1) < 1e-3:
        cxn = slide.shapes.add_connector(
            MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2)
        )
    elif len(pts) == 3:
        cxn = slide.shapes.add_connector(
            MSO_CONNECTOR.ELBOW, Inches(x1), Inches(y1), Inches(x2), Inches(y2)
        )
        horiz_first = abs(pts[0][1] - pts[1][1]) < 0.02
        _set_prst_adj(cxn, "bentConnector3", adj1=100000 if horiz_first else 0)
    else:
        cxn = slide.shapes.add_connector(
            MSO_CONNECTOR.ELBOW, Inches(x1), Inches(y1), Inches(x2), Inches(y2)
        )
        mx = pts[1][0]
        adj1 = int(round(100000.0 * (mx - x1) / (x2 - x1)))
        _set_prst_adj(cxn, "bentConnector3", adj1=adj1)

    if src_glue is not None:
        _attach_cxn_glue(cxn, "stCxn", src_glue[0], src_glue[1])
    if tgt_glue is not None:
        _attach_cxn_glue(cxn, "endCxn", tgt_glue[0], tgt_glue[1])

    style_fn(cxn, f, with_arrow, name)
    return cxn


def emit_native_connector_route(
    slide: Any,
    pts: Sequence[Point],
    f: FlowSpec,
    *,
    flow_id: str,
    style_fn: Callable[[Any, FlowSpec, bool, str], None],
    src_glue: Optional[Tuple[Any, int]] = None,
    tgt_glue: Optional[Tuple[Any, int]] = None,
) -> None:
    """
    Compiles an orthogonal or multi-point polyline route into 100% natively editable
    `<p:cxnSp>` connectors with magnetic shape glue and draggable bend handles.
    """
    if len(pts) < 2:
        return

    if len(pts) == 2 or (len(pts) == 3 and _is_orthogonal(pts)):
        _add_z_or_straight(
            slide,
            pts,
            f,
            name=f"flow:{flow_id}",
            with_arrow=True,
            style_fn=style_fn,
            src_glue=src_glue,
            tgt_glue=tgt_glue,
        )
        return

    if len(pts) == 4 and _is_orthogonal(pts):
        horiz_first = abs(pts[0][1] - pts[1][1]) < 0.02
        if horiz_first and abs(pts[-1][0] - pts[0][0]) >= 0.02 and abs(pts[-1][1] - pts[0][1]) >= 0.02:
            _add_z_or_straight(
                slide,
                pts,
                f,
                name=f"flow:{flow_id}",
                with_arrow=True,
                style_fn=style_fn,
                src_glue=src_glue,
                tgt_glue=tgt_glue,
            )
            return
        # Vertical-first Z-bend: straight vertical stub + L-elbow (zero rotation drift)
        _add_z_or_straight(
            slide,
            [pts[0], pts[1]],
            f,
            name=f"flow:{flow_id}:seg1",
            with_arrow=False,
            style_fn=style_fn,
            src_glue=src_glue,
            tgt_glue=None,
        )
        _add_z_or_straight(
            slide,
            [pts[1], pts[2], pts[3]],
            f,
            name=f"flow:{flow_id}",
            with_arrow=True,
            style_fn=style_fn,
            src_glue=None,
            tgt_glue=tgt_glue,
        )
        return

    if (
        len(pts) == 6
        and _is_orthogonal(pts)
        and abs(pts[0][1] - pts[1][1]) < 0.02
        and abs(pts[2][1] - pts[3][1]) < 0.02
    ):
        # Horizontal 6-point obstacle-bypass U-detour -> two positive-adj1 bentConnector3 elbows
        mid_pt: Point = ((pts[2][0] + pts[3][0]) / 2.0, pts[2][1])
        _add_z_or_straight(
            slide,
            [pts[0], pts[1], pts[2], mid_pt],
            f,
            name=f"flow:{flow_id}:seg1",
            with_arrow=False,
            style_fn=style_fn,
            src_glue=src_glue,
            tgt_glue=None,
        )
        _add_z_or_straight(
            slide,
            [mid_pt, pts[3], pts[4], pts[5]],
            f,
            name=f"flow:{flow_id}",
            with_arrow=True,
            style_fn=style_fn,
            src_glue=None,
            tgt_glue=tgt_glue,
        )
        return

    # General multi-segment fallback (handles >6 orthogonal points or diagonal polylines)
    for seg_i in range(len(pts) - 1):
        is_first = seg_i == 0
        is_last = seg_i == len(pts) - 2
        _add_z_or_straight(
            slide,
            [pts[seg_i], pts[seg_i + 1]],
            f,
            name=f"flow:{flow_id}" if is_last else f"flow:{flow_id}:seg{seg_i + 1}",
            with_arrow=is_last,
            style_fn=style_fn,
            src_glue=src_glue if is_first else None,
            tgt_glue=tgt_glue if is_last else None,
        )
