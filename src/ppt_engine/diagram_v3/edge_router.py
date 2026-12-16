"""
Diagram Engine V3 (Sandbox) - ELK-Inspired Orthogonal Edge Router
=================================================================
Pure-Python orthogonal edge routing pass inspired by Eclipse Layout Kernel (ELK):
  - `merge_edges`: Fuses fan-in and fan-out groups into shared orthogonal trunk buses.
  - `avoid_obstacles`: Detects intermediate nodes obstructing a corridor and computes
    shortest collision-free orthogonal detours with configurable clearance halos.
  - `edge_edge_spacing`: Separates overlapping unmerged parallel corridors into distinct lanes.
  - `port_spread`: Distributes unmerged multi-edge attachment points cleanly along node edges.

Populates `FlowSpec.points` so PPTX, SVG, PNG, and Draw.io all inherit identical
clean geometry automatically.
"""

from __future__ import annotations

from collections import defaultdict
from dataclasses import dataclass
from typing import Dict, List, Optional, Sequence, Set, Tuple

from src.ppt_engine.diagram_v2.geometry import Box, GeometryNormalizer
from src.ppt_engine.diagram_v2.models import DiagramSpec, FlowSpec
from src.ppt_engine.diagram_v3.models import RoutingConfig

Point2D = Tuple[float, float]


@dataclass
class RoutingMetrics:
    """Empirical telemetry emitted by the V3 edge router."""

    algorithm: str = "elk_orthogonal"
    total_flows: int = 0
    flows_routed: int = 0
    merged_groups: int = 0
    merged_edges: int = 0
    obstacles_bypassed: int = 0
    lanes_separated: int = 0


def _simplify_orthogonal(pts: Sequence[Point2D], eps: float = 1e-3) -> List[Point2D]:
    """Removes duplicate consecutive points and redundant collinear midpoints."""
    dedup: List[Point2D] = []
    for px, py in pts:
        rp = (round(px, 4), round(py, 4))
        if not dedup or (abs(rp[0] - dedup[-1][0]) > eps or abs(rp[1] - dedup[-1][1]) > eps):
            dedup.append(rp)
    if len(dedup) <= 2:
        return dedup

    out: List[Point2D] = [dedup[0]]
    for i in range(1, len(dedup) - 1):
        p0 = out[-1]
        p1 = dedup[i]
        p2 = dedup[i + 1]
        same_x = abs(p0[0] - p1[0]) <= eps and abs(p1[0] - p2[0]) <= eps
        same_y = abs(p0[1] - p1[1]) <= eps and abs(p1[1] - p2[1]) <= eps
        if not (same_x or same_y):
            out.append(p1)
    out.append(dedup[-1])
    return out


def _path_length(pts: Sequence[Point2D]) -> float:
    return sum(
        abs(pts[i + 1][0] - pts[i][0]) + abs(pts[i + 1][1] - pts[i][1])
        for i in range(len(pts) - 1)
    )


def _segment_hits_box(p1: Point2D, p2: Point2D, box: Box, clearance: float) -> bool:
    """Tests whether an axis-aligned (or general) segment intersects an inflated Box."""
    bx1 = box.x - clearance
    by1 = box.y - clearance
    bx2 = box.x2 + clearance
    by2 = box.y2 + clearance

    sx1, sy1 = p1
    sx2, sy2 = p2
    if abs(sx1 - sx2) < 1e-4:
        # Vertical segment
        lo_y, hi_y = (sy1, sy2) if sy1 <= sy2 else (sy2, sy1)
        return (bx1 < sx1 < bx2) and (hi_y > by1 and lo_y < by2)
    if abs(sy1 - sy2) < 1e-4:
        # Horizontal segment
        lo_x, hi_x = (sx1, sx2) if sx1 <= sx2 else (sx2, sx1)
        return (by1 < sy1 < by2) and (hi_x > bx1 and lo_x < bx2)

    # Bounding-box fallback for diagonal segments
    return not (
        max(sx1, sx2) <= bx1
        or min(sx1, sx2) >= bx2
        or max(sy1, sy2) <= by1
        or min(sy1, sy2) >= by2
    )


def _blocking_obstacles(
    pts: Sequence[Point2D],
    obstacles: Sequence[Box],
    clearance: float,
) -> List[Box]:
    hits: List[Box] = []
    for box in obstacles:
        for i in range(len(pts) - 1):
            if _segment_hits_box(pts[i], pts[i + 1], box, clearance):
                hits.append(box)
                break
    return hits


def _dominant_direction(src: Box, tgt: Box) -> str:
    """Determines primary orthogonal cardinal flow direction between two boxes."""
    gap_lr = tgt.x - src.x2
    gap_rl = src.x - tgt.x2
    gap_tb = tgt.y - src.y2
    gap_bt = src.y - tgt.y2

    if gap_lr >= 0.12 and gap_lr >= max(gap_tb, gap_bt) - 0.15:
        return "LR"
    if gap_rl >= 0.12 and gap_rl >= max(gap_tb, gap_bt) - 0.15:
        return "RL"
    if gap_tb >= 0.12:
        return "TB"
    if gap_bt >= 0.12:
        return "BT"

    dx = tgt.cx - src.cx
    dy = tgt.cy - src.cy
    if abs(dx) >= abs(dy):
        return "LR" if dx >= 0 else "RL"
    return "TB" if dy >= 0 else "BT"


def _port_point(box: Box, side: str, offset_frac: float = 0.5) -> Point2D:
    """Returns a port coordinate along a box edge (offset_frac in [0.18, 0.82])."""
    f = max(0.18, min(0.82, offset_frac))
    if side == "right":
        return (box.x2, box.y + box.h * f)
    if side == "left":
        return (box.x, box.y + box.h * f)
    if side == "bottom":
        return (box.x + box.w * f, box.y2)
    return (box.x + box.w * f, box.y)


def _find_clear_vertical_x(
    desired_x: float,
    y1: float,
    y2: float,
    obstacles: Sequence[Box],
    clearance: float,
    occupied_v: Sequence[Tuple[float, float, float]],
    spacing: float,
    bounds_x: Tuple[float, float],
) -> Tuple[float, bool]:
    """Finds the nearest obstacle-free, lane-separated X coordinate for a vertical segment."""
    lo_y, hi_y = (y1, y2) if y1 <= y2 else (y2, y1)
    min_x, max_x = bounds_x

    def _is_clear(cand_x: float) -> Tuple[bool, bool]:
        if cand_x < min_x or cand_x > max_x:
            return False, False
        for obs in obstacles:
            if _segment_hits_box((cand_x, lo_y), (cand_x, hi_y), obs, clearance):
                return False, False
        lane_conflict = False
        for ox, oy1, oy2 in occupied_v:
            if abs(cand_x - ox) < spacing - 1e-4 and (hi_y > oy1 - 0.05 and lo_y < oy2 + 0.05):
                lane_conflict = True
                break
        return True, lane_conflict

    ok, lane_hit = _is_clear(desired_x)
    if ok and not lane_hit:
        return desired_x, False

    # Search alternating offsets around desired_x
    for step in range(1, 16):
        delta = step * max(0.08, spacing)
        for sign in (1.0, -1.0):
            cand = desired_x + sign * delta
            c_ok, c_lane = _is_clear(cand)
            if c_ok and not c_lane:
                return cand, True

    return desired_x, False


def _find_clear_horizontal_y(
    desired_y: float,
    x1: float,
    x2: float,
    obstacles: Sequence[Box],
    clearance: float,
    occupied_h: Sequence[Tuple[float, float, float]],
    spacing: float,
    bounds_y: Tuple[float, float],
) -> Tuple[float, bool]:
    """Finds the nearest obstacle-free, lane-separated Y coordinate for a horizontal segment."""
    lo_x, hi_x = (x1, x2) if x1 <= x2 else (x2, x1)
    min_y, max_y = bounds_y

    def _is_clear(cand_y: float) -> Tuple[bool, bool]:
        if cand_y < min_y or cand_y > max_y:
            return False, False
        for obs in obstacles:
            if _segment_hits_box((lo_x, cand_y), (hi_x, cand_y), obs, clearance):
                return False, False
        lane_conflict = False
        for oy, ox1, ox2 in occupied_h:
            if abs(cand_y - oy) < spacing - 1e-4 and (hi_x > ox1 - 0.05 and lo_x < ox2 + 0.05):
                lane_conflict = True
                break
        return True, lane_conflict

    ok, lane_hit = _is_clear(desired_y)
    if ok and not lane_hit:
        return desired_y, False

    for step in range(1, 16):
        delta = step * max(0.08, spacing)
        for sign in (-1.0, 1.0):
            cand = desired_y + sign * delta
            c_ok, c_lane = _is_clear(cand)
            if c_ok and not c_lane:
                return cand, True

    return desired_y, False


def _route_single_orthogonal(
    p_src: Point2D,
    p_tgt: Point2D,
    direction: str,
    obstacles: Sequence[Box],
    cfg: RoutingConfig,
    occupied_v: List[Tuple[float, float, float]],
    occupied_h: List[Tuple[float, float, float]],
    canvas_w: float,
    canvas_h: float,
) -> Tuple[List[Point2D], bool, bool]:
    """
    Computes an obstacle-free, lane-separated orthogonal path between p_src and p_tgt.
    Returns (points, bypassed_obstacle, separated_lane).
    """
    sx, sy = p_src
    tx, ty = p_tgt
    clr = cfg.node_clearance
    sp = cfg.edge_edge_spacing
    bounds_x = (0.25, canvas_w - 0.25)
    bounds_y = (1.12, canvas_h - 0.22)

    bypassed = False
    separated = False

    if direction in ("LR", "RL"):
        if abs(sy - ty) < 0.03:
            base_pts = [(sx, sy), (tx, ty)]
        else:
            mid_x = (sx + tx) / 2.0
            mid_x, lane_sep = _find_clear_vertical_x(
                mid_x, sy, ty, obstacles, clr, occupied_v, sp, bounds_x
            )
            separated = separated or lane_sep
            base_pts = _simplify_orthogonal([(sx, sy), (mid_x, sy), (mid_x, ty), (tx, ty)])

        hits = _blocking_obstacles(base_pts, obstacles, clr * 0.85) if cfg.avoid_obstacles else []
        if not hits:
            # Record vertical segment occupancy
            for i in range(len(base_pts) - 1):
                if abs(base_pts[i][0] - base_pts[i + 1][0]) < 1e-3:
                    occupied_v.append(
                        (
                            base_pts[i][0],
                            min(base_pts[i][1], base_pts[i + 1][1]),
                            max(base_pts[i][1], base_pts[i + 1][1]),
                        )
                    )
            return base_pts, False, separated

        # Obstacle encountered along horizontal span -> compute Top & Bottom orthogonal detours
        bypassed = True
        stub = min(0.28, max(0.14, abs(tx - sx) * 0.12))
        s_out_x = sx + stub if direction == "LR" else sx - stub
        t_in_x = tx - stub if direction == "LR" else tx + stub

        top_raw = min(b.y for b in hits) - clr - 0.06
        bot_raw = max(b.y2 for b in hits) + clr + 0.06

        candidates: List[List[Point2D]] = []
        for raw_y in (top_raw, bot_raw):
            det_y, lane_sep_h = _find_clear_horizontal_y(
                raw_y, s_out_x, t_in_x, obstacles, clr * 0.85, occupied_h, sp, bounds_y
            )
            cand = _simplify_orthogonal(
                [(sx, sy), (s_out_x, sy), (s_out_x, det_y), (t_in_x, det_y), (t_in_x, ty), (tx, ty)]
            )
            if not _blocking_obstacles(cand, obstacles, clr * 0.65):
                candidates.append(cand)
                if lane_sep_h:
                    separated = True

        if candidates:
            best = min(candidates, key=_path_length)
            for i in range(len(best) - 1):
                if abs(best[i][1] - best[i + 1][1]) < 1e-3 and abs(best[i][0] - best[i + 1][0]) > 0.25:
                    occupied_h.append(
                        (
                            best[i][1],
                            min(best[i][0], best[i + 1][0]),
                            max(best[i][0], best[i + 1][0]),
                        )
                    )
            return best, True, separated

        # Fallback: pick least-blocking detour even if tight
        fallback_y = top_raw if top_raw >= bounds_y[0] else min(bot_raw, bounds_y[1])
        best = _simplify_orthogonal(
            [(sx, sy), (s_out_x, sy), (s_out_x, fallback_y), (t_in_x, fallback_y), (t_in_x, ty), (tx, ty)]
        )
        return best, True, separated

    else:
        # Vertical primary direction (TB / BT)
        if abs(sx - tx) < 0.03:
            base_pts = [(sx, sy), (tx, ty)]
        else:
            mid_y = (sy + ty) / 2.0
            mid_y, lane_sep = _find_clear_horizontal_y(
                mid_y, sx, tx, obstacles, clr, occupied_h, sp, bounds_y
            )
            separated = separated or lane_sep
            base_pts = _simplify_orthogonal([(sx, sy), (sx, mid_y), (tx, mid_y), (tx, ty)])

        hits = _blocking_obstacles(base_pts, obstacles, clr * 0.85) if cfg.avoid_obstacles else []
        if not hits:
            for i in range(len(base_pts) - 1):
                if abs(base_pts[i][1] - base_pts[i + 1][1]) < 1e-3:
                    occupied_h.append(
                        (
                            base_pts[i][1],
                            min(base_pts[i][0], base_pts[i + 1][0]),
                            max(base_pts[i][0], base_pts[i + 1][0]),
                        )
                    )
            return base_pts, False, separated

        bypassed = True
        stub = min(0.26, max(0.14, abs(ty - sy) * 0.14))
        s_out_y = sy + stub if direction == "TB" else sy - stub
        t_in_y = ty - stub if direction == "TB" else ty + stub

        left_raw = min(b.x for b in hits) - clr - 0.06
        right_raw = max(b.x2 for b in hits) + clr + 0.06

        candidates = []
        for raw_x in (left_raw, right_raw):
            det_x, lane_sep_v = _find_clear_vertical_x(
                raw_x, s_out_y, t_in_y, obstacles, clr * 0.85, occupied_v, sp, bounds_x
            )
            cand = _simplify_orthogonal(
                [(sx, sy), (sx, s_out_y), (det_x, s_out_y), (det_x, t_in_y), (tx, t_in_y), (tx, ty)]
            )
            if not _blocking_obstacles(cand, obstacles, clr * 0.65):
                candidates.append(cand)
                if lane_sep_v:
                    separated = True

        if candidates:
            best = min(candidates, key=_path_length)
            return best, True, separated

        fallback_x = right_raw if right_raw <= bounds_x[1] else max(left_raw, bounds_x[0])
        best = _simplify_orthogonal(
            [(sx, sy), (sx, s_out_y), (fallback_x, s_out_y), (fallback_x, t_in_y), (tx, t_in_y), (tx, ty)]
        )
        return best, True, separated


def route_edges_v3(
    spec: DiagramSpec,
    config: Optional[RoutingConfig] = None,
) -> Tuple[DiagramSpec, RoutingMetrics]:
    """
    Runs the V3 ELK-inspired orthogonal edge routing pass on a copy of `spec`.
    Populates `flow.points` for eligible auto-routed flows without touching manual waypoints.
    """
    cfg = config or RoutingConfig()
    metrics = RoutingMetrics(algorithm=cfg.algorithm, total_flows=len(spec.flows))

    out_spec = spec.model_copy(deep=True)
    if cfg.algorithm == "standard" or not out_spec.flows:
        return out_spec, metrics

    norm = GeometryNormalizer(
        canvas_width=out_spec.canvas.width,
        canvas_height=out_spec.canvas.height,
        canvas_unit=out_spec.canvas.unit,
    )
    canvas_w_in = round(norm.canvas_width * norm.scale_to_in_x, 4)
    canvas_h_in = round(norm.canvas_height * norm.scale_to_in_y, 4)

    node_boxes: Dict[str, Box] = {}
    for n in out_spec.nodes:
        if n.x is not None and n.y is not None and n.w is not None and n.h is not None:
            node_boxes[n.id] = norm.to_inches(n.x, n.y, n.w, n.h)

    all_boxes: Dict[str, Box] = dict(node_boxes)
    for c in out_spec.containers:
        if c.x is not None and c.y is not None and c.w is not None and c.h is not None:
            all_boxes[c.id] = norm.to_inches(c.x, c.y, c.w, c.h)

    def _to_spec_points(pts_in: Sequence[Point2D]) -> List[List[float]]:
        sx = norm.scale_to_in_x or 1.0
        sy = norm.scale_to_in_y or 1.0
        return [[round(px / sx, 4), round(py / sy, 4)] for px, py in pts_in]

    # Eligible flows: have valid source & target boxes and no manual points
    eligible: List[Tuple[int, FlowSpec, Box, Box, str]] = []
    for idx, fl in enumerate(out_spec.flows):
        if fl.points:
            continue
        if not (fl.source and fl.target and fl.source in all_boxes and fl.target in all_boxes):
            continue
        sb = all_boxes[fl.source]
        tb = all_boxes[fl.target]
        direction = _dominant_direction(sb, tb)
        eligible.append((idx, fl, sb, tb, direction))

    claimed: Set[int] = set()
    occupied_v: List[Tuple[float, float, float]] = []
    occupied_h: List[Tuple[float, float, float]] = []

    # --- PASS 1: ELK-style Edge Merging (Fan-In & Fan-Out Shared Trunk Buses) ---
    if cfg.merge_edges:
        # 1a. Fan-In groups: multiple distinct sources -> same target, same direction & stroke color
        fan_in_buckets: Dict[Tuple[str, str, str], List[Tuple[int, FlowSpec, Box, Box, str]]] = defaultdict(list)
        for item in eligible:
            idx, fl, sb, tb, direction = item
            key = (fl.target or "", direction, (fl.stroke_hex or "").upper())
            fan_in_buckets[key].append(item)

        for (tgt_id, direction, _color), group in fan_in_buckets.items():
            if len(group) < 2:
                continue
            tgt_box = all_boxes[tgt_id]
            group_sources = {item[1].source for item in group}
            if len(group_sources) < 2:
                continue

            obstacles = [
                box for nid, box in node_boxes.items() if nid != tgt_id and nid not in group_sources
            ]

            if direction in ("LR", "RL"):
                if direction == "LR":
                    max_src_x2 = max(item[2].x2 for item in group)
                    gutter = tgt_box.x - max_src_x2
                    if gutter < 0.24:
                        continue
                    desired_trunk_x = max_src_x2 + gutter * 0.52
                else:
                    min_src_x = min(item[2].x for item in group)
                    gutter = min_src_x - tgt_box.x2
                    if gutter < 0.24:
                        continue
                    desired_trunk_x = tgt_box.x2 + gutter * 0.48

                all_ys = [item[2].cy for item in group] + [tgt_box.cy]
                trunk_x, _ = _find_clear_vertical_x(
                    desired_trunk_x,
                    min(all_ys),
                    max(all_ys),
                    obstacles,
                    cfg.node_clearance * 0.8,
                    occupied_v,
                    cfg.edge_edge_spacing,
                    (0.25, canvas_w_in - 0.25),
                )
                occupied_v.append((trunk_x, min(all_ys), max(all_ys)))

                tgt_side = "left" if direction == "LR" else "right"
                src_side = "right" if direction == "LR" else "left"
                p_tgt = _port_point(tgt_box, tgt_side, 0.5)

                for idx, fl, sb, _tb, _d in group:
                    p_src = _port_point(sb, src_side, 0.5)
                    pts = _simplify_orthogonal([p_src, (trunk_x, p_src[1]), (trunk_x, p_tgt[1]), p_tgt])
                    fl.points = _to_spec_points(pts)
                    claimed.add(idx)

                metrics.merged_groups += 1
                metrics.merged_edges += len(group)
                metrics.flows_routed += len(group)

            else:
                # TB or BT fan-in bus
                if direction == "TB":
                    max_src_y2 = max(item[2].y2 for item in group)
                    gutter = tgt_box.y - max_src_y2
                    if gutter < 0.22:
                        continue
                    desired_trunk_y = max_src_y2 + gutter * 0.52
                else:
                    min_src_y = min(item[2].y for item in group)
                    gutter = min_src_y - tgt_box.y2
                    if gutter < 0.22:
                        continue
                    desired_trunk_y = tgt_box.y2 + gutter * 0.48

                all_xs = [item[2].cx for item in group] + [tgt_box.cx]
                trunk_y, _ = _find_clear_horizontal_y(
                    desired_trunk_y,
                    min(all_xs),
                    max(all_xs),
                    obstacles,
                    cfg.node_clearance * 0.8,
                    occupied_h,
                    cfg.edge_edge_spacing,
                    (1.12, canvas_h_in - 0.22),
                )
                occupied_h.append((trunk_y, min(all_xs), max(all_xs)))

                tgt_side = "top" if direction == "TB" else "bottom"
                src_side = "bottom" if direction == "TB" else "top"
                p_tgt = _port_point(tgt_box, tgt_side, 0.5)

                for idx, fl, sb, _tb, _d in group:
                    p_src = _port_point(sb, src_side, 0.5)
                    pts = _simplify_orthogonal([p_src, (p_src[0], trunk_y), (p_tgt[0], trunk_y), p_tgt])
                    fl.points = _to_spec_points(pts)
                    claimed.add(idx)

                metrics.merged_groups += 1
                metrics.merged_edges += len(group)
                metrics.flows_routed += len(group)

        # 1b. Fan-Out groups: 1 source -> 2+ distinct targets, same direction & stroke color
        fan_out_buckets: Dict[Tuple[str, str, str], List[Tuple[int, FlowSpec, Box, Box, str]]] = defaultdict(list)
        for item in eligible:
            if item[0] in claimed:
                continue
            idx, fl, sb, tb, direction = item
            key = (fl.source or "", direction, (fl.stroke_hex or "").upper())
            fan_out_buckets[key].append(item)

        for (src_id, direction, _color), group in fan_out_buckets.items():
            if len(group) < 2:
                continue
            src_box = all_boxes[src_id]
            group_targets = {item[1].target for item in group}
            if len(group_targets) < 2:
                continue

            obstacles = [
                box for nid, box in node_boxes.items() if nid != src_id and nid not in group_targets
            ]

            if direction in ("LR", "RL"):
                if direction == "LR":
                    min_tgt_x = min(item[3].x for item in group)
                    gutter = min_tgt_x - src_box.x2
                    if gutter < 0.24:
                        continue
                    desired_trunk_x = src_box.x2 + gutter * 0.45
                else:
                    max_tgt_x2 = max(item[3].x2 for item in group)
                    gutter = src_box.x - max_tgt_x2
                    if gutter < 0.24:
                        continue
                    desired_trunk_x = max_tgt_x2 + gutter * 0.55

                all_ys = [src_box.cy] + [item[3].cy for item in group]
                trunk_x, _ = _find_clear_vertical_x(
                    desired_trunk_x,
                    min(all_ys),
                    max(all_ys),
                    obstacles,
                    cfg.node_clearance * 0.8,
                    occupied_v,
                    cfg.edge_edge_spacing,
                    (0.25, canvas_w_in - 0.25),
                )
                occupied_v.append((trunk_x, min(all_ys), max(all_ys)))

                src_side = "right" if direction == "LR" else "left"
                tgt_side = "left" if direction == "LR" else "right"
                p_src = _port_point(src_box, src_side, 0.5)

                for idx, fl, _sb, tb, _d in group:
                    p_tgt = _port_point(tb, tgt_side, 0.5)
                    pts = _simplify_orthogonal([p_src, (trunk_x, p_src[1]), (trunk_x, p_tgt[1]), p_tgt])
                    fl.points = _to_spec_points(pts)
                    claimed.add(idx)

                metrics.merged_groups += 1
                metrics.merged_edges += len(group)
                metrics.flows_routed += len(group)

            else:
                if direction == "TB":
                    min_tgt_y = min(item[3].y for item in group)
                    gutter = min_tgt_y - src_box.y2
                    if gutter < 0.22:
                        continue
                    desired_trunk_y = src_box.y2 + gutter * 0.45
                else:
                    max_tgt_y2 = max(item[3].y2 for item in group)
                    gutter = src_box.y - max_tgt_y2
                    if gutter < 0.22:
                        continue
                    desired_trunk_y = max_tgt_y2 + gutter * 0.55

                all_xs = [src_box.cx] + [item[3].cx for item in group]
                trunk_y, _ = _find_clear_horizontal_y(
                    desired_trunk_y,
                    min(all_xs),
                    max(all_xs),
                    obstacles,
                    cfg.node_clearance * 0.8,
                    occupied_h,
                    cfg.edge_edge_spacing,
                    (1.12, canvas_h_in - 0.22),
                )
                occupied_h.append((trunk_y, min(all_xs), max(all_xs)))

                src_side = "bottom" if direction == "TB" else "top"
                tgt_side = "top" if direction == "TB" else "bottom"
                p_src = _port_point(src_box, src_side, 0.5)

                for idx, fl, _sb, tb, _d in group:
                    p_tgt = _port_point(tb, tgt_side, 0.5)
                    pts = _simplify_orthogonal([p_src, (p_src[0], trunk_y), (p_tgt[0], trunk_y), p_tgt])
                    fl.points = _to_spec_points(pts)
                    claimed.add(idx)

                metrics.merged_groups += 1
                metrics.merged_edges += len(group)
                metrics.flows_routed += len(group)

    # --- PASS 2: Unmerged Flows (Port Spreading + Obstacle Avoidance + Lane Separation) ---
    remaining = [item for item in eligible if item[0] not in claimed]

    # Compute port spread fractions for unmerged edges sharing a (node, side)
    src_port_groups: Dict[Tuple[str, str], List[int]] = defaultdict(list)
    tgt_port_groups: Dict[Tuple[str, str], List[int]] = defaultdict(list)

    def _sides_for_dir(direction: str) -> Tuple[str, str]:
        return {
            "LR": ("right", "left"),
            "RL": ("left", "right"),
            "TB": ("bottom", "top"),
            "BT": ("top", "bottom"),
        }[direction]

    for idx, fl, sb, tb, direction in remaining:
        s_side, t_side = _sides_for_dir(direction)
        if fl.source_port in ("left", "right", "top", "bottom"):
            s_side = fl.source_port
        if fl.target_port in ("left", "right", "top", "bottom"):
            t_side = fl.target_port
        src_port_groups[(fl.source or "", s_side)].append(idx)
        tgt_port_groups[(fl.target or "", t_side)].append(idx)

    for idx, fl, sb, tb, direction in remaining:
        s_side, t_side = _sides_for_dir(direction)
        if fl.source_port in ("left", "right", "top", "bottom"):
            s_side = fl.source_port
        if fl.target_port in ("left", "right", "top", "bottom"):
            t_side = fl.target_port

        s_frac = 0.5
        t_frac = 0.5
        if cfg.port_spread:
            s_list = src_port_groups[(fl.source or "", s_side)]
            if len(s_list) > 1:
                pos = s_list.index(idx)
                s_frac = 0.25 + 0.50 * (pos / (len(s_list) - 1))
            t_list = tgt_port_groups[(fl.target or "", t_side)]
            if len(t_list) > 1:
                pos = t_list.index(idx)
                t_frac = 0.25 + 0.50 * (pos / (len(t_list) - 1))

        p_src = _port_point(sb, s_side, s_frac)
        p_tgt = _port_point(tb, t_side, t_frac)
        obstacles = [
            box for nid, box in node_boxes.items() if nid not in (fl.source, fl.target)
        ]

        pts, bypassed, separated = _route_single_orthogonal(
            p_src,
            p_tgt,
            direction,
            obstacles,
            cfg,
            occupied_v,
            occupied_h,
            canvas_w_in,
            canvas_h_in,
        )
        fl.points = _to_spec_points(pts)
        metrics.flows_routed += 1
        if bypassed:
            metrics.obstacles_bypassed += 1
        if separated:
            metrics.lanes_separated += 1

    return out_spec, metrics
