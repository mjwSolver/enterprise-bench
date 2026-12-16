"""Native OOXML Table & Chart helpers for Lecture Bench.

[MJW/AGY]
- Native `add_table()` OOXML styler: strips PowerPoint's default blue-banded `tableStyleId`,
  sets explicit cell margins, clean zebra fills, and crisp 0.75 pt horizontal hairlines.
- Native `python-pptx` OOXML Chart builder (`column`, `bar`, `line`): editable in PowerPoint
  with zero `matplotlib` runtime dependency for portable ZIP distributions.
"""

from __future__ import annotations

from typing import Any, Dict, List, Optional

from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.util import Inches, Pt

from src.ppt_engine.theme_engine import Theme

from .typography import CROSS_RENDERER_BUFFER, enforce_projector_floor, estimate_text_height_in


def _strip_default_table_style(tbl: Any) -> None:
    """Remove PowerPoint's default blue-banded `tableStyleId` so explicit fills/borders win."""
    tblPr = tbl._tbl.tblPr
    if tblPr is None:
        return
    for child in list(tblPr):
        if child.tag.endswith("tableStyleId"):
            tblPr.remove(child)
    # Disable default banding flags
    for attr in ("bandRow", "bandCol", "firstRow", "lastRow", "firstCol", "lastCol"):
        if attr in tblPr.attrib:
            del tblPr.attrib[attr]


def _set_cell_borders(
    cell: Any,
    bottom_hex: Optional[str] = "BAE6FD",
    bottom_pt: float = 0.75,
    top_hex: Optional[str] = None,
    top_pt: float = 0.75,
) -> None:
    """Apply crisp horizontal hairline borders and strip vertical borders on a table cell."""
    tcPr = cell._tc.get_or_add_tcPr()
    for tag in ("lnL", "lnR", "lnT", "lnB"):
        existing = tcPr.find(qn(f"a:{tag}"))
        if existing is not None:
            tcPr.remove(existing)

    # Zero vertical borders
    tcPr.append(parse_xml(f"<a:lnL {nsdecls('a')} w=\"0\"><a:noFill/></a:lnL>"))
    tcPr.append(parse_xml(f"<a:lnR {nsdecls('a')} w=\"0\"><a:noFill/></a:lnR>"))

    if top_hex:
        w_emu = int(round(top_pt * 12700))
        tcPr.append(
            parse_xml(
                f"<a:lnT {nsdecls('a')} w=\"{w_emu}\" cap=\"flat\" cmpd=\"sng\" algn=\"ctr\">"
                f"<a:solidFill><a:srgbClr val=\"{top_hex.lstrip('#').upper()}\"/></a:solidFill>"
                f"</a:lnT>"
            )
        )
    else:
        tcPr.append(parse_xml(f"<a:lnT {nsdecls('a')} w=\"0\"><a:noFill/></a:lnT>"))

    if bottom_hex:
        w_emu = int(round(bottom_pt * 12700))
        tcPr.append(
            parse_xml(
                f"<a:lnB {nsdecls('a')} w=\"{w_emu}\" cap=\"flat\" cmpd=\"sng\" algn=\"ctr\">"
                f"<a:solidFill><a:srgbClr val=\"{bottom_hex.lstrip('#').upper()}\"/></a:solidFill>"
                f"</a:lnB>"
            )
        )
    else:
        tcPr.append(parse_xml(f"<a:lnB {nsdecls('a')} w=\"0\"><a:noFill/></a:lnB>"))


def build_clean_native_table(
    slide: Any,
    theme: Theme,
    x: float,
    y: float,
    w: float,
    max_h: float,
    headers: List[str],
    rows: List[List[Any]],
    col_widths: Optional[List[float]] = None,
    highlight_last_row: bool = False,
    font_size: float = 12.0,
    name: str = "lecture_table",
) -> Any:
    """Build a natively editable PowerPoint table with crisp hairlines and auto-sized rows."""
    headers = list(headers or [])
    rows = [list(r) if isinstance(r, (list, tuple)) else [r] for r in (rows or [])]
    if not headers and not rows:
        return None

    fs = enforce_projector_floor(font_size, theme)
    num_cols = max(1, len(headers), max((len(r) for r in rows), default=0))
    raw_cw = list(col_widths) if col_widths and len(col_widths) == num_cols else [1.0] * num_cols
    total_cw = sum(raw_cw) or float(num_cols)
    resolved_cw = [w * (cw / total_cw) for cw in raw_cw]

    # Auto-estimate row heights based on wrapped text, scaled down only if exceeding max_h
    est_heights: List[float] = []
    hdr_h = max(
        0.44,
        max(
            (
                estimate_text_height_in(str(h_txt), fs, resolved_cw[i] - 0.14, line_spacing=1.15, buffer=CROSS_RENDERER_BUFFER)
                for i, h_txt in enumerate(headers)
            ),
            default=0.30,
        )
        + 0.14,
    )
    est_heights.append(hdr_h)
    for row in rows:
        rh = max(
            0.40,
            max(
                (
                    estimate_text_height_in(str(val if val is not None else ""), fs, resolved_cw[i] - 0.14, line_spacing=1.15, buffer=CROSS_RENDERER_BUFFER)
                    for i, val in enumerate(row[:num_cols])
                ),
                default=0.28,
            )
            + 0.12,
        )
        est_heights.append(rh)

    total_est_h = sum(est_heights)
    if total_est_h > max_h and total_est_h > 0:
        scale = max_h / total_est_h
        est_heights = [max(0.32, rh * scale) for rh in est_heights]
    actual_h = min(max_h, sum(est_heights))

    tbl_shape = slide.shapes.add_table(len(rows) + 1, num_cols, Inches(x), Inches(y), Inches(w), Inches(actual_h))
    tbl_shape.name = name
    tbl = tbl_shape.table
    _strip_default_table_style(tbl)

    for i, cw_in in enumerate(resolved_cw):
        tbl.columns[i].width = Inches(cw_in)
    for r_i, rh_in in enumerate(est_heights):
        tbl.rows[r_i].height = Inches(rh_in)

    border_hex = theme.get_hex("border", "#BAE6FD").lstrip("#")
    accent_hex = theme.get_hex("accent", "#1B4EC4").lstrip("#")

    for c_idx, h_text in enumerate(headers):
        cell = tbl.cell(0, c_idx)
        cell.fill.solid()
        cell.fill.fore_color.rgb = theme.get_rgb("primary")
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_left = Inches(0.10)
        cell.margin_right = Inches(0.10)
        cell.margin_top = Inches(0.05)
        cell.margin_bottom = Inches(0.05)
        _set_cell_borders(cell, bottom_hex=accent_hex, bottom_pt=1.25)

        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT if c_idx == 0 else PP_ALIGN.CENTER
        r = p.add_run()
        r.text = str(h_text)
        r.font.name = theme.ppt_font_family
        r.font.size = Pt(fs)
        r.font.bold = True
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    for r_idx, row in enumerate(rows):
        is_last = highlight_last_row and (r_idx == len(rows) - 1)
        row_bg = (
            theme.get_rgb("surface_muted")
            if is_last
            else (theme.get_rgb("surface") if r_idx % 2 == 0 else RGBColor(0xF8, 0xFA, 0xFC))
        )
        b_hex = accent_hex if is_last else border_hex
        b_pt = 1.25 if is_last else 0.75
        for c_idx, val in enumerate(row[:num_cols]):
            cell = tbl.cell(r_idx + 1, c_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = row_bg
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Inches(0.10)
            cell.margin_right = Inches(0.10)
            cell.margin_top = Inches(0.04)
            cell.margin_bottom = Inches(0.04)
            _set_cell_borders(cell, bottom_hex=b_hex, bottom_pt=b_pt)

            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if c_idx == 0 else PP_ALIGN.CENTER
            r = p.add_run()
            r.text = str(val)
            r.font.name = theme.ppt_font_family
            r.font.size = Pt(fs)
            r.font.bold = is_last or (c_idx == 0)
            r.font.color.rgb = theme.get_rgb("primary") if is_last else theme.get_rgb("secondary")

    return tbl_shape


_CHART_TYPE_MAP = {
    "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
    "bar": XL_CHART_TYPE.BAR_CLUSTERED,
    "line": XL_CHART_TYPE.LINE_MARKERS,
}


def build_native_chart(
    slide: Any,
    theme: Theme,
    x: float,
    y: float,
    w: float,
    h: float,
    chart_cfg: Dict[str, Any],
    name: str = "lecture_native_chart",
) -> Any:
    """Render a native, PowerPoint-editable OOXML chart styled with the active lecture Theme.

    Supports `type`: `column` (default), `bar`, `line`.
    Zero matplotlib dependency — 100% pure python-pptx for portable ZIP distribution.
    """
    chart_type_key = str(chart_cfg.get("type", "column")).lower()
    xl_type = _CHART_TYPE_MAP.get(chart_type_key, XL_CHART_TYPE.COLUMN_CLUSTERED)

    data = CategoryChartData()
    data.categories = [str(c) for c in (chart_cfg.get("categories") or [])]
    series_list = list(chart_cfg.get("series") or [])

    def _safe_float(val: Any) -> Optional[float]:
        if val is None or val == "":
            return None
        try:
            return float(val)
        except (TypeError, ValueError):
            return None

    for s in series_list:
        if not isinstance(s, dict):
            continue
        data.add_series(str(s.get("name") or "Series"), [_safe_float(v) for v in (s.get("values") or [])])

    graphic_frame = slide.shapes.add_chart(xl_type, Inches(x), Inches(y), Inches(w), Inches(h), data)
    graphic_frame.name = name
    chart = graphic_frame.chart
    chart.has_title = bool(chart_cfg.get("title"))
    if chart.has_title:
        chart.chart_title.text_frame.text = str(chart_cfg["title"])
        for p in chart.chart_title.text_frame.paragraphs:
            for r in p.runs:
                r.font.name = theme.ppt_font_family_header
                r.font.size = Pt(14.0)
                r.font.bold = True
                r.font.color.rgb = theme.get_rgb("primary")

    chart.has_legend = len(series_list) > 1
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
        chart.legend.font.name = theme.ppt_font_family
        chart.legend.font.size = Pt(12.0)

    series_palette = [
        theme.get_rgb("accent"),
        theme.get_rgb("primary"),
        theme.get_rgb("accent_teal", "#0D9488"),
        theme.get_rgb("accent_secondary"),
        theme.get_rgb("warning"),
    ]
    for idx, series in enumerate(chart.series):
        col = series_palette[idx % len(series_palette)]
        if xl_type == XL_CHART_TYPE.LINE_MARKERS:
            series.format.line.color.rgb = col
            series.format.line.width = Pt(2.5)
        else:
            series.format.fill.solid()
            series.format.fill.fore_color.rgb = col

    # Projector-readable axes (>= 12 pt)
    for axis_attr in ("category_axis", "value_axis"):
        try:
            axis = getattr(chart, axis_attr)
            axis.tick_labels.font.name = theme.ppt_font_family
            axis.tick_labels.font.size = Pt(12.0)
            axis.tick_labels.font.color.rgb = theme.get_rgb("secondary")
        except Exception:
            pass

    return graphic_frame
