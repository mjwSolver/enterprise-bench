"""Deterministic Preflight Validator for Lecture Bench (`src/ppt_engine/lecture`).

[MJW/AGY] Checks run in pure Python before anyone opens PowerPoint:
1. `LECT001_PROJECTOR_FONT_FLOOR`: Every text run (textboxes + table cells) >= 12.0 pt
2. `LECT002_CANVAS_MARGIN`: Foreground content stays within slide bounds
3. `LECT003_EXCLUSION_ZONE`: No foreground text/table/chart overlaps Brand Pack exclusion zones (e.g., top-right hex)
4. `LECT004_TEXT_COLLISION`: Pairwise 2D bounding-box intersection across sibling textboxes/tables/charts
5. `LECT005_TEXT_OVERFLOW`: Estimated wrapped text height (with 15% cross-renderer buffer) <= box height
"""

from __future__ import annotations

import hashlib
from pathlib import Path
from typing import Any, List, Optional, Tuple

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

from src.ppt_engine.theme_engine import Theme

from .models import (
    PROJECTOR_MIN_FONT_PT,
    SLIDE_H_IN,
    SLIDE_W_IN,
    BrandPack,
    LectureIssue,
    LectureValidationReport,
    Rect,
)
from .typography import CROSS_RENDERER_BUFFER, estimate_text_height_in


def _shape_rect(shape: Any) -> Optional[Rect]:
    try:
        return Rect(
            x=shape.left.inches,
            y=shape.top.inches,
            w=shape.width.inches,
            h=shape.height.inches,
            label=getattr(shape, "name", "Shape"),
        )
    except Exception:
        return None


def _is_decorative_or_bg(shape: Any, rect: Rect) -> bool:
    name = (getattr(shape, "name", "") or "").lower()
    if name.startswith("chrome_edge_") or name.startswith("brand_") or name.startswith("master_"):
        return True
    if any(
        name.endswith(sfx)
        for sfx in ("_bg", "_rule", "_stripe", "_bar", "_frame", "_ring", "_bullet")
    ) or "_glyph_" in name:
        return True
    # Full-bleed background rectangle
    if rect.x <= 0.05 and rect.y <= 0.05 and rect.w >= SLIDE_W_IN - 0.1 and rect.h >= SLIDE_H_IN - 0.1:
        return True
    return False


def _slide_mode(slide: Any) -> str:
    layout_name = (getattr(slide.slide_layout, "name", "") or "").lower()
    if "cover" in layout_name:
        return "cover"
    if "closing" in layout_name:
        return "navy_closing"
    if "navy" in layout_name or "dark" in layout_name:
        return "navy_dark"
    if "cobalt" in layout_name:
        return "cobalt_split" if "split" in layout_name else "cobalt_statement"
    if "hex-bl" in layout_name:
        return "content_hex_bl"
    if "hex-top" in layout_name:
        return "content_hex_top_footer" if "footer" in layout_name else "content_hex_top"
    if "minimal" in layout_name:
        return "content_minimal"
    if "open" in layout_name:
        return "content_open"
    return "content"


def validate_lecture_presentation(
    pptx_path: Path,
    theme: Optional[Theme] = None,
    brand: Optional[BrandPack] = None,
    min_font_pt: Optional[float] = None,
) -> LectureValidationReport:
    """Run deterministic geometry, 2D collision, exclusion-zone, and projector-font checks."""
    path = Path(pptx_path)
    prs = Presentation(str(path))
    floor_pt = min_font_pt or (
        float(theme.typography.get("min_font_pt", PROJECTOR_MIN_FONT_PT))
        if theme is not None
        else PROJECTOR_MIN_FONT_PT
    )
    issues: List[LectureIssue] = []

    if brand is not None and brand.logos_dark and brand.logos_light:
        light_hashes = {
            hashlib.md5(p.read_bytes()).hexdigest()
            for p in brand.logos_light
            if p.exists()
        }
        for dp in brand.logos_dark:
            if dp.exists() and hashlib.md5(dp.read_bytes()).hexdigest() in light_hashes:
                issues.append(
                    LectureIssue(
                        check_id="LECT007_DARK_LOGO_CONTRAST",
                        slide_number=1,
                        severity="WARNING",
                        message=f"Dark-mode logo '{dp.name}' is byte-identical to a light-mode logo asset.",
                        shape_name=dp.name,
                        suggestion="Provide a white-text dark-background variant for dark divider slides.",
                    )
                )

    for s_idx, slide in enumerate(prs.slides, 1):
        mode = _slide_mode(slide)
        exclusions = brand.exclusion_zones.get(mode, []) if brand is not None else []
        foreground_boxes: List[Tuple[Any, Rect]] = []

        for shape in slide.shapes:
            rect = _shape_rect(shape)
            if rect is None:
                continue

            # 1. Font floor check (textboxes & native tables)
            if shape.has_text_frame:
                for p in shape.text_frame.paragraphs:
                    for r in p.runs:
                        if r.text.strip() and r.font.size is not None:
                            pt = round(r.font.size.pt, 2)
                            if pt < floor_pt - 0.05:
                                issues.append(
                                    LectureIssue(
                                        check_id="LECT001_PROJECTOR_FONT_FLOOR",
                                        slide_number=s_idx,
                                        severity="ERROR",
                                        message=f"Font size {pt} pt is below projector floor ({floor_pt} pt): '{r.text[:40]}'",
                                        shape_name=rect.label,
                                        suggestion=f"Raise font size to >= {floor_pt} pt.",
                                    )
                                )
            if shape.has_table:
                for row in shape.table.rows:
                    for cell in row.cells:
                        for p in cell.text_frame.paragraphs:
                            for r in p.runs:
                                if r.text.strip() and r.font.size is not None:
                                    pt = round(r.font.size.pt, 2)
                                    if pt < floor_pt - 0.05:
                                        issues.append(
                                            LectureIssue(
                                                check_id="LECT001_PROJECTOR_FONT_FLOOR",
                                                slide_number=s_idx,
                                                severity="ERROR",
                                                message=f"Table cell font size {pt} pt < {floor_pt} pt: '{r.text[:30]}'",
                                                shape_name=rect.label,
                                                suggestion=f"Raise table font_size to >= {floor_pt} pt.",
                                            )
                                        )

            # 6. AI-tell & layout hygiene guardrails (em-dashes, stripes, header eyebrows)
            shape_name_l = (getattr(shape, "name", "") or "").lower()
            if shape_name_l.endswith("_stripe"):
                issues.append(
                    LectureIssue(
                        check_id="LECT006_AI_TELL_GUARDRAIL",
                        slide_number=s_idx,
                        severity="WARNING",
                        message=f"Stripe accent '{rect.label}' detected.",
                        shape_name=rect.label,
                        suggestion="Prefer borderless tonal tiles or negative space over accent stripes.",
                    )
                )
            if shape_name_l == "chrome_tracker":
                issues.append(
                    LectureIssue(
                        check_id="LECT006_AI_TELL_GUARDRAIL",
                        slide_number=s_idx,
                        severity="WARNING",
                        message="Header eyebrow 'chrome_tracker' rendered beside institutional logo strip.",
                        shape_name=rect.label,
                        suggestion="Omit header tracker eyebrows so the logo strip remains clean.",
                    )
                )
            if shape.has_text_frame and "\u2014" in shape.text_frame.text:
                issues.append(
                    LectureIssue(
                        check_id="LECT006_AI_TELL_GUARDRAIL",
                        slide_number=s_idx,
                        severity="WARNING",
                        message=f"Em-dash ('\u2014') detected in '{rect.label}'.",
                        shape_name=rect.label,
                        suggestion="Replace em-dashes with a colon, comma, or hyphen.",
                    )
                )
            if shape.has_table:
                for row in shape.table.rows:
                    if any("\u2014" in c.text_frame.text for c in row.cells):
                        issues.append(
                            LectureIssue(
                                check_id="LECT006_AI_TELL_GUARDRAIL",
                                slide_number=s_idx,
                                severity="WARNING",
                                message=f"Em-dash ('\u2014') detected in table '{rect.label}'.",
                                shape_name=rect.label,
                                suggestion="Replace em-dashes with a colon, comma, or hyphen.",
                            )
                        )
                        break

            if _is_decorative_or_bg(shape, rect):
                continue

            # Collect content-bearing foreground shapes (textboxes, tables, charts)
            is_content = (
                shape.shape_type == MSO_SHAPE_TYPE.TEXT_BOX
                or shape.has_table
                or shape.has_chart
            )
            if not is_content:
                continue

            foreground_boxes.append((shape, rect))

            # 2. Canvas bounds check
            if rect.x < -0.05 or rect.y < -0.05 or rect.right > SLIDE_W_IN + 0.05 or rect.bottom > SLIDE_H_IN + 0.05:
                issues.append(
                    LectureIssue(
                        check_id="LECT002_CANVAS_MARGIN",
                        slide_number=s_idx,
                        severity="ERROR",
                        message=f"Shape '{rect.label}' extends outside 13.333\"x7.5\" canvas ({rect.x:.2f},{rect.y:.2f} -> {rect.right:.2f},{rect.bottom:.2f}).",
                        shape_name=rect.label,
                    )
                )

            # 3. Exclusion-zone check (e.g. top-right hex motif, cover bottom-right hex)
            for ez in exclusions:
                if rect.intersects(ez, tol=0.05):
                    issues.append(
                        LectureIssue(
                            check_id="LECT003_EXCLUSION_ZONE",
                            slide_number=s_idx,
                            severity="ERROR",
                            message=f"Shape '{rect.label}' overlaps Brand Pack exclusion zone '{ez.label}' (overlap={rect.overlap_area(ez):.2f} sq.in).",
                            shape_name=rect.label,
                            suggestion=f"Keep '{rect.label}' clear of '{ez.label}'.",
                        )
                    )

            # 5. Text overflow check (warning if tight, error if severe)
            if shape.shape_type == MSO_SHAPE_TYPE.TEXT_BOX and shape.has_text_frame:
                full_text = shape.text_frame.text.strip()
                if full_text:
                    max_pt = floor_pt
                    is_mono = False
                    for p in shape.text_frame.paragraphs:
                        for r in p.runs:
                            if r.font.size is not None:
                                max_pt = max(max_pt, r.font.size.pt)
                            if r.font.name and any(m in r.font.name.lower() for m in ("mono", "consolas", "courier")):
                                is_mono = True
                    est_h = estimate_text_height_in(
                        full_text,
                        max_pt,
                        rect.w,
                        line_spacing=1.20,
                        is_mono=is_mono,
                        buffer=CROSS_RENDERER_BUFFER,
                    )
                    if est_h > rect.h + 0.35:
                        issues.append(
                            LectureIssue(
                                check_id="LECT005_TEXT_OVERFLOW",
                                slide_number=s_idx,
                                severity="WARNING",
                                message=f"Estimated wrapped height ({est_h:.2f}\") exceeds textbox height ({rect.h:.2f}\") on '{rect.label}'.",
                                shape_name=rect.label,
                                suggestion="Trim copy, widen box, or split across two slides.",
                            )
                        )

        # 4. Pairwise 2D collision check across sibling foreground content shapes
        for i in range(len(foreground_boxes)):
            _, r1 = foreground_boxes[i]
            for j in range(i + 1, len(foreground_boxes)):
                _, r2 = foreground_boxes[j]
                if r1.intersects(r2, tol=0.06):
                    issues.append(
                        LectureIssue(
                            check_id="LECT004_TEXT_COLLISION",
                            slide_number=s_idx,
                            severity="ERROR",
                            message=f"2D overlap between '{r1.label}' and '{r2.label}' (area={r1.overlap_area(r2):.2f} sq.in).",
                            shape_name=f"{r1.label} <-> {r2.label}",
                            suggestion="Increase gap or adjust CanvasSlot proportions.",
                        )
                    )

    return LectureValidationReport(
        pptx_path=path,
        slide_count=len(prs.slides),
        issues=issues,
    )
