"""
PPTX Accessibility, Reading-Order, APCA Contrast & CVD Simulator (Pillar C)
===========================================================================
Headless accessibility & perceptual QA suite for PowerPoint (`.pptx`) decks:
  1. Reading-Order Auditor (`spTree` XML order vs. visual top-to-bottom, left-to-right flow)
  2. Alt-Text Completeness (`<p:cNvPr descr="...">`) + optional safe auto-alt-text enrichment
  3. Dual Contrast Audit: WCAG 2.1 AA ratio AND APCA (WCAG 3 SAPC-4G) perceptual Lc score
  4. Machado (2009) Color-Vision Deficiency (CVD) 2x2 preview sheet (Original + Deut/Prot/Trit)
"""

from __future__ import annotations

import math
import re
import tempfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple, Union

from lxml import etree
from PIL import Image, ImageDraw
from pptx import Presentation

_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"

# Generic auto-generated placeholder alt text patterns that fail accessibility checks
_PLACEHOLDER_ALT_RE = re.compile(
    r"^(picture|image|graphic|shape|chart|table|diagram|img|screenshot|slide)\s*\d*(\.[a-z0-9]{2,4})?$",
    re.IGNORECASE,
)
_FILENAME_ALT_RE = re.compile(
    r"^([^\s]+[/\\])?[^\s]+\.(png|jpe?g|gif|svg|webp|bmp|tiff?|emf|wmf)$",
    re.IGNORECASE,
)

# Decorative shape name prefixes/keywords skipped by reading-order & alt-text checks
_DECORATIVE_NAME_HINTS = (
    "header:stripe:",
    "spotlight:scrim",
    "divider",
    "accent_bar",
    "accent bar",
    "background",
    "bg_",
    "footer_line",
)

# Machado et al. (2009) severity=1.0 simulation matrices in linear RGB
_CVD_MATRICES: Dict[str, Tuple[Tuple[float, float, float], ...]] = {
    "Deuteranopia (Red-Green)": (
        (0.367322, 0.860646, -0.227968),
        (0.280085, 0.672501, 0.047413),
        (-0.011820, 0.042940, 0.968881),
    ),
    "Protanopia (Red-Blind)": (
        (0.152286, 1.052583, -0.204868),
        (0.114503, 0.786281, 0.099216),
        (-0.003882, -0.048116, 1.051998),
    ),
    "Tritanopia (Blue-Yellow)": (
        (1.255528, -0.076749, -0.178779),
        (-0.078411, 0.930809, 0.147602),
        (0.004733, 0.691367, 0.303900),
    ),
}


@dataclass
class A11yFinding:
    """One accessibility or perceptual contrast finding on a slide."""

    slide_index: int
    code: str  # READING_ORDER_INVERSION | MISSING_ALT_TEXT | LOW_CONTRAST_APCA | LOW_CONTRAST_WCAG
    severity: str  # CRITICAL | WARNING | INFO
    shape_name: str
    message: str
    metrics: Dict[str, Any] = field(default_factory=dict)


@dataclass
class A11yAuditReport:
    """Aggregated accessibility audit report for a PowerPoint deck."""

    pptx_path: Path
    slide_count: int
    findings: List[A11yFinding] = field(default_factory=list)
    shapes_audited: int = 0
    contrast_pairs_checked: int = 0

    @property
    def critical_count(self) -> int:
        return sum(1 for f in self.findings if f.severity == "CRITICAL")

    @property
    def warning_count(self) -> int:
        return sum(1 for f in self.findings if f.severity == "WARNING")

    @property
    def passed(self) -> bool:
        return self.critical_count == 0

    def to_dict(self) -> Dict[str, Any]:
        return {
            "pptx_path": str(self.pptx_path),
            "slide_count": self.slide_count,
            "passed": self.passed,
            "critical_count": self.critical_count,
            "warning_count": self.warning_count,
            "shapes_audited": self.shapes_audited,
            "contrast_pairs_checked": self.contrast_pairs_checked,
            "findings": [
                {
                    "slide_index": f.slide_index,
                    "code": f.code,
                    "severity": f.severity,
                    "shape_name": f.shape_name,
                    "message": f.message,
                    "metrics": f.metrics,
                }
                for f in self.findings
            ],
        }


# ============================================================================
# Color & Contrast Math (WCAG 2.1 + APCA SAPC-4G)
# ============================================================================

def _parse_hex_rgb(hex_str: str) -> Optional[Tuple[int, int, int]]:
    h = (hex_str or "").strip().lstrip("#")
    if len(h) != 6:
        return None
    try:
        return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    except ValueError:
        return None


def _srgb_to_linear_wcag(c: int) -> float:
    v = c / 255.0
    return v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4


def wcag_contrast_ratio(fg_rgb: Tuple[int, int, int], bg_rgb: Tuple[int, int, int]) -> float:
    """Computes standard WCAG 2.1 relative luminance contrast ratio in [1.0, 21.0]."""
    l1 = 0.2126 * _srgb_to_linear_wcag(fg_rgb[0]) + 0.7152 * _srgb_to_linear_wcag(fg_rgb[1]) + 0.0722 * _srgb_to_linear_wcag(fg_rgb[2])
    l2 = 0.2126 * _srgb_to_linear_wcag(bg_rgb[0]) + 0.7152 * _srgb_to_linear_wcag(bg_rgb[1]) + 0.0722 * _srgb_to_linear_wcag(bg_rgb[2])
    hi, lo = max(l1, l2), min(l1, l2)
    return round((hi + 0.05) / (lo + 0.05), 2)


def apca_contrast_lc(fg_rgb: Tuple[int, int, int], bg_rgb: Tuple[int, int, int]) -> float:
    """
    Computes APCA (WCAG 3 / SAPC-4G 0.0.98G-4g) polarity-aware lightness contrast Lc.
    Positive Lc = dark text on light background; negative Lc = light text on dark background.
    Typical consulting thresholds: |Lc| >= 60 for body copy, |Lc| >= 45 for large headings (>=18pt).
    """
    def _y(rgb: Tuple[int, int, int]) -> float:
        r = (rgb[0] / 255.0) ** 2.4
        g = (rgb[1] / 255.0) ** 2.4
        b = (rgb[2] / 255.0) ** 2.4
        y = 0.2126729 * r + 0.7151522 * g + 0.0721750 * b
        return y if y >= 0.022 else y + (0.022 - y) ** 1.414

    y_txt = _y(fg_rgb)
    y_bg = _y(bg_rgb)
    if abs(y_bg - y_txt) < 0.0005:
        return 0.0

    if y_bg > y_txt:
        # Dark text on light background (BoW)
        sapc = ((y_bg ** 0.56) - (y_txt ** 0.57)) * 1.14
        lc = 0.0 if sapc < 0.1 else (sapc - 0.027) * 100.0
    else:
        # Light text on dark background (WoB)
        sapc = ((y_bg ** 0.65) - (y_txt ** 0.62)) * 1.14
        lc = 0.0 if sapc > -0.1 else (sapc + 0.027) * 100.0
    return round(lc, 1)


# ============================================================================
# OOXML Helpers
# ============================================================================

def _find_cnvpr(el: etree._Element) -> Optional[etree._Element]:
    for tag in ("nvSpPr", "nvPicPr", "nvGraphicFramePr", "nvGrpSpPr", "nvCxnSpPr"):
        nv = el.find(f"{{{_P_NS}}}{tag}")
        if nv is not None:
            cnv = nv.find(f"{{{_P_NS}}}cNvPr")
            if cnv is not None:
                return cnv
    return None


def _is_decorative_name(name: str) -> bool:
    low = (name or "").lower()
    return any(h in low for h in _DECORATIVE_NAME_HINTS)


def _extract_solid_fill_rgb(sp_pr: Optional[etree._Element]) -> Optional[Tuple[int, int, int]]:
    if sp_pr is None:
        return None
    sf = sp_pr.find(f"{{{_A_NS}}}solidFill")
    if sf is None:
        return None
    srgb = sf.find(f"{{{_A_NS}}}srgbClr")
    if srgb is not None and srgb.get("val"):
        return _parse_hex_rgb(srgb.get("val", ""))
    return None


def _slide_bg_rgb(slide: Any) -> Tuple[int, int, int]:
    bg = slide.element.find(f".//{{{_P_NS}}}bgPr")
    rgb = _extract_solid_fill_rgb(bg)
    return rgb if rgb is not None else (255, 255, 255)


def _shape_bbox_in(shape: Any) -> Tuple[float, float, float, float]:
    emu = 914400.0
    x = float(getattr(shape, "left", 0) or 0) / emu
    y = float(getattr(shape, "top", 0) or 0) / emu
    w = float(getattr(shape, "width", 0) or 0) / emu
    h = float(getattr(shape, "height", 0) or 0) / emu
    return x, y, w, h


def _is_meaningful_alt_text(descr: str) -> bool:
    cleaned = (descr or "").strip()
    if len(cleaned) < 3:
        return False
    if _PLACEHOLDER_ALT_RE.match(cleaned) or _FILENAME_ALT_RE.match(cleaned):
        return False
    return True


# ============================================================================
# Core Accessibility Auditor & Auto-Alt-Text Enricher
# ============================================================================

def audit_pptx_accessibility(pptx_path: Union[str, Path]) -> A11yAuditReport:
    """
    Runs reading-order, alt-text, WCAG 2.1, and APCA contrast audits across every slide.
    """
    p = Path(pptx_path)
    if not p.exists():
        raise FileNotFoundError(f"Presentation not found: {p}")

    prs = Presentation(p)
    report = A11yAuditReport(pptx_path=p, slide_count=len(prs.slides))

    for s_idx, slide in enumerate(prs.slides, start=1):
        slide_bg = _slide_bg_rgb(slide)
        reading_items: List[Tuple[int, float, float, str]] = []  # (xml_idx, y, x, name)

        for xml_idx, shape in enumerate(slide.shapes):
            report.shapes_audited += 1
            el = shape._element
            tag = etree.QName(el).localname
            cnv = _find_cnvpr(el)
            name = (cnv.get("name") if cnv is not None else None) or getattr(shape, "name", f"shape_{xml_idx}")
            descr = (cnv.get("descr") if cnv is not None else "") or ""

            if tag == "cxnSp" or _is_decorative_name(name):
                continue

            x, y, w, h = _shape_bbox_in(shape)

            # 1. Alt-Text Audit on Pictures & GraphicFrames (Charts/Tables/SmartArt)
            if tag in ("pic", "graphicFrame"):
                # Skip tiny decorative icons (<= 0.45" x 0.45") that belong to a titled card
                is_tiny_icon = tag == "pic" and w <= 0.48 and h <= 0.48 and ":icon" in name
                if not is_tiny_icon and not _is_meaningful_alt_text(descr):
                    kind = "Image" if tag == "pic" else "Chart/Table"
                    report.findings.append(
                        A11yFinding(
                            slide_index=s_idx,
                            code="MISSING_ALT_TEXT",
                            severity="WARNING",
                            shape_name=name,
                            message=f"{kind} '{name}' is missing descriptive alt text (cNvPr/@descr).",
                            metrics={"tag": tag, "current_descr": descr},
                        )
                    )

            # 2. Reading-Order Candidate Collection (substantive text shapes, excluding containers/background)
            has_text = bool(getattr(shape, "has_text_frame", False) and (shape.text_frame.text or "").strip())
            is_container = name.startswith("container:") and not name.endswith(":label")
            if has_text and not is_container and w >= 0.4 and h >= 0.15:
                reading_items.append((xml_idx, y, x, name))

            # 3. Dual Text Contrast Audit (APCA + WCAG 2.1)
            if has_text:
                sp_pr = el.find(f"{{{_P_NS}}}spPr")
                shape_fill = _extract_solid_fill_rgb(sp_pr)
                effective_bg = shape_fill if shape_fill is not None else slide_bg

                for para in shape.text_frame.paragraphs:
                    p_pr = para._p.find(f"{{{_A_NS}}}pPr")
                    def_rpr = p_pr.find(f"{{{_A_NS}}}defRPr") if p_pr is not None else None
                    para_fg_rgb = _extract_solid_fill_rgb(def_rpr)
                    para_pt = float(para.font.size.pt) if (para.font and para.font.size) else None
                    para_bold = bool(para.font and para.font.bold)

                    for run in para.runs:
                        txt = (run.text or "").strip()
                        if not txt:
                            continue
                        r_pr = run._r.find(f"{{{_A_NS}}}rPr")
                        fg_rgb = _extract_solid_fill_rgb(r_pr) or para_fg_rgb
                        if fg_rgb is None:
                            continue
                        pt_size = (
                            float(run.font.size.pt)
                            if (run.font and run.font.size)
                            else (para_pt if para_pt is not None else 12.0)
                        )
                        is_bold = bool((run.font and run.font.bold) or para_bold)
                        is_large = pt_size >= 18.0 or (pt_size >= 14.0 and is_bold)

                        ratio = wcag_contrast_ratio(fg_rgb, effective_bg)
                        lc = apca_contrast_lc(fg_rgb, effective_bg)
                        report.contrast_pairs_checked += 1

                        wcag_min = 3.0 if is_large else 4.5
                        apca_min = 45.0 if is_large else 60.0

                        if abs(lc) < apca_min and ratio < wcag_min:
                            report.findings.append(
                                A11yFinding(
                                    slide_index=s_idx,
                                    code="LOW_CONTRAST_APCA",
                                    severity="CRITICAL" if (abs(lc) < 30.0 and ratio < 2.5) else "WARNING",
                                    shape_name=name,
                                    message=(
                                        f"Low text contrast in '{name}' ('{txt[:28]}'): "
                                        f"APCA Lc={lc:+.1f} (min |{apca_min:.0f}|), WCAG={ratio:.2f}:1 (min {wcag_min:.1f}:1)."
                                    ),
                                    metrics={"apca_lc": lc, "wcag_ratio": ratio, "pt": pt_size},
                                )
                            )
                            break  # Report worst run per shape to avoid alert fatigue

        # 4. Evaluate Reading-Order Inversions (visual band sort: 0.45" vertical bands, then left-to-right)
        if len(reading_items) >= 2:
            visual_order = sorted(reading_items, key=lambda item: (round(item[1] / 0.45), item[2]))
            xml_pos = {item[0]: rank for rank, item in enumerate(reading_items)}
            vis_xml_ranks = [xml_pos[item[0]] for item in visual_order]

            inversions = 0
            for i in range(len(vis_xml_ranks)):
                for j in range(i + 1, len(vis_xml_ranks)):
                    if vis_xml_ranks[i] > vis_xml_ranks[j]:
                        inversions += 1

            # Check specifically if the topmost visual header/title is not read early
            top_visual_item = visual_order[0]
            if xml_pos[top_visual_item[0]] > 2 and top_visual_item[1] < 1.2:
                report.findings.append(
                    A11yFinding(
                        slide_index=s_idx,
                        code="READING_ORDER_INVERSION",
                        severity="WARNING",
                        shape_name=top_visual_item[3],
                        message=(
                            f"Top visual heading '{top_visual_item[3]}' is #{xml_pos[top_visual_item[0]] + 1} "
                            f"in XML reading order (screen readers read {xml_pos[top_visual_item[0]]} other items first)."
                        ),
                        metrics={"xml_rank": xml_pos[top_visual_item[0]] + 1, "inversions": inversions},
                    )
                )
            elif inversions >= max(4, len(reading_items)):
                report.findings.append(
                    A11yFinding(
                        slide_index=s_idx,
                        code="READING_ORDER_INVERSION",
                        severity="INFO",
                        shape_name=f"slide_{s_idx}",
                        message=f"Slide {s_idx} has {inversions} XML-vs-visual reading-order inversions across {len(reading_items)} text elements.",
                        metrics={"inversions": inversions, "elements": len(reading_items)},
                    )
                )

    return report


def enrich_missing_alt_text(
    pptx_path: Union[str, Path],
    output_path: Union[str, Path],
) -> int:
    """
    Safely populates missing `<p:cNvPr descr="...">` alt text on images, charts, and tables
    from shape names and slide titles without mutating any layout geometry or z-order.
    """
    from src.ppt_engine.diagram_v2.pptx_compiler import _atomic_save_presentation

    p = Path(pptx_path)
    prs = Presentation(p)
    enriched = 0

    for s_idx, slide in enumerate(prs.slides, start=1):
        slide_title = f"Slide {s_idx}"
        for sh in slide.shapes:
            if getattr(sh, "has_text_frame", False) and (sh.text_frame.text or "").strip():
                nm = getattr(sh, "name", "") or ""
                if "title" in nm.lower() or float(getattr(sh, "top", 9999999) or 0) / 914400.0 < 0.8:
                    slide_title = sh.text_frame.text.strip().splitlines()[0][:80]
                    break

        for sh in slide.shapes:
            tag = etree.QName(sh._element).localname
            if tag not in ("pic", "graphicFrame"):
                continue
            cnv = _find_cnvpr(sh._element)
            if cnv is None:
                continue
            name = cnv.get("name") or getattr(sh, "name", "") or "Visual"
            if _is_decorative_name(name):
                continue
            if _is_meaningful_alt_text(cnv.get("descr") or ""):
                continue
            clean_name = re.sub(r"[:_\-]+", " ", name).strip()
            kind = "Chart or data table" if tag == "graphicFrame" else "Visual graphic"
            cnv.set("descr", f"{kind}: {clean_name} ({slide_title})")
            enriched += 1

    _atomic_save_presentation(prs, Path(output_path))
    return enriched


# ============================================================================
# Machado (2009) Color-Vision Deficiency (CVD) Simulator
# ============================================================================

def simulate_cvd_image(img: Image.Image, matrix: Tuple[Tuple[float, float, float], ...]) -> Image.Image:
    """Applies a 3x3 Machado (2009) linear-RGB color-blindness simulation matrix to an RGB image."""
    rgb = img.convert("RGB")
    # Build 256-entry sRGB <-> linear LUTs for fast pure-Python / Pillow pixel transform
    to_lin = [((i / 255.0) / 12.92 if (i / 255.0) <= 0.04045 else (((i / 255.0) + 0.055) / 1.055) ** 2.4) for i in range(256)]

    def _to_srgb(v: float) -> int:
        v = 0.0 if v < 0.0 else (1.0 if v > 1.0 else v)
        s = 12.92 * v if v <= 0.0031308 else 1.055 * (v ** (1.0 / 2.4)) - 0.055
        return max(0, min(255, int(round(s * 255.0))))

    m00, m01, m02 = matrix[0]
    m10, m11, m12 = matrix[1]
    m20, m21, m22 = matrix[2]

    raw_pixels = rgb.get_flattened_data() if hasattr(rgb, "get_flattened_data") else rgb.getdata()
    out_pixels = bytearray(len(raw_pixels) * 3)
    idx = 0
    for r, g, b in raw_pixels:
        lr, lg, lb = to_lin[r], to_lin[g], to_lin[b]
        out_pixels[idx] = _to_srgb(m00 * lr + m01 * lg + m02 * lb)
        out_pixels[idx + 1] = _to_srgb(m10 * lr + m11 * lg + m12 * lb)
        out_pixels[idx + 2] = _to_srgb(m20 * lr + m21 * lg + m22 * lb)
        idx += 3

    return Image.frombytes("RGB", rgb.size, bytes(out_pixels))


def render_cvd_preview(
    pptx_path: Union[str, Path],
    output_path: Union[str, Path],
    *,
    slide_index: int = 1,
    dpi: int = 120,
    thumb_width: int = 800,
) -> Path:
    """
    Renders a single slide into a 2x2 Color-Vision Deficiency (CVD) verification sheet:
      [Original | Deuteranopia]
      [Protanopia | Tritanopia]
    """
    from src.ppt_engine.storyboard import _compose_contact_sheet, _rasterize_selected_slides

    p = Path(pptx_path)
    out_p = Path(output_path)
    total = len(Presentation(p).slides)
    if slide_index < 1 or slide_index > total:
        raise ValueError(f"Slide {slide_index} out of range (1..{total}).")

    with tempfile.TemporaryDirectory(prefix="bench_cvd_") as tmp_dir:
        tmp_p = Path(tmp_dir)
        rendered = _rasterize_selected_slides(p, [slide_index], tmp_p, prefix="cvd_orig", dpi=dpi)
        orig_png = rendered[0][1]

        with Image.open(orig_png) as base_im:
            # Downscale to thumb_width BEFORE running pixel-level Machado transform for speed (<0.2s)
            aspect = base_im.height / max(1, base_im.width)
            small = base_im.convert("RGB").resize((thumb_width, int(round(thumb_width * aspect))), Image.Resampling.LANCZOS)

        orig_resized = tmp_p / "00_original.png"
        small.save(orig_resized, format="PNG")
        panels: List[Tuple[str, Path]] = [(f"Original | Slide {slide_index}/{total}", orig_resized)]

        for idx, (label, mat) in enumerate(_CVD_MATRICES.items(), start=1):
            sim = simulate_cvd_image(small, mat)
            sim_p = tmp_p / f"{idx:02d}_sim.png"
            sim.save(sim_p, format="PNG")
            panels.append((f"{label} | Slide {slide_index}", sim_p))

        _compose_contact_sheet(panels, out_p, cols=2, thumb_width=thumb_width)
    return out_p
