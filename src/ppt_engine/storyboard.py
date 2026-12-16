"""
Headless PowerPoint Storyboard Contact-Sheet Renderer
=====================================================
Renders a small, targeted set of PowerPoint slides (or a Before vs. After diff
pair) into a single labeled 2xN contact-sheet PNG via LibreOffice + pdftoppm.

Design Guardrail:
  Intended ONLY for small-scale visual diffs and before/after previews (default
  cap: 8 slides). Larger decks must specify an explicit `--slides` slice so
  agents never waste time/disk rasterizing entire presentations unnecessarily.
"""

from __future__ import annotations

import shutil
import subprocess
import tempfile
from dataclasses import dataclass
from pathlib import Path
from typing import List, Optional, Sequence, Tuple, Union

from PIL import Image, ImageDraw
from pptx import Presentation

DEFAULT_MAX_STORYBOARD_SLIDES = 8


@dataclass
class StoryboardResult:
    """Output metadata from headless storyboard generation."""

    output_path: Path
    slide_count: int
    captions: List[str]
    width_px: int
    height_px: int


def parse_slide_selection(spec: str, total_slides: int) -> List[int]:
    """Parses 1-based slide ranges like '1,2' or '1-4,7' into sorted unique slide indices."""
    selected: List[int] = []
    seen: set[int] = set()
    for raw_part in spec.split(","):
        part = raw_part.strip()
        if not part:
            continue
        if "-" in part:
            lo_s, hi_s = part.split("-", 1)
            lo, hi = int(lo_s.strip()), int(hi_s.strip())
            if lo > hi:
                raise ValueError(f"Invalid descending slide range '{part}'.")
            rng = range(lo, hi + 1)
        else:
            val = int(part)
            rng = range(val, val + 1)
        for idx in rng:
            if idx < 1 or idx > total_slides:
                raise ValueError(f"Slide {idx} is out of bounds (deck has {total_slides} slide(s)).")
            if idx not in seen:
                seen.add(idx)
                selected.append(idx)
    if not selected:
        raise ValueError("Slide selection produced no valid slide indices.")
    return selected


def _require_headless_tools() -> Tuple[str, str]:
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    pdftoppm = shutil.which("pdftoppm")
    if not soffice:
        raise RuntimeError("LibreOffice ('soffice') not found on PATH; required for headless storyboard rendering.")
    if not pdftoppm:
        raise RuntimeError("'pdftoppm' (poppler) not found on PATH; required for headless storyboard rendering.")
    return soffice, pdftoppm


def _rasterize_selected_slides(
    pptx_path: Path,
    slide_indices: Sequence[int],
    work_dir: Path,
    *,
    prefix: str,
    dpi: int = 150,
) -> List[Tuple[int, Path]]:
    """Converts `pptx_path` to PDF headlessly and rasterizes only `slide_indices` to PNGs."""
    soffice, pdftoppm = _require_headless_tools()
    pdf_dir = work_dir / f"{prefix}_pdf"
    pdf_dir.mkdir(parents=True, exist_ok=True)

    res = subprocess.run(
        [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(pdf_dir), str(pptx_path)],
        capture_output=True,
        text=True,
        timeout=90,
        check=False,
    )
    if res.returncode != 0:
        raise RuntimeError(f"LibreOffice PDF conversion failed ({res.returncode}): {res.stderr.strip()}")

    pdf_path = pdf_dir / f"{pptx_path.stem}.pdf"
    if not pdf_path.exists():
        pdfs = list(pdf_dir.glob("*.pdf"))
        if not pdfs:
            raise RuntimeError(f"LibreOffice produced no PDF for {pptx_path}.")
        pdf_path = pdfs[0]

    rendered: List[Tuple[int, Path]] = []
    for s_idx in slide_indices:
        stem = work_dir / f"{prefix}_s{s_idx:03d}"
        ppm = subprocess.run(
            [pdftoppm, "-png", "-r", str(int(dpi)), "-f", str(s_idx), "-l", str(s_idx), str(pdf_path), str(stem)],
            capture_output=True,
            text=True,
            timeout=60,
            check=False,
        )
        if ppm.returncode != 0:
            raise RuntimeError(f"pdftoppm failed on slide {s_idx}: {ppm.stderr.strip()}")
        candidates = sorted(work_dir.glob(f"{prefix}_s{s_idx:03d}-*.png"))
        if not candidates:
            raise RuntimeError(f"pdftoppm produced no PNG for slide {s_idx}.")
        rendered.append((s_idx, candidates[0]))
    return rendered


def _compose_contact_sheet(
    items: Sequence[Tuple[str, Path]],
    output_path: Path,
    *,
    cols: int = 2,
    thumb_width: int = 960,
) -> StoryboardResult:
    """Stitches labeled slide PNGs into a clean, high-contrast contact-sheet grid."""
    opened: List[Tuple[str, Image.Image]] = []
    for caption, png_p in items:
        with Image.open(png_p) as im:
            opened.append((caption, im.convert("RGB")))

    if not opened:
        raise ValueError("No slide images were rendered to compose the storyboard.")

    eff_cols = max(1, min(int(cols), len(opened)))
    rows = (len(opened) + eff_cols - 1) // eff_cols
    aspect = opened[0][1].height / max(1, opened[0][1].width)
    thumb_w = int(thumb_width)
    thumb_h = int(round(thumb_w * aspect))
    pad = 28
    caption_h = 34

    sheet_w = pad + eff_cols * (thumb_w + pad)
    sheet_h = pad + rows * (thumb_h + caption_h + pad)
    canvas = Image.new("RGB", (sheet_w, sheet_h), (241, 245, 249))
    draw = ImageDraw.Draw(canvas)

    captions: List[str] = []
    for idx, (caption, im) in enumerate(opened):
        r = idx // eff_cols
        c = idx % eff_cols
        x = pad + c * (thumb_w + pad)
        y = pad + r * (thumb_h + caption_h + pad)
        draw.rectangle(
            [x - 2, y - 2, x + thumb_w + 2, y + thumb_h + caption_h + 2],
            fill=(255, 255, 255),
            outline=(203, 213, 225),
            width=2,
        )
        resized = im.resize((thumb_w, thumb_h), Image.Resampling.LANCZOS)
        canvas.paste(resized, (x, y))
        safe_caption = caption.replace("—", "|").replace("–", "-")
        draw.text((x + 12, y + thumb_h + 9), safe_caption, fill=(15, 23, 42))
        captions.append(safe_caption)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    canvas.save(output_path, format="PNG")
    return StoryboardResult(
        output_path=output_path,
        slide_count=len(opened),
        captions=captions,
        width_px=sheet_w,
        height_px=sheet_h,
    )


def render_pptx_storyboard(
    pptx_path: Union[str, Path],
    *,
    output_path: Optional[Union[str, Path]] = None,
    before_path: Optional[Union[str, Path]] = None,
    slides: Optional[str] = None,
    cols: int = 2,
    max_slides: int = DEFAULT_MAX_STORYBOARD_SLIDES,
    labels: Optional[Sequence[str]] = None,
    dpi: int = 150,
    thumb_width: int = 960,
) -> StoryboardResult:
    """
    Renders a focused visual storyboard PNG for small-scale review or before/after comparison.

    Raises ValueError if the requested slide count exceeds `max_slides` (default 8) so
    large decks require an explicit `--slides` slice.
    """
    after_p = Path(pptx_path)
    if not after_p.exists():
        raise FileNotFoundError(f"Presentation not found: {after_p}")

    after_total = len(Presentation(after_p).slides)
    if after_total == 0:
        raise ValueError(f"Presentation has 0 slides: {after_p}")

    if slides:
        selected = parse_slide_selection(slides, after_total)
    else:
        if after_total > max_slides:
            raise ValueError(
                f"Deck has {after_total} slides (exceeds small-preview cap of {max_slides}). "
                f"Pass --slides (e.g. --slides 1,2 or --slides 1-4) to preview only the changed slides."
            )
        selected = list(range(1, after_total + 1))

    before_p: Optional[Path] = None
    if before_path is not None:
        before_p = Path(before_path)
        if not before_p.exists():
            raise FileNotFoundError(f"Before presentation not found: {before_p}")
        before_total = len(Presentation(before_p).slides)
        missing = [s for s in selected if s > before_total]
        if missing:
            raise ValueError(
                f"Before deck ({before_p.name}) only has {before_total} slide(s); cannot compare slide(s) {missing}."
            )
        if len(selected) * 2 > max_slides:
            raise ValueError(
                f"Before/After comparison of {len(selected)} slide(s) produces {len(selected) * 2} panels "
                f"(exceeds cap of {max_slides}). Select <= {max_slides // 2} slide(s) via --slides."
            )
    elif len(selected) > max_slides:
        raise ValueError(
            f"Selected {len(selected)} slides, exceeding the small-preview cap of {max_slides}."
        )

    out_p = Path(output_path) if output_path else after_p.with_name(f"{after_p.stem}_storyboard.png")
    custom_labels = [lbl.strip() for lbl in (labels or []) if lbl.strip()]

    with tempfile.TemporaryDirectory(prefix="bench_storyboard_") as tmp_dir:
        tmp_p = Path(tmp_dir)
        items: List[Tuple[str, Path]] = []

        if before_p is not None:
            before_pngs = dict(_rasterize_selected_slides(before_p, selected, tmp_p, prefix="before", dpi=dpi))
            after_pngs = dict(_rasterize_selected_slides(after_p, selected, tmp_p, prefix="after", dpi=dpi))
            for idx_pos, s_idx in enumerate(selected):
                b_cap = (
                    custom_labels[idx_pos * 2]
                    if idx_pos * 2 < len(custom_labels)
                    else f"BEFORE | Slide {s_idx}/{after_total} ({before_p.name})"
                )
                a_cap = (
                    custom_labels[idx_pos * 2 + 1]
                    if idx_pos * 2 + 1 < len(custom_labels)
                    else f"AFTER | Slide {s_idx}/{after_total} ({after_p.name})"
                )
                items.append((b_cap, before_pngs[s_idx]))
                items.append((a_cap, after_pngs[s_idx]))
            eff_cols = 2
        else:
            after_pngs_list = _rasterize_selected_slides(after_p, selected, tmp_p, prefix="slide", dpi=dpi)
            for idx_pos, (s_idx, png_p) in enumerate(after_pngs_list):
                cap = (
                    custom_labels[idx_pos]
                    if idx_pos < len(custom_labels)
                    else f"Slide {s_idx}/{after_total} | {after_p.name}"
                )
                items.append((cap, png_p))
            eff_cols = cols

        return _compose_contact_sheet(items, out_p, cols=eff_cols, thumb_width=thumb_width)
