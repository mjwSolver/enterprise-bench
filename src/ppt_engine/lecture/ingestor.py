"""Heuristic PPTX-to-YAML Draft Ingestor (`src/ppt_engine/lecture/ingestor.py`).

[MJW/AGY] Zero `src.core` / `src.cli` dependencies so this module ships inside
both `enterprise-bench` (`uv run bench lecture ingest-pptx`) and the portable
lecturer ZIP (`python ingest.py old_deck.pptx`).

Converts an existing `.pptx` deck into a clean, immediately compilable declarative
YAML spec + extracted plot/image `assets/` directory using structured card/table/code/plot
archetypes (never emitting bare borderless open-editorial layouts).
"""

from __future__ import annotations

import hashlib
import re
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple, Union

import yaml
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

_CODE_PATTERNS = (
    re.compile(r"^\s*(import |from \w+ import |def |class |for |if __name__|return |print\()"),
    re.compile(r"(pd\.read_csv|\.fit\(|\.forecast\(|np\.|plt\.|ARIMA\()"),
)


def _clean_text(raw: str) -> str:
    return re.sub(r"[ \t]+", " ", raw.replace("\x0b", "\n")).strip()


def _is_code_block(text: str, font_names: List[str]) -> bool:
    mono_hints = ("consolas", "courier", "menlo", "monaco", "fira code", "jetbrains")
    if any(any(h in fn.lower() for h in mono_hints) for fn in font_names):
        if len(text.splitlines()) >= 2 or "=" in text or "(" in text:
            return True
    lines = [ln for ln in text.splitlines() if ln.strip()]
    if len(lines) >= 2:
        hits = sum(1 for ln in lines if any(p.search(ln) for p in _CODE_PATTERNS))
        if hits >= 2:
            return True
    return False


def _extract_slide_images(
    slide: Any,
    slide_num: int,
    assets_dir: Path,
    yaml_dir: Path,
    seen_hashes: Dict[str, Path],
) -> List[str]:
    """Extract content-sized embedded images (plots/diagrams), skipping small logos/icons."""
    extracted: List[str] = []
    img_idx = 0
    for shape in slide.shapes:
        if shape.shape_type != MSO_SHAPE_TYPE.PICTURE:
            continue
        try:
            w_in = shape.width.inches
            h_in = shape.height.inches
            # Skip tiny logos, badges, or thin decorative strips
            if w_in < 2.2 or h_in < 1.4:
                continue
            blob = shape.image.blob
            ext = (shape.image.ext or "png").lower()
            if ext == "jpeg":
                ext = "jpg"
            digest = hashlib.sha256(blob).hexdigest()[:16]
            if digest in seen_hashes:
                target = seen_hashes[digest]
            else:
                img_idx += 1
                assets_dir.mkdir(parents=True, exist_ok=True)
                target = assets_dir / f"S{slide_num:02d}_img{img_idx}.{ext}"
                target.write_bytes(blob)
                seen_hashes[digest] = target
            try:
                rel = str(target.relative_to(yaml_dir))
            except ValueError:
                rel = str(target)
            if rel not in extracted:
                extracted.append(rel)
        except Exception:
            continue
    return extracted


def _extract_slide_tables(slide: Any) -> List[Dict[str, Any]]:
    tables: List[Dict[str, Any]] = []
    for shape in slide.shapes:
        if not getattr(shape, "has_table", False):
            continue
        tbl = shape.table
        if len(tbl.rows) < 2 or len(tbl.columns) < 2:
            continue
        headers = [_clean_text(c.text) or f"Col {i+1}" for i, c in enumerate(tbl.rows[0].cells)]
        rows = []
        for r_idx in range(1, len(tbl.rows)):
            row_vals = [_clean_text(c.text) for c in tbl.rows[r_idx].cells]
            if any(row_vals):
                rows.append(row_vals)
        if rows:
            tables.append({"headers": headers, "rows": rows})
    return tables


def _extract_text_blocks(slide: Any) -> List[Dict[str, Any]]:
    """Extract sorted text blocks with position, max font size, and font names."""
    blocks: List[Dict[str, Any]] = []
    for shape in slide.shapes:
        if not getattr(shape, "has_text_frame", False):
            continue
        raw = _clean_text(shape.text_frame.text)
        if not raw:
            continue
        # Skip standalone slide numbers like "1" or "05" near bottom edge
        top_in = shape.top.inches if shape.top is not None else 0.0
        left_in = shape.left.inches if shape.left is not None else 0.0
        if top_in > 6.6 and len(raw) <= 4 and raw.isdigit():
            continue

        max_pt = 0.0
        font_names: List[str] = []
        lines: List[str] = []
        for p in shape.text_frame.paragraphs:
            ptxt = _clean_text(p.text)
            if ptxt:
                lines.append(ptxt)
            for r in p.runs:
                if r.font.size is not None:
                    max_pt = max(max_pt, r.font.size.pt)
                if r.font.name:
                    font_names.append(r.font.name)

        blocks.append(
            {
                "text": raw,
                "lines": lines,
                "top": round(top_in, 2),
                "left": round(left_in, 2),
                "max_pt": round(max_pt, 1),
                "fonts": font_names,
            }
        )

    blocks.sort(key=lambda b: (round(b["top"], 1), round(b["left"], 1)))
    return blocks


def _extract_notes(slide: Any) -> str:
    try:
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            return _clean_text(slide.notes_slide.notes_text_frame.text)
    except Exception:
        pass
    return ""


def _build_slide_spec(
    slide_num: int,
    blocks: List[Dict[str, Any]],
    images: List[str],
    tables: List[Dict[str, Any]],
    notes: str,
) -> Dict[str, Any]:
    """Map extracted raw PPTX elements into a valid structured Lecture Bench archetype."""
    # Identify title & optional tracker
    title = f"Slide {slide_num}"
    tracker = ""
    remaining = list(blocks)

    if remaining:
        # Check if topmost block is a short uppercase tracker/eyebrow
        first = remaining[0]
        if first["top"] < 0.85 and len(first["text"]) <= 45 and first["text"].isupper() and len(remaining) > 1:
            tracker = first["text"]
            remaining.pop(0)
        if remaining:
            # Prefer largest text near the top (top < 2.2") as title
            top_candidates = [b for b in remaining if b["top"] < 2.2]
            if top_candidates:
                best = max(top_candidates, key=lambda b: (b["max_pt"], -b["top"]))
                title = best["text"].replace("\n", " ")[:110]
                remaining.remove(best)
            else:
                best = remaining.pop(0)
                title = best["text"].replace("\n", " ")[:110]

    # Collect code blocks, bullets, and formulas
    code_blocks: List[str] = []
    bullet_lines: List[str] = []
    formula_str: Optional[str] = None

    for b in remaining:
        if _is_code_block(b["text"], b["fonts"]):
            code_blocks.append(b["text"])
            continue
        for ln in b["lines"]:
            clean_ln = ln.lstrip("•-–—▪▸ ").strip()
            if not clean_ln:
                continue
            if clean_ln.startswith("=") and len(clean_ln) <= 60 and formula_str is None:
                formula_str = clean_ln
            else:
                bullet_lines.append(clean_ln)

    spec: Dict[str, Any] = {"id": slide_num}

    # 1. Cover slide
    if slide_num == 1:
        spec["archetype"] = "cover"
        spec["title"] = title
        if bullet_lines:
            spec["subtitle"] = bullet_lines[0][:140]
        if len(bullet_lines) > 1:
            spec["course_line"] = "  |  ".join(bullet_lines[1:3])[:110]
        if notes:
            spec["notes"] = notes
        return spec

    if tracker:
        spec["tracker"] = tracker
    spec["title"] = title

    # 2. Code slide
    if code_blocks:
        spec["archetype"] = "code_and_note"
        spec["code_title"] = "PYTHON  |  CODE EXAMPLE"
        spec["code"] = "\n\n".join(code_blocks)
        spec["note_eyebrow"] = "KEY TAKEAWAYS"
        spec["note_heading"] = "How it works"
        spec["note_bullets"] = (bullet_lines[:4] or ["Review the code logic step by step."])
        if notes:
            spec["notes"] = notes
        return spec

    # 3. Plot + Table
    if images and tables:
        tbl = tables[0]
        spec["archetype"] = "plot_and_table"
        spec["image"] = images[0]
        spec["table_eyebrow"] = "SUMMARY TABLE"
        spec["headers"] = tbl["headers"][:5]
        spec["rows"] = [r[:5] for r in tbl["rows"][:8]]
        if bullet_lines:
            spec["insight"] = bullet_lines[0][:180]
        if notes:
            spec["notes"] = notes
        return spec

    # 4. Plot + Notes or Full Plot
    if images:
        if len(bullet_lines) >= 2:
            spec["archetype"] = "plot_and_note"
            spec["image"] = images[0]
            spec["note_eyebrow"] = "OBSERVATIONS"
            spec["note_heading"] = "Key Insights"
            spec["note_bullets"] = bullet_lines[:5]
        else:
            spec["archetype"] = "plot_full"
            spec["image"] = images[0]
            if bullet_lines:
                spec["caption"] = bullet_lines[0][:180]
        if notes:
            spec["notes"] = notes
        return spec

    # 5. Native Tables
    if len(tables) >= 2:
        spec["archetype"] = "two_tables"
        spec["left"] = {
            "heading": "TABLE 1",
            "headers": tables[0]["headers"][:4],
            "rows": [r[:4] for r in tables[0]["rows"][:6]],
        }
        spec["right"] = {
            "heading": "TABLE 2",
            "focal": True,
            "headers": tables[1]["headers"][:4],
            "rows": [r[:4] for r in tables[1]["rows"][:6]],
        }
        if notes:
            spec["notes"] = notes
        return spec

    if len(tables) == 1:
        tbl = tables[0]
        spec["archetype"] = "table_and_formula"
        spec["headers"] = tbl["headers"][:5]
        spec["rows"] = [r[:5] for r in tbl["rows"][:8]]
        spec["formula_eyebrow"] = "FORMULA / KEY RULE"
        spec["formula_intro"] = "Key calculation:"
        spec["formula"] = formula_str or "See table breakdown"
        spec["formula_notes"] = bullet_lines[:3] or ["Inspect how each row contributes to the result."]
        if notes:
            spec["notes"] = notes
        return spec

    # 6. Structured Content Cards / Numbered Rows (zero bare open-editorial layouts)
    if len(bullet_lines) >= 4:
        rows = []
        for idx, ln in enumerate(bullet_lines[:5], 1):
            if ":" in ln and len(ln.split(":", 1)[0]) <= 36:
                lbl, desc = ln.split(":", 1)
                rows.append({"num": f"{idx:02d}", "label": lbl.strip(), "desc": desc.strip()})
            else:
                rows.append({"num": f"{idx:02d}", "label": f"Point {idx}", "desc": ln})
        spec["archetype"] = "numbered_rows"
        spec["rows"] = rows
    elif len(bullet_lines) == 3:
        spec["archetype"] = "three_cards"
        cards = []
        for idx, ln in enumerate(bullet_lines, 1):
            if ":" in ln and len(ln.split(":", 1)[0]) <= 36:
                hdr, body = ln.split(":", 1)
            else:
                hdr, body = f"Concept {idx}", ln
            cards.append({"eyebrow": f"0{idx}", "heading": hdr.strip(), "body": body.strip()})
        spec["cards"] = cards
    else:
        spec["archetype"] = "two_cards"
        left_bullets = bullet_lines[:1] or ["Add primary explanation here."]
        right_bullets = bullet_lines[1:3] or ["Add supporting example or classroom takeaway here."]
        spec["cards"] = [
            {"eyebrow": "CONCEPT", "heading": "Core Idea", "bullets": left_bullets},
            {"eyebrow": "APPLICATION", "heading": "In Practice", "focal": True, "bullets": right_bullets},
        ]

    if notes:
        spec["notes"] = notes
    return spec


def ingest_pptx_to_yaml(
    pptx_path: Union[str, Path],
    output_yaml: Optional[Union[str, Path]] = None,
    theme: str = "blue_lecture",
    brand_pack: Optional[str] = None,
    assets_subdir: str = "assets",
) -> Tuple[Path, Dict[str, Any]]:
    """Convert an existing `.pptx` deck into a starter Lecture Bench `.yaml` spec + `assets/`.

    Returns `(yaml_path, summary_dict)`.
    """
    src = Path(pptx_path).resolve()
    if not src.exists():
        raise FileNotFoundError(f"Source PPTX not found: {src}")

    if output_yaml is None:
        yaml_path = src.with_name(f"{src.stem}_ingested.yaml")
    else:
        yaml_path = Path(output_yaml).resolve()

    yaml_dir = yaml_path.parent
    yaml_dir.mkdir(parents=True, exist_ok=True)
    assets_dir = yaml_dir / assets_subdir

    prs = Presentation(str(src))
    seen_hashes: Dict[str, Path] = {}
    slides_yaml: List[Dict[str, Any]] = []
    total_images = 0
    total_tables = 0

    for idx, slide in enumerate(prs.slides, 1):
        images = _extract_slide_images(slide, idx, assets_dir, yaml_dir, seen_hashes)
        tables = _extract_slide_tables(slide)
        blocks = _extract_text_blocks(slide)
        notes = _extract_notes(slide)
        total_images += len(images)
        total_tables += len(tables)
        slides_yaml.append(_build_slide_spec(idx, blocks, images, tables, notes))

    doc: Dict[str, Any] = {
        "theme": theme,
        "output_path": str(Path(f"{src.stem}_rebuilt.pptx")),
        "auto_dividers": False,
    }
    if brand_pack:
        doc["brand"] = brand_pack
    doc["slides"] = slides_yaml

    header_comment = (
        f"# AUTO-INGESTED DRAFT from {src.name} ({len(slides_yaml)} slides)\n"
        "# Review & refine slide copy, insert `section_divider` chapter breaks, and compile.\n\n"
    )
    yaml_text = header_comment + yaml.safe_dump(doc, sort_keys=False, allow_unicode=True, width=100)
    yaml_path.write_text(yaml_text, encoding="utf-8")

    summary = {
        "source_pptx": str(src),
        "output_yaml": str(yaml_path),
        "slide_count": len(slides_yaml),
        "images_extracted": len(seen_hashes),
        "tables_extracted": total_tables,
        "assets_dir": str(assets_dir) if seen_hashes else None,
    }
    return yaml_path, summary
