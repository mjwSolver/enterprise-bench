"""Declarative YAML -> PPTX Compiler for Lecture Bench (`src/ppt_engine/lecture`).

[MJW/AGY] Zero dependencies on `src.core` or `src.cli`.
Supports:
- External Brand Packs (`brand: path/to/brand.yaml` with locked `master.pptx`) OR inline `branding:` dicts
- Relative asset & theme resolution (works identically in-repo and inside portable ZIPs)
- Optional automatic `section_divider` insertion (`auto_dividers: true`)
- Built-in deterministic post-compile validation (2D collision + exclusion zones + >=12pt floor)
"""

from __future__ import annotations

from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple, Union

import yaml

from src.ppt_engine.theme_engine import Theme, load_theme

from .archetypes import LECTURE_ARCHETYPES
from .brand import load_brand_pack, resolve_asset_path
from .chrome import create_lecture_presentation
from .models import BrandPack, LectureValidationReport
from .validator import validate_lecture_presentation


def _resolve_theme(theme_ref: Union[str, Path], search_dirs: List[Path]) -> Theme:
    """Resolve theme either as a local YAML file path (in Brand Pack / ZIP) or ThemeEngine preset."""
    p = Path(str(theme_ref))
    if p.suffix in (".yaml", ".yml"):
        resolved = resolve_asset_path(p, search_dirs)
        if resolved is not None:
            return load_theme(resolved)
    # Check brand/ or presets/themes/ relative to search dirs before falling back to ThemeEngine
    for base in search_dirs:
        for candidate in (
            base / f"{theme_ref}.yaml",
            base / "brand" / f"{theme_ref}.yaml",
            base / "presets" / "themes" / f"{theme_ref}.yaml",
        ):
            if candidate.exists():
                return load_theme(candidate)
    return load_theme(str(theme_ref))


def compile_lecture_spec(
    spec_path: Union[str, Path],
    output_override: Optional[Union[str, Path]] = None,
    brand_override: Optional[Union[str, Path]] = None,
    validate: bool = True,
) -> Tuple[Path, Optional[LectureValidationReport]]:
    """Compile a declarative lecture YAML spec into a `.pptx` and optionally run preflight QA."""
    spec_file = Path(spec_path).resolve()
    try:
        loaded = yaml.safe_load(spec_file.read_text(encoding="utf-8"))
    except yaml.YAMLError as exc:
        raise ValueError(f"Malformed YAML in lecture spec '{spec_file}': {exc}") from exc
    if not isinstance(loaded, dict):
        raise ValueError(
            f"Invalid lecture YAML spec '{spec_file}': expected a top-level mapping, got {type(loaded).__name__}."
        )
    data: Dict[str, Any] = loaded
    spec_dir = spec_file.parent

    # Resolve Brand Pack (override > spec.brand > spec.brand_pack > inline spec.branding)
    brand_ref = brand_override or data.get("brand") or data.get("brand_pack")
    if brand_ref:
        brand: BrandPack = load_brand_pack(brand_ref, spec_dir=spec_dir)
    else:
        brand = load_brand_pack(data.get("branding", {}), spec_dir=spec_dir)

    search_dirs: List[Path] = [spec_dir, brand.base_dir, Path.cwd().resolve()]
    theme = _resolve_theme(data.get("theme", "blue_lecture"), search_dirs)

    raw_slides_val = data.get("slides")
    if not isinstance(raw_slides_val, list) or len(raw_slides_val) == 0:
        raise ValueError(f"Lecture YAML spec '{spec_file}' contains no slides (expected non-empty 'slides' list).")
    raw_slides: List[Dict[str, Any]] = list(raw_slides_val)

    prs = create_lecture_presentation(brand)

    auto_dividers = bool(data.get("auto_dividers", False))
    deck_style = str(data.get("style", "open")).strip().lower()
    if deck_style not in ("open", "wireframe"):
        deck_style = "open"
    show_takeaway = bool(data.get("show_takeaway", False))
    last_tracker: Optional[str] = None
    module_counter = 0

    for slide_idx, slide_spec in enumerate(raw_slides, start=1):
        if not isinstance(slide_spec, dict):
            raise ValueError(
                f"Lecture YAML spec '{spec_file}' slide #{slide_idx} must be a mapping, got {type(slide_spec).__name__}."
            )
        archetype = slide_spec.get("archetype")
        if archetype not in LECTURE_ARCHETYPES:
            raise ValueError(
                f"Unknown lecture archetype '{archetype}'. "
                f"Available: {', '.join(sorted(LECTURE_ARCHETYPES))}"
            )

        effective_spec = dict(slide_spec)
        effective_spec.setdefault("style", deck_style)
        effective_spec.setdefault("show_takeaway", show_takeaway)

        # Optional automatic full-bleed Cobalt divider on tracker transitions
        tracker = effective_spec.get("tracker")
        if auto_dividers and tracker and archetype not in ("cover", "section_divider", "dark_wrapup"):
            if last_tracker is not None and tracker != last_tracker:
                module_counter += 1
                LECTURE_ARCHETYPES["section_divider"](
                    prs,
                    theme,
                    brand,
                    {
                        "module_num": f"{module_counter:02d}",
                        "eyebrow": "MODULE",
                        "title": tracker.title(),
                        "style": deck_style,
                    },
                    search_dirs,
                )
            last_tracker = tracker

        LECTURE_ARCHETYPES[archetype](prs, theme, brand, effective_spec, search_dirs)

    if output_override is not None:
        out_path = Path(output_override)
    else:
        raw_out = Path(data.get("output_path", spec_file.with_suffix(".pptx").name))
        out_path = raw_out if raw_out.is_absolute() else (Path.cwd() / raw_out)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(out_path)

    report: Optional[LectureValidationReport] = None
    if validate:
        report = validate_lecture_presentation(out_path, theme=theme, brand=brand)

    return out_path, report
