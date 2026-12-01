"""Lecture Bench (`src/ppt_engine/lecture`) — Decoupled Classroom Slide Engine.

[MJW/AGY] Zero `src.core` / `src.cli` imports for 1-command portable ZIP export.
"""

from .archetypes import LECTURE_ARCHETYPES
from .brand import build_brand_master, load_brand_pack
from .compiler import compile_lecture_spec
from .exporter import export_portable_zip
from .models import BrandPack, CanvasSlot, LectureIssue, LectureValidationReport, Rect
from .validator import validate_lecture_presentation

__all__ = [
    "LECTURE_ARCHETYPES",
    "BrandPack",
    "CanvasSlot",
    "LectureIssue",
    "LectureValidationReport",
    "Rect",
    "build_brand_master",
    "compile_lecture_spec",
    "export_portable_zip",
    "load_brand_pack",
    "validate_lecture_presentation",
]
