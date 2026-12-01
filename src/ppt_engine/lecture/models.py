"""Core data models for Lecture Bench (`src/ppt_engine/lecture`).

[MJW/AGY] Zero dependencies on `src.core` or `src.cli` to guarantee clean
transitive closure for portable ZIP exports.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple


SLIDE_W_IN: float = 13.333
SLIDE_H_IN: float = 7.500
DEFAULT_MARGIN_X: float = 0.55
DEFAULT_CONTENT_W: float = SLIDE_W_IN - 2 * DEFAULT_MARGIN_X  # 12.233"
PROJECTOR_MIN_FONT_PT: float = 12.0


@dataclass(frozen=True)
class Rect:
    """Axis-aligned bounding box in slide inches."""

    x: float
    y: float
    w: float
    h: float
    label: str = ""

    @property
    def right(self) -> float:
        return self.x + self.w

    @property
    def bottom(self) -> float:
        return self.y + self.h

    def intersects(self, other: "Rect", tol: float = 0.02) -> bool:
        """Return True if two rectangles overlap by more than `tol` inches on both axes."""
        ox = min(self.right, other.right) - max(self.x, other.x)
        oy = min(self.bottom, other.bottom) - max(self.y, other.y)
        return ox > tol and oy > tol

    def overlap_area(self, other: "Rect") -> float:
        ox = max(0.0, min(self.right, other.right) - max(self.x, other.x))
        oy = max(0.0, min(self.bottom, other.bottom) - max(self.y, other.y))
        return ox * oy


@dataclass(frozen=True)
class CanvasSlot:
    """Available content area handed from chrome to every lecture archetype.

    Decouples header, tracker, optional takeaway bar, and footer chrome from
    slide content layout math.
    """

    x: float
    y: float
    w: float
    h: float

    @property
    def top(self) -> float:
        return self.y

    @property
    def bottom(self) -> float:
        return self.y + self.h

    @property
    def left(self) -> float:
        return self.x

    @property
    def right(self) -> float:
        return self.x + self.w

    def inset(self, dx: float = 0.0, dy: float = 0.0) -> "CanvasSlot":
        return CanvasSlot(
            x=self.x + dx,
            y=self.y + dy,
            w=max(0.1, self.w - 2 * dx),
            h=max(0.1, self.h - 2 * dy),
        )

    def split_horizontal(self, left_ratio: float = 0.5, gap: float = 0.36) -> Tuple["CanvasSlot", "CanvasSlot"]:
        usable = self.w - gap
        lw = usable * left_ratio
        rw = usable - lw
        return (
            CanvasSlot(self.x, self.y, lw, self.h),
            CanvasSlot(self.x + lw + gap, self.y, rw, self.h),
        )

    def split_vertical(self, top_h: float, gap: float = 0.24) -> Tuple["CanvasSlot", "CanvasSlot"]:
        th = min(top_h, max(0.2, self.h - gap - 0.2))
        bh = max(0.2, self.h - th - gap)
        return (
            CanvasSlot(self.x, self.y, self.w, th),
            CanvasSlot(self.x, self.y + th + gap, self.w, bh),
        )


@dataclass
class BrandPack:
    """Institutional brand assets, locked master template, and clear-zones.

    All paths are resolved relative to `base_dir` (the Brand Pack directory or
    the YAML spec directory) so decks and portable ZIPs never break when moved.
    """

    name: str = "generic_lecture"
    footer_text: str = ""
    footer_banner_text: str = ""
    cover_wedge_text: str = ""
    base_dir: Path = field(default_factory=Path.cwd)
    master_pptx: Optional[Path] = None
    logos_light: List[Path] = field(default_factory=list)
    logos_dark: List[Path] = field(default_factory=list)
    hex_graphic_light: Optional[Path] = None
    hex_graphic_dark: Optional[Path] = None
    logo_strip_end_x: Optional[float] = None
    layout_names: Dict[str, str] = field(
        default_factory=lambda: {
            "cover": "Lecture Cover",
            "content": "Lecture Content Open Banner",
            "content_hex_top": "Lecture Content Hex-Top Banner",
            "content_open": "Lecture Content Open Banner",
            "content_hex_bl": "Lecture Content Hex-BL Footer",
            "content_minimal": "Lecture Content Minimal Footer",
            "content_hex_top_footer": "Lecture Content Hex-Top Footer",
            "cobalt_split": "Lecture Cobalt Split",
            "cobalt_statement": "Lecture Cobalt Statement",
            "dark": "Lecture Navy Dark",
            "navy_dark": "Lecture Navy Dark",
            "navy_closing": "Lecture Navy Closing",
        }
    )
    exclusion_zones: Dict[str, List[Rect]] = field(default_factory=dict)

    @property
    def has_master(self) -> bool:
        return self.master_pptx is not None and self.master_pptx.exists()


@dataclass
class LectureIssue:
    """Single deterministic validation issue emitted by lecture preflight."""

    check_id: str
    slide_number: int
    severity: str  # "ERROR" | "WARNING"
    message: str
    shape_name: str = ""
    suggestion: str = ""


@dataclass
class LectureValidationReport:
    """Aggregated preflight validation report for a compiled lecture deck."""

    pptx_path: Path
    slide_count: int
    issues: List[LectureIssue] = field(default_factory=list)

    @property
    def errors(self) -> List[LectureIssue]:
        return [i for i in self.issues if i.severity == "ERROR"]

    @property
    def warnings(self) -> List[LectureIssue]:
        return [i for i in self.issues if i.severity == "WARNING"]

    @property
    def passed(self) -> bool:
        return len(self.errors) == 0

    def summary(self) -> str:
        status = "PASS" if self.passed else "FAIL"
        return (
            f"[{status}] {self.pptx_path.name}: {self.slide_count} slides, "
            f"{len(self.errors)} errors, {len(self.warnings)} warnings"
        )
