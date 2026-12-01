"""
Theme Engine Subsystem
======================
Loads, parses, validates, and manages presentation themes from YAML presets.
Provides high-level helpers for colors (RGBColor / Hex), typography scales,
geometry rules (corner radius, shadows), and diagram integration palettes.
"""

from __future__ import annotations

import os
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple, Union

import yaml
from pptx.dml.color import RGBColor
from pptx.oxml.xmlchemy import OxmlElement


# Helper: convert hex string to pptx RGBColor
def hex_to_rgb(hex_code: str) -> RGBColor:
    """Convert a hex color string (e.g. '#2563EB' or '2563EB') to pptx RGBColor."""
    if not hex_code or not isinstance(hex_code, str):
        raise ValueError(f"Invalid hex color string: '{hex_code}' (expected non-empty str)")
    clean_hex = hex_code.strip().lstrip("#")
    if len(clean_hex) == 3:
        clean_hex = "".join(c * 2 for c in clean_hex)
    if len(clean_hex) != 6:
        raise ValueError(f"Invalid hex color string: '{hex_code}'")
    try:
        r = int(clean_hex[0:2], 16)
        g = int(clean_hex[2:4], 16)
        b = int(clean_hex[4:6], 16)
    except ValueError as e:
        raise ValueError(f"Invalid hex color string: '{hex_code}'") from e
    return RGBColor(r, g, b)


def rgb_to_hex(color: RGBColor) -> str:
    """Convert pptx RGBColor to uppercase hex string (e.g. '#2563EB')."""
    return f"#{color[0]:02X}{color[1]:02X}{color[2]:02X}"


def strip_shape_shadows(shape: Any) -> None:
    """
    OpenXML Sanitizer that strips default theme drop shadows and style effects.
    Guarantees flat consulting aesthetic with zero drop shadow inheritance:
    1. Sets shape.shadow.inherit = False (if attribute exists).
    2. Overrides <p:style>/<a:effectRef idx="0"> so theme drop shadows aren't inherited.
    3. Cleans any existing effectLst or outerShdw in spPr and writes an explicit empty <a:effectLst/>.
    """
    try:
        if hasattr(shape, "shadow"):
            shape.shadow.inherit = False
    except Exception:
        pass

    try:
        sp = getattr(shape, "_element", getattr(shape, "element", shape))

        # 1. Reset theme style effectRef to idx="0"
        style = sp.find("{http://schemas.openxmlformats.org/presentationml/2006/main}style")
        if style is not None:
            effect_ref = style.find("{http://schemas.openxmlformats.org/drawingml/2006/main}effectRef")
            if effect_ref is not None:
                effect_ref.set("idx", "0")

        # 2. Clear out any existing effectLst / outerShdw and inject an explicit empty <a:effectLst/>
        sp_pr = getattr(sp, "spPr", None)
        if sp_pr is not None:
            for child in list(sp_pr):
                if child.tag.endswith("effectLst") or child.tag.endswith("outerShdw"):
                    sp_pr.remove(child)
            sp_pr.append(OxmlElement("a:effectLst"))
    except Exception:
        pass


# Canonical alias
_flatten = strip_shape_shadows


# Color Key Aliases for maximum cross-compatibility
_PALETTE_KEY_ALIASES: Dict[str, List[str]] = {
    "background": ["canvas_bg", "bg", "canvas_background"],
    "surface": ["card_bg", "card_fill", "card"],
    "surface_muted": ["card_muted", "muted_bg", "container_fill"],
    "border": ["border_light", "card_border", "line"],
    "border_accent": ["border_highlight", "card_border_accent"],
    "primary": ["text_primary", "dark", "title_color"],
    "secondary": ["text_secondary", "text_body", "subtitle_color"],
    "muted": ["text_muted", "caption_color"],
    "accent": ["brand_primary", "brand_blue", "accent_primary", "brand_color"],
    "accent_secondary": ["brand_secondary", "brand_cyan", "brand_accent"],
    "accent_teal": ["brand_teal", "teal"],
    "success": ["brand_success", "green"],
    "warning": ["brand_warning", "amber"],
    "danger": ["error", "red", "brand_danger"],
    "badge_blue_fill": ["badge_primary_fill", "badge_blue_bg"],
    "badge_blue_text": ["badge_primary_text"],
    "badge_green_fill": ["badge_success_fill"],
    "badge_green_text": ["badge_success_text"],
    "badge_amber_fill": ["badge_warning_fill"],
    "badge_amber_text": ["badge_warning_text"],
    "badge_red_fill": ["badge_error_fill"],
    "badge_red_text": ["badge_error_text"],
    "badge_slate_fill": ["badge_neutral_fill", "badge_gray_fill", "badge_secondary_fill"],
    "badge_slate_text": ["badge_neutral_text", "badge_gray_text", "badge_secondary_text"],
    "badge_muted_fill": ["badge_subtle_fill", "badge_light_fill"],
    "badge_muted_text": ["badge_subtle_text", "badge_light_text"],
}


@dataclass
class Theme:
    """
    Structured Presentation Theme.
    Encapsulates palette colors, geometry rules, typography thresholds,
    and diagram rendering styling.
    """
    name: str
    description: str = ""
    palette: Dict[str, str] = field(default_factory=dict)
    geometry: Dict[str, Any] = field(default_factory=dict)
    typography: Dict[str, Any] = field(default_factory=dict)
    diagram: Dict[str, Any] = field(default_factory=dict)

    # -------------------------------------------------------------------------
    # Color Accessors
    # -------------------------------------------------------------------------
    def get_hex(self, key: str, default: str = "#000000") -> str:
        """Get uppercase hex color string for the given palette or diagram key."""
        if isinstance(key, str) and key.strip().startswith("#"):
            return key.strip().upper()
        val = self.palette.get(key)
        if isinstance(val, str) and val.strip():
            return val.strip().upper()

        # Check aliases
        if key in _PALETTE_KEY_ALIASES:
            for alias in _PALETTE_KEY_ALIASES[key]:
                alias_val = self.palette.get(alias)
                if isinstance(alias_val, str) and alias_val.strip():
                    return alias_val.strip().upper()
        else:
            # Check if key is an alias for a canonical key
            for canonical, aliases in _PALETTE_KEY_ALIASES.items():
                if key in aliases:
                    canon_val = self.palette.get(canonical)
                    if isinstance(canon_val, str) and canon_val.strip():
                        return canon_val.strip().upper()

        # Check diagram dict
        if key in self.diagram:
            diagram_val = self.diagram[key]
            if isinstance(diagram_val, str):
                diag_str = diagram_val.strip()
                if diag_str.startswith("#"):
                    return diag_str.upper()

        # Semantic color key aliases
        if key in ("emerald", "green"):
            return self.get_hex("success", default="#10B981")
        if key in ("amber", "orange"):
            return self.get_hex("warning", default="#F59E0B")
        if key in ("red", "crimson"):
            return self.get_hex("danger", default="#DC2626")
        if key in ("blue", "metrodata_blue"):
            return self.get_hex("accent", default="#0284C7")

        # Default soft badge fallbacks if omitted in custom/legacy YAML palettes
        _badge_fallbacks = {
            "badge_green_fill": "#DCFCE7",
            "badge_green_text": "#15803D",
            "badge_amber_fill": "#FEF3C7",
            "badge_amber_text": "#B45309",
            "badge_red_fill": "#FEE2E2",
            "badge_red_text": "#B91C1C",
            "badge_blue_fill": "#EFF6FF",
            "badge_blue_text": "#1D4ED8",
            "badge_slate_fill": "#F1F5F9",
            "badge_slate_text": "#334155",
            "badge_neutral_fill": "#F1F5F9",
            "badge_neutral_text": "#334155",
            "badge_gray_fill": "#F1F5F9",
            "badge_gray_text": "#334155",
            "badge_muted_fill": "#F8FAFC",
            "badge_muted_text": "#64748B",
            "badge_subtle_fill": "#F8FAFC",
            "badge_subtle_text": "#64748B",
        }
        if key in _badge_fallbacks:
            return _badge_fallbacks[key]

        if isinstance(default, str) and default.strip():
            return default.strip().upper()
        return "#000000"

    def get_rgb(self, key: str, default: str = "#000000") -> RGBColor:
        """Get python-pptx RGBColor object for the given palette or diagram key."""
        hex_val = self.get_hex(key, default=default)
        return hex_to_rgb(hex_val)

    def resolve_status_badge_keys(self, status: str) -> Tuple[str, str]:
        """
        Deterministically resolve soft semantic badge fill/text theme keys (soft defaults):
        1. Negative / Unavailable / Blocked -> badge_red_fill, badge_red_text
        2. Partial / Caution / Warning -> badge_amber_fill, badge_amber_text
        3. Ready / Available / Complete -> badge_green_fill, badge_green_text
        4. Committed / Staged -> badge_slate_fill, badge_slate_text
        5. Planned / Future -> badge_muted_fill, badge_muted_text
        6. Validation / Review / Pending / Default -> badge_blue_fill, badge_blue_text
        """
        s = status.strip().upper()
        # Check negative phrases before positive substrings ("NOT AVAILABLE" contains "AVAILABLE")
        if any(k in s for k in [
            "NOT AVAILABLE", "NOT AVAIL", "UNAVAILABLE", "NOT READY", "NOT_AVAILABLE", "NOT_READY",
            "AT RISK", "DELAY", "BLOCK", "FAIL", "CRITICAL", "BOTTLENECK", "HIGH",
            "NULL", "MISSING", "ABSENT", "FRACTURE", "SEVER", "DEFICIT",
            "CARTESIAN", "EXPLOSION", "MULTIPLICATION",
        ]):
            return ("badge_red_fill", "badge_red_text")
        # Check partial/caution phrases before positive substrings ("PARTIALLY AVAILABLE" contains "AVAILABLE")
        elif any(k in s for k in [
            "PARTIAL", "LIMITED", "SPARSE", "CONDITIONAL", "INCOMPLETE", "LOW COVERAGE",
            "AMBER", "WARNING", "RESCHEDULE", "OCCURRED", "MEDIUM",
            "BERGESER", "SENTINEL", "UNCLOSED", "CAUTION", "ALERT",
        ]):
            return ("badge_amber_fill", "badge_amber_text")
        elif any(k in s for k in [
            "READY", "AVAILABLE", "ON TRACK", "EXCEEDED", "PASSED",
            "COMPLETE", "SUCCESS", "OPTIMAL", "VERIFIED", "SUPPORTED", "HEALTHY", "GREEN", "DONE",
        ]):
            return ("badge_green_fill", "badge_green_text")
        elif any(k in s for k in ["COMMITTED", "SCALE", "EXPAND", "STAGED", "STAGE", "UNMAPPED", "UNATTRIBUTED", "UNLINKED"]):
            return ("badge_slate_fill", "badge_slate_text")
        elif any(k in s for k in ["PLANNED", "FUTURE", "VISION", "HORIZON 3", "EXPLORATORY"]):
            return ("badge_muted_fill", "badge_muted_text")
        elif any(k in s for k in ["REQUIRES VALIDATION", "VALIDATION", "PROGRESS", "REVIEW", "PENDING", "ANALYSIS", "OPEN", "ACTIVE", "IN EXECUTION"]):
            return ("badge_blue_fill", "badge_blue_text")
        return ("badge_blue_fill", "badge_blue_text")

    # -------------------------------------------------------------------------
    # Geometry Accessors
    # -------------------------------------------------------------------------
    @property
    def corner_radius(self) -> int:
        """Corner radius in pixels/units (0 = sharp rectangular, > 0 = rounded)."""
        if "corner_radius" in self.geometry:
            return int(self.geometry["corner_radius"])
        if "corner_radius_pt" in self.geometry:
            return int(self.geometry["corner_radius_pt"])
        return 0

    @property
    def enable_shadows(self) -> bool:
        """Whether soft visual shadows are enabled for card containers."""
        return bool(self.geometry.get("enable_shadows", False))

    @property
    def card_border_width_pt(self) -> float:
        """Default card hairline border width in points."""
        return float(self.geometry.get("card_border_width_pt", self.geometry.get("border_width_pt", 1.0)))

    @property
    def accent_stripe_height_in(self) -> float:
        """Height of the top accent stripe on cards in inches."""
        return float(self.geometry.get("accent_stripe_height_in", 0.08))

    # -------------------------------------------------------------------------
    # Typography Accessors
    # -------------------------------------------------------------------------
    @property
    def font_family(self) -> str:
        """Primary body font family."""
        return str(self.typography.get("font_family", self.typography.get("font_family_body", "Helvetica, Arial, sans-serif")))

    @property
    def font_family_header(self) -> str:
        """Primary header font family."""
        return str(self.typography.get("font_family_header", self.font_family))

    @staticmethod
    def _extract_ppt_font(css_stack: str, fallback: str = "Arial") -> str:
        generic = {"sans-serif", "serif", "monospace", "system-ui", "-apple-system", "blinkmacsystemfont"}
        for part in str(css_stack or "").split(","):
            token = part.strip().strip("'\"")
            if token and token.lower() not in generic:
                return token
        return fallback

    @property
    def ppt_font_family(self) -> str:
        """Primary single font name usable in PowerPoint DrawingML runs."""
        diag_font = self.diagram.get("node_font_family") if isinstance(self.diagram, dict) else None
        return self._extract_ppt_font(str(diag_font or self.font_family))

    @property
    def ppt_font_family_header(self) -> str:
        """Primary header single font name usable in PowerPoint DrawingML runs."""
        return self._extract_ppt_font(self.font_family_header)

    @property
    def font_family_mono(self) -> str:
        """Monospace font stack for code blocks and Excel/math formulas."""
        return str(self.typography.get("font_family_mono", "Consolas, Courier New, monospace"))

    @property
    def ppt_font_family_mono(self) -> str:
        """Primary monospace single font name usable in PowerPoint DrawingML runs."""
        return self._extract_ppt_font(self.font_family_mono, fallback="Consolas")

    @property
    def typography_thresholds(self) -> Dict[str, float]:
        """Dictionary of standard font size thresholds in points."""
        defaults = {
            "tracker_pt": max(8.0, float(self.typography.get("tracker_size_pt", 11.0))),
            "action_title_pt": max(18.0, float(self.typography.get("title_size_pt", 20.0))),
            "subtitle_pt": 12.5,
            "card_title_pt": float(self.typography.get("card_title_size_pt", 14.0)),
            "body_pt": float(self.typography.get("body_size_pt", 12.0)),
            "bullet_pt": 11.5,
            "caption_pt": max(8.0, float(self.typography.get("caption_size_pt", 10.5))),
            "metric_large_pt": 26.0,
            "metric_medium_pt": float(self.typography.get("metric_size_pt", 18.0)),
            "metric_small_pt": 14.0,
            "badge_pt": 10.0,
        }
        thresholds = self.typography.get("thresholds", {})
        if isinstance(thresholds, dict):
            merged = dict(defaults)
            for k, v in thresholds.items():
                try:
                    merged[k] = float(v)
                except (ValueError, TypeError):
                    pass
            return merged
        return defaults

    # -------------------------------------------------------------------------
    # Diagram Accessors
    # -------------------------------------------------------------------------
    @property
    def diagram_thresholds(self) -> Dict[str, Any]:
        """Dictionary of diagram rendering styling parameters."""
        defaults = {
            "canvas_bg": self.get_hex("background", "#F8FAFC"),
            "container_fill": self.get_hex("surface_muted", "#F1F5F9"),
            "container_stroke": self.get_hex("border", "#CBD5E1"),
            "container_font": self.get_hex("primary", "#1E293B"),
            "node_fill": self.get_hex("surface", "#FFFFFF"),
            "node_stroke": self.get_hex("accent", "#2563EB"),
            "node_stroke_width": "2",
            "node_font": self.get_hex("primary", "#1E293B"),
            "node_font_family": self.font_family,
            "node_font_size": "13",
            "accent_node_fill": self.get_hex("badge_blue_fill", "#EFF6FF"),
            "accent_node_stroke": self.get_hex("accent", "#3B82F6"),
            "accent_node_font": self.get_hex("accent", "#1E40AF"),
            "edge_stroke": self.get_hex("secondary", "#64748B"),
            "edge_stroke_width": "2",
            "edge_font": self.get_hex("secondary", "#475569"),
            "edge_font_size": "11",
            "state_node_fill": self.get_hex("primary", "#1E293B"),
        }
        if self.diagram:
            merged = dict(defaults)
            merged.update(self.diagram)
            return merged
        return defaults

    def to_dict(self) -> Dict[str, Any]:
        """Serialize theme back into dictionary format."""
        return {
            "name": self.name,
            "description": self.description,
            "palette": self.palette,
            "geometry": self.geometry,
            "typography": self.typography,
            "diagram": self.diagram,
        }


# ============================================================================
# Theme Engine Registry & Loader
# ============================================================================

class ThemeEngine:
    def __init__(self, themes_dir: Optional[Union[str, Path]] = None) -> None:
        if themes_dir is None:
            # Default to presets/themes relative to enterprise-bench root
            try:
                from src.core.config import THEMES_DIR
                self.themes_dir = THEMES_DIR
            except ImportError:
                repo_root = Path(__file__).resolve().parent.parent.parent
                self.themes_dir = repo_root / "presets" / "themes"
        else:
            self.themes_dir = Path(themes_dir)

        self._cache: Dict[str, Theme] = {}

    def list_available_themes(self) -> List[str]:
        """List all available theme names in presets/themes/ directory."""
        if not self.themes_dir.exists() or not self.themes_dir.is_dir():
            return ["default", "snowblue", "brickred"]
        
        themes: List[str] = []
        for file in sorted(self.themes_dir.glob("*.yaml")):
            themes.append(file.stem)
        for file in sorted(self.themes_dir.glob("*.yml")):
            if file.stem not in themes:
                themes.append(file.stem)
        
        # Ensure default themes appear if not found
        for default_name in ["default", "snowblue", "brickred"]:
            if default_name not in themes:
                themes.append(default_name)
        return themes

    def load_theme(self, name_or_path: Union[str, Path]) -> Theme:
        """
        Load a theme by preset name (e.g. 'default', 'snowblue', 'brickred')
        or from a direct file path.
        """
        path = Path(name_or_path)

        # Direct file path
        if path.exists() and path.is_file():
            theme_name = path.stem
            if theme_name in self._cache:
                return self._cache[theme_name]
            theme = self._parse_yaml_file(path)
            self._cache[theme.name] = theme
            return theme

        # Lookup by theme name in themes_dir
        theme_name = str(name_or_path).strip()
        if theme_name in self._cache:
            return self._cache[theme_name]

        target_yaml = self.themes_dir / f"{theme_name}.yaml"
        target_yml = self.themes_dir / f"{theme_name}.yml"

        if target_yaml.exists():
            theme = self._parse_yaml_file(target_yaml)
        elif target_yml.exists():
            theme = self._parse_yaml_file(target_yml)
        else:
            # Fallback builtin defaults
            theme = self._get_builtin_theme(theme_name)

        self._cache[theme.name] = theme
        return theme

    def _parse_yaml_file(self, file_path: Path) -> Theme:
        """Parse a YAML file into a Theme instance."""
        with open(file_path, "r", encoding="utf-8") as f:
            raw_data = yaml.safe_load(f) or {}

        return Theme(
            name=raw_data.get("name", file_path.stem),
            description=raw_data.get("description", ""),
            palette=raw_data.get("palette", {}),
            geometry=raw_data.get("geometry", {}),
            typography=raw_data.get("typography", {}),
            diagram=raw_data.get("diagram", {}),
        )

    def _get_builtin_theme(self, name: str) -> Theme:
        """Provide fallback builtin themes if YAML files are not present."""
        if name == "snowblue":
            return Theme(
                name="snowblue",
                description="Snow Blue: crisp frost #E0F2FE / #F0F9FF, cobalt #0284C7, cyan accent #06B6D4, surface #FFFFFF, border #BAE6FD, corner_radius 8, soft modern borders",
                palette={
                    "background": "#F0F9FF",
                    "surface": "#FFFFFF",
                    "surface_muted": "#E0F2FE",
                    "border": "#BAE6FD",
                    "border_accent": "#38BDF8",
                    "primary": "#0F172A",
                    "secondary": "#334155",
                    "muted": "#64748B",
                    "accent": "#0284C7",
                    "accent_secondary": "#06B6D4",
                    "accent_teal": "#0D9488",
                    "success": "#10B981",
                    "warning": "#F59E0B",
                    "danger": "#EF4444",
                    "badge_blue_fill": "#E0F2FE",
                    "badge_blue_text": "#0369A1",
                    "badge_green_fill": "#ECFDF5",
                    "badge_green_text": "#047857",
                    "badge_amber_fill": "#FEF3C7",
                    "badge_amber_text": "#B45309",
                    "badge_red_fill": "#FEE2E2",
                    "badge_red_text": "#B91C1C",
                    "badge_slate_fill": "#F1F5F9",
                    "badge_slate_text": "#334155",
                    "badge_muted_fill": "#F8FAFC",
                    "badge_muted_text": "#64748B",
                },
                geometry={"corner_radius": 8, "enable_shadows": False, "card_border_width_pt": 1.0},
            )
        elif name == "brickred":
            return Theme(
                name="brickred",
                description="Brick Red: warm terracotta / crimson #DC2626 / #991B1B, dark charcoal #0F172A, surface #FFFFFF, border #FECACA, corner_radius 0, sharp corporate square geometry",
                palette={
                    "background": "#FFFBFB",
                    "surface": "#FFFFFF",
                    "surface_muted": "#F8FAFC",
                    "border": "#FECACA",
                    "border_accent": "#F87171",
                    "primary": "#0F172A",
                    "secondary": "#334155",
                    "muted": "#64748B",
                    "accent": "#DC2626",
                    "accent_secondary": "#991B1B",
                    "accent_teal": "#0F766E",
                    "success": "#16A34A",
                    "warning": "#D97706",
                    "danger": "#991B1B",
                    "badge_blue_fill": "#EFF6FF",
                    "badge_blue_text": "#1D4ED8",
                    "badge_green_fill": "#ECFDF5",
                    "badge_green_text": "#15803D",
                    "badge_amber_fill": "#FEF3C7",
                    "badge_amber_text": "#B45309",
                    "badge_red_fill": "#FEF2F2",
                    "badge_red_text": "#991B1B",
                },
                geometry={"corner_radius": 0, "enable_shadows": False, "card_border_width_pt": 1.0},
            )
        elif name in ("metrodata", "mii"):
            return Theme(
                name="metrodata",
                description="Metrodata Consulting: signature Metrodata Blue #0052CC, Metrodata Crimson Red #DC2626, deep charcoal #0F172A, crisp white #FFFFFF, slate #E2E8F0, sharp corporate geometry",
                palette={
                    "background": "#FFFFFF",
                    "surface": "#FFFFFF",
                    "surface_muted": "#F8FAFC",
                    "border": "#E2E8F0",
                    "border_accent": "#0052CC",
                    "primary": "#0F172A",
                    "secondary": "#334155",
                    "muted": "#64748B",
                    "accent": "#0052CC",
                    "accent_secondary": "#DC2626",
                    "accent_teal": "#0D9488",
                    "success": "#059669",
                    "warning": "#D97706",
                    "danger": "#DC2626",
                    "badge_blue_fill": "#EFF6FF",
                    "badge_blue_text": "#0052CC",
                    "badge_green_fill": "#ECFDF5",
                    "badge_green_text": "#065F46",
                    "badge_amber_fill": "#FEF3C7",
                    "badge_amber_text": "#92400E",
                    "badge_red_fill": "#FEF2F2",
                    "badge_red_text": "#991B1B",
                },
                geometry={"corner_radius": 0, "enable_shadows": False, "card_border_width_pt": 1.0},
            )
        elif name in ("default", ""):
            return Theme(
                name="default",
                description="Clean Corporate: slate #1E293B, royal blue #2563EB, background #F8FAFC, surface #FFFFFF, border #E2E8F0, corner_radius 0, no shadows",
                palette={
                    "background": "#F8FAFC",
                    "surface": "#FFFFFF",
                    "surface_muted": "#F1F5F9",
                    "border": "#E2E8F0",
                    "border_accent": "#BFDBFE",
                    "primary": "#1E293B",
                    "secondary": "#475569",
                    "muted": "#94A3B8",
                    "accent": "#2563EB",
                    "accent_secondary": "#0EA5E9",
                    "accent_teal": "#0F766E",
                    "success": "#16A34A",
                    "warning": "#D97706",
                    "danger": "#DC2626",
                    "badge_blue_fill": "#EFF6FF",
                    "badge_blue_text": "#1D4ED8",
                    "badge_green_fill": "#ECFDF5",
                    "badge_green_text": "#15803D",
                    "badge_amber_fill": "#FEF3C7",
                    "badge_amber_text": "#B45309",
                    "badge_red_fill": "#FEF2F2",
                    "badge_red_text": "#B91C1C",
                },
                geometry={"corner_radius": 0, "enable_shadows": False, "card_border_width_pt": 1.0},
            )
        else:
            raise ValueError(f"Theme '{name}' not found. Available themes: {', '.join(sorted(self.list_available_themes()))}")


# Global Engine Instance & Module-Level Conveniences
_DEFAULT_ENGINE = ThemeEngine()


def list_available_themes(themes_dir: Optional[Union[str, Path]] = None) -> List[str]:
    """List all available theme preset names."""
    if themes_dir:
        return ThemeEngine(themes_dir=themes_dir).list_available_themes()
    return _DEFAULT_ENGINE.list_available_themes()


def load_theme(name_or_path: Union[str, Path], themes_dir: Optional[Union[str, Path]] = None) -> Theme:
    """Load a theme by name or file path."""
    if themes_dir:
        return ThemeEngine(themes_dir=themes_dir).load_theme(name_or_path)
    return _DEFAULT_ENGINE.load_theme(name_or_path)


def get_theme(name: str = "default") -> Theme:
    """Convenience lookup for cached or preset theme."""
    return _DEFAULT_ENGINE.load_theme(name)
