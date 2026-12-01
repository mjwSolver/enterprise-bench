"""Typography, inline-markup rendering, text-height estimation, and Python syntax highlighting.

[MJW/AGY] Reuses `src.ppt_engine.text_formatting` for `**bold**`, `*italic*`, `` `code` ``,
and `Lead: Body` spans, and uses Python stdlib `tokenize` for zero-dependency syntax highlighting.
"""

from __future__ import annotations

import io
import keyword
import math
import tokenize
from typing import Any, List, Optional, Tuple

from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from src.ppt_engine.text_formatting import append_formatted_runs
from src.ppt_engine.theme_engine import Theme

from .models import PROJECTOR_MIN_FONT_PT

# Cross-renderer safety buffer (15%) to absorb Aptos/Calibri/LibreOffice font-metric drift
CROSS_RENDERER_BUFFER: float = 1.15

# High-contrast dark-card Python syntax palette (WCAG AA on #0F172A)
_CODE_COLORS = {
    "default": RGBColor(0xE0, 0xF2, 0xFE),   # Ice white-blue
    "keyword": RGBColor(0x7D, 0xD3, 0xFC),   # Sky 300
    "builtin": RGBColor(0xA5, 0xF3, 0xFC),   # Cyan 200
    "string": RGBColor(0x86, 0xEF, 0xAC),    # Green 300
    "number": RGBColor(0xFD, 0xE0, 0x47),    # Yellow 300
    "comment": RGBColor(0x94, 0xA3, 0xB8),   # Slate 400
    "operator": RGBColor(0xBA, 0xE6, 0xFD),  # Sky 200
}

_PYTHON_BUILTINS = {
    "abs", "all", "any", "bool", "dict", "enumerate", "float", "int", "len",
    "list", "map", "max", "min", "print", "range", "round", "set", "sorted",
    "str", "sum", "tuple", "type", "zip", "True", "False", "None",
}


def enforce_projector_floor(font_pt: float, theme: Optional[Theme] = None) -> float:
    """Clamp font size to the projector readability floor (default >= 12.0 pt)."""
    floor = PROJECTOR_MIN_FONT_PT
    if theme is not None:
        floor = max(floor, float(theme.typography.get("min_font_pt", PROJECTOR_MIN_FONT_PT)))
    return max(floor, float(font_pt))


def estimate_text_height_in(
    text: str,
    font_pt: float,
    box_w_in: float,
    line_spacing: float = 1.20,
    is_mono: bool = False,
    buffer: float = CROSS_RENDERER_BUFFER,
) -> float:
    """Estimate wrapped text height in inches with a cross-renderer drift buffer."""
    if not text:
        return 0.0
    char_w_factor = 0.60 if is_mono else 0.49
    avg_char_in = (font_pt / 72.0) * char_w_factor
    eff_w = max(0.3, (box_w_in - 0.12) / 1.05)
    chars_per_line = max(4, int(eff_w / max(0.01, avg_char_in)))

    total_lines = 0
    for para in str(text).split("\n"):
        if not para.strip():
            total_lines += 1
        else:
            total_lines += max(1, math.ceil(len(para) / chars_per_line))
    line_h_in = (font_pt / 72.0) * line_spacing
    return round(total_lines * line_h_in * buffer + 0.06, 3)


def add_rich_textbox(
    slide: Any,
    x: float,
    y: float,
    w: float,
    h: float,
    text: str,
    font_name: str,
    font_size: float,
    color: RGBColor,
    bold: bool = False,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    valign: MSO_ANCHOR = MSO_ANCHOR.TOP,
    line_spacing: float = 1.18,
    rich: bool = True,
    lead_color: Optional[RGBColor] = None,
    mono_font: str = "Consolas",
    name: Optional[str] = None,
) -> Any:
    """Add a textbox with optional inline markdown (`**bold**`, `` `code` ``, `Lead: Body`)."""
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(0.04)
    tf.margin_right = Inches(0.04)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)

    lines = str(text).split("\n")
    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        if rich and not bold:
            append_formatted_runs(
                p,
                line,
                font_name=font_name,
                font_size_pt=font_size,
                font_color=color,
                lead_color=lead_color or color,
                default_bold=bold,
                auto_colon_lead=False,
            )
            for run in p.runs:
                if run.font.size is not None and run.font.size.pt < PROJECTOR_MIN_FONT_PT:
                    run.font.size = Pt(PROJECTOR_MIN_FONT_PT)
                if run.font.name == "Consolas" and mono_font:
                    run.font.name = mono_font
        else:
            run = p.add_run()
            run.text = line
            run.font.name = font_name
            run.font.size = Pt(font_size)
            run.font.bold = bold
            run.font.color.rgb = color
    return tb


def add_rich_bullets(
    slide: Any,
    x: float,
    y: float,
    w: float,
    h: float,
    bullets: List[str],
    font_name: str,
    font_size: float,
    color: RGBColor,
    lead_color: Optional[RGBColor] = None,
    mono_font: str = "Consolas",
    space_after_pt: float = 8.0,
    line_spacing: float = 1.22,
    auto_lead_colon: bool = True,
    name: Optional[str] = None,
) -> Any:
    """Add bullet list supporting `**bold**`, `` `code` ``, and automatic `Term: definition` bold lead-ins."""
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.TOP
    tf.margin_left = Inches(0.04)
    tf.margin_right = Inches(0.04)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)

    for idx, item in enumerate(bullets):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.line_spacing = line_spacing
        p.space_after = Pt(space_after_pt)

        bullet_run = p.add_run()
        bullet_run.text = "•  "
        bullet_run.font.name = font_name
        bullet_run.font.size = Pt(font_size)
        bullet_run.font.bold = True
        bullet_run.font.color.rgb = lead_color or color

        append_formatted_runs(
            p,
            str(item),
            font_name=font_name,
            font_size_pt=font_size,
            font_color=color,
            lead_color=lead_color or color,
            default_bold=False,
            auto_colon_lead=auto_lead_colon,
        )
        for run in p.runs:
            if run.font.size is not None and run.font.size.pt < PROJECTOR_MIN_FONT_PT:
                run.font.size = Pt(PROJECTOR_MIN_FONT_PT)
            if run.font.name == "Consolas" and mono_font:
                run.font.name = mono_font
    return tb


def _tokenize_python_line(line: str) -> List[Tuple[str, str]]:
    """Tokenize a single line of Python into `(text, style_key)` spans using stdlib `tokenize`."""
    if not line:
        return [("", "default")]
    spans: List[Tuple[str, str]] = []
    pos = 0
    try:
        tokens = list(tokenize.generate_tokens(io.StringIO(line).readline))
        for tok in tokens:
            t_type, t_str, (_, start_col), (_, end_col), _ = tok
            if t_type in (tokenize.ENDMARKER, tokenize.NEWLINE, tokenize.NL, tokenize.INDENT, tokenize.DEDENT):
                continue
            if start_col > pos:
                spans.append((line[pos:start_col], "default"))
            if t_type == tokenize.COMMENT:
                style = "comment"
            elif t_type == tokenize.STRING:
                style = "string"
            elif t_type == tokenize.NUMBER:
                style = "number"
            elif t_type == tokenize.OP:
                style = "operator"
            elif t_type == tokenize.NAME:
                if keyword.iskeyword(t_str):
                    style = "keyword"
                elif t_str in _PYTHON_BUILTINS:
                    style = "builtin"
                else:
                    style = "default"
            else:
                style = "default"
            spans.append((t_str, style))
            pos = end_col
        if pos < len(line):
            spans.append((line[pos:], "default"))
        return spans or [(line, "default")]
    except tokenize.TokenError:
        return [(line, "default")]


def add_highlighted_code_box(
    slide: Any,
    x: float,
    y: float,
    w: float,
    h: float,
    code: str,
    mono_font: str = "Consolas",
    font_size: float = 12.0,
    line_spacing: float = 1.20,
    name: str = "code_block_text",
) -> Any:
    """Render syntax-highlighted monospace Python code onto a dark slide surface."""
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.TOP
    tf.margin_left = Inches(0.04)
    tf.margin_right = Inches(0.04)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)

    lines = str(code).strip("\n").split("\n")
    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.line_spacing = line_spacing
        for span_text, style_key in _tokenize_python_line(line):
            run = p.add_run()
            run.text = span_text
            run.font.name = mono_font
            run.font.size = Pt(font_size)
            run.font.bold = style_key == "keyword"
            run.font.italic = style_key == "comment"
            run.font.color.rgb = _CODE_COLORS.get(style_key, _CODE_COLORS["default"])
    return tb
