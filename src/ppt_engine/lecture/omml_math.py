"""
Native Editable PowerPoint OMML Math Compiler for Lecture Bench (Pillar D)
==========================================================================
Pure-Python LaTeX -> Office Math Markup Language (`<m:oMath>`) builder with zero
external dependencies (preserves Lecture Bench's portable ZIP closure).

Emits ECMA-376 / MS-ODRAWXML compliant `<mc:AlternateContent>` blocks:
  - `<mc:Choice Requires="a14">`: `<a14:m><m:oMathPara><m:oMath>...</m:oMath></m:oMathPara></a14:m>`
  - `<mc:Fallback>`: clean Unicode math fallback run for legacy viewers
"""

from __future__ import annotations

import re
from typing import Any, List, Optional, Tuple

from lxml import etree
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches

_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_A14_NS = "http://schemas.microsoft.com/office/drawing/2010/main"
_M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
_MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"

_NSMAP = {"a": _A_NS, "a14": _A14_NS, "m": _M_NS, "mc": _MC_NS}

_SYMBOLS = {
    # Lowercase Greek
    "alpha": "α", "beta": "β", "gamma": "γ", "delta": "δ", "epsilon": "ϵ",
    "varepsilon": "ε", "zeta": "ζ", "eta": "η", "theta": "θ", "iota": "ι",
    "kappa": "κ", "lambda": "λ", "mu": "μ", "nu": "ν", "xi": "ξ",
    "pi": "π", "rho": "ρ", "sigma": "σ", "tau": "τ", "upsilon": "υ",
    "phi": "ϕ", "varphi": "φ", "chi": "χ", "psi": "ψ", "omega": "ω",
    # Uppercase Greek
    "Gamma": "Γ", "Delta": "Δ", "Theta": "Θ", "Lambda": "Λ", "Xi": "Ξ",
    "Pi": "Π", "Sigma": "Σ", "Phi": "Φ", "Psi": "Ψ", "Omega": "Ω",
    # Operators & Relations
    "times": "×", "cdot": "·", "div": "÷", "pm": "±", "mp": "∓",
    "le": "≤", "leq": "≤", "ge": "≥", "geq": "≥", "ne": "≠", "neq": "≠",
    "approx": "≈", "equiv": "≡", "sim": "∼", "propto": "∝",
    "to": "→", "rightarrow": "→", "leftarrow": "←", "Rightarrow": "⇒",
    "Leftrightarrow": "⇔", "infty": "∞", "partial": "∂", "nabla": "∇",
    "in": "∈", "notin": "∉", "subset": "⊂", "subseteq": "⊆", "cup": "∪", "cap": "∩",
    "forall": "∀", "exists": "∃", "emptyset": "∅", "dots": "…", "ldots": "…", "cdots": "⋯",
    "log": "log", "ln": "ln", "exp": "exp", "sin": "sin", "cos": "cos", "tan": "tan",
    "max": "max", "min": "min", "arg": "arg", "lim": "lim", "Pr": "Pr",
}

_NARY_CHARS = {"sum": "∑", "prod": "∏", "int": "∫", "bigcup": "⋃", "bigcap": "⋂"}
_ACCENT_CHARS = {"hat": "\u0302", "bar": "\u0304", "vec": "\u20D7", "tilde": "\u0303", "dot": "\u0307"}


def _m(tag: str) -> str:
    return f"{{{_M_NS}}}{tag}"


def _a(tag: str) -> str:
    return f"{{{_A_NS}}}{tag}"


class _LatexParser:
    """Minimal recursive-descent LaTeX -> OMML AST converter."""

    def __init__(self, src: str, font_pt: float, color_hex: str) -> None:
        self.src = src.strip()
        if self.src.startswith("$$") and self.src.endswith("$$"):
            self.src = self.src[2:-2].strip()
        elif self.src.startswith("$") and self.src.endswith("$"):
            self.src = self.src[1:-1].strip()
        self.pos = 0
        self.n = len(self.src)
        self.font_sz = str(int(round(font_pt * 100)))  # hundredths of a point
        self.color_hex = color_hex.lstrip("#").upper()

    def _skip_ws(self) -> None:
        while self.pos < self.n and self.src[self.pos].isspace():
            self.pos += 1

    def _make_run(self, text: str, *, normal_text: bool = False) -> etree._Element:
        r = etree.Element(_m("r"))
        if normal_text:
            rpr_m = etree.SubElement(r, _m("rPr"))
            nor = etree.SubElement(rpr_m, _m("nor"))
            _ = nor
        rpr_a = etree.SubElement(r, _a("rPr"), attrib={"lang": "en-US", "sz": self.font_sz})
        sf = etree.SubElement(rpr_a, _a("solidFill"))
        etree.SubElement(sf, _a("srgbClr"), attrib={"val": self.color_hex})
        etree.SubElement(rpr_a, _a("latin"), attrib={"typeface": "Cambria Math"})
        t = etree.SubElement(r, _m("t"))
        t.text = text
        return r

    def _read_command(self) -> str:
        # Assumes self.src[self.pos] == '\\'
        self.pos += 1
        if self.pos >= self.n:
            return ""
        if not self.src[self.pos].isalpha():
            ch = self.src[self.pos]
            self.pos += 1
            return ch
        start = self.pos
        while self.pos < self.n and self.src[self.pos].isalpha():
            self.pos += 1
        return self.src[start:self.pos]

    def _read_group_elements(self) -> List[etree._Element]:
        self._skip_ws()
        if self.pos >= self.n:
            return [self._make_run(" ")]
        if self.src[self.pos] == "{":
            self.pos += 1
            elems = self._parse_sequence(stop_chars={"}"})
            if self.pos < self.n and self.src[self.pos] == "}":
                self.pos += 1
            return elems or [self._make_run(" ")]
        return [self._parse_atom()]

    def _read_optional_bracket_elements(self) -> Optional[List[etree._Element]]:
        self._skip_ws()
        if self.pos < self.n and self.src[self.pos] == "[":
            self.pos += 1
            elems = self._parse_sequence(stop_chars={"]"})
            if self.pos < self.n and self.src[self.pos] == "]":
                self.pos += 1
            return elems
        return None

    def _read_raw_group(self) -> str:
        self._skip_ws()
        if self.pos < self.n and self.src[self.pos] == "{":
            self.pos += 1
            depth = 1
            start = self.pos
            while self.pos < self.n and depth > 0:
                if self.src[self.pos] == "{":
                    depth += 1
                elif self.src[self.pos] == "}":
                    depth -= 1
                self.pos += 1
            return self.src[start : self.pos - 1]
        return ""

    def _parse_atom(self) -> etree._Element:
        self._skip_ws()
        if self.pos >= self.n:
            return self._make_run("")

        ch = self.src[self.pos]
        if ch == "{":
            self.pos += 1
            elems = self._parse_sequence(stop_chars={"}"})
            if self.pos < self.n and self.src[self.pos] == "}":
                self.pos += 1
            if len(elems) == 1:
                return elems[0]
            # Wrap multi-element group in invisible delimiter box or container
            d = etree.Element(_m("d"))
            dpr = etree.SubElement(d, _m("dPr"))
            etree.SubElement(dpr, _m("begChr"), attrib={_m("val"): ""})
            etree.SubElement(dpr, _m("endChr"), attrib={_m("val"): ""})
            e = etree.SubElement(d, _m("e"))
            for el in elems:
                e.append(el)
            return d

        if ch == "\\":
            cmd = self._read_command()
            if cmd == "frac":
                num_els = self._read_group_elements()
                den_els = self._read_group_elements()
                f = etree.Element(_m("f"))
                num = etree.SubElement(f, _m("num"))
                for el in num_els:
                    num.append(el)
                den = etree.SubElement(f, _m("den"))
                for el in den_els:
                    den.append(el)
                return f

            if cmd == "sqrt":
                deg_els = self._read_optional_bracket_elements()
                rad_els = self._read_group_elements()
                rad = etree.Element(_m("rad"))
                rpr = etree.SubElement(rad, _m("radPr"))
                if deg_els is None:
                    etree.SubElement(rpr, _m("degHide"), attrib={_m("val"): "1"})
                deg = etree.SubElement(rad, _m("deg"))
                if deg_els:
                    for el in deg_els:
                        deg.append(el)
                e = etree.SubElement(rad, _m("e"))
                for el in rad_els:
                    e.append(el)
                return rad

            if cmd in _ACCENT_CHARS:
                base_els = self._read_group_elements()
                acc = etree.Element(_m("acc"))
                apr = etree.SubElement(acc, _m("accPr"))
                etree.SubElement(apr, _m("chr"), attrib={_m("val"): _ACCENT_CHARS[cmd]})
                e = etree.SubElement(acc, _m("e"))
                for el in base_els:
                    e.append(el)
                return acc

            if cmd in _NARY_CHARS:
                sub_els: Optional[List[etree._Element]] = None
                sup_els: Optional[List[etree._Element]] = None
                while True:
                    self._skip_ws()
                    if self.pos < self.n and self.src[self.pos] == "_":
                        self.pos += 1
                        sub_els = self._read_group_elements()
                    elif self.pos < self.n and self.src[self.pos] == "^":
                        self.pos += 1
                        sup_els = self._read_group_elements()
                    else:
                        break
                body_els = [self._parse_term()] if self.pos < self.n and self.src[self.pos] not in ("}", ")") else []
                nary = etree.Element(_m("nary"))
                npr = etree.SubElement(nary, _m("naryPr"))
                etree.SubElement(npr, _m("chr"), attrib={_m("val"): _NARY_CHARS[cmd]})
                etree.SubElement(npr, _m("limLoc"), attrib={_m("val"): "undOvr"})
                if sub_els is None:
                    etree.SubElement(npr, _m("subHide"), attrib={_m("val"): "1"})
                if sup_els is None:
                    etree.SubElement(npr, _m("supHide"), attrib={_m("val"): "1"})
                sub = etree.SubElement(nary, _m("sub"))
                for el in sub_els or []:
                    sub.append(el)
                sup = etree.SubElement(nary, _m("sup"))
                for el in sup_els or []:
                    sup.append(el)
                e = etree.SubElement(nary, _m("e"))
                for el in body_els:
                    e.append(el)
                return nary

            if cmd == "left":
                self._skip_ws()
                beg = self.src[self.pos] if self.pos < self.n else "("
                self.pos += 1
                if beg == "\\":
                    beg = self._read_command()
                inner = self._parse_sequence(stop_cmd="right")
                self._skip_ws()
                end = self.src[self.pos] if self.pos < self.n else ")"
                if self.pos < self.n:
                    self.pos += 1
                if end == "\\":
                    end = self._read_command()
                d = etree.Element(_m("d"))
                dpr = etree.SubElement(d, _m("dPr"))
                etree.SubElement(dpr, _m("begChr"), attrib={_m("val"): "" if beg == "." else beg})
                etree.SubElement(dpr, _m("endChr"), attrib={_m("val"): "" if end == "." else end})
                e = etree.SubElement(d, _m("e"))
                for el in inner:
                    e.append(el)
                return d

            if cmd in ("text", "mathrm", "mathbf"):
                txt = self._read_raw_group()
                return self._make_run(txt, normal_text=True)

            if cmd in _SYMBOLS:
                is_op = cmd in ("log", "ln", "exp", "sin", "cos", "tan", "max", "min", "arg", "lim", "Pr")
                return self._make_run(_SYMBOLS[cmd], normal_text=is_op)

            if cmd in (" ", ",", ";", ":", "quad"):
                return self._make_run(" ", normal_text=True)

            return self._make_run(cmd)

        # Plain character / number / identifier token
        self.pos += 1
        return self._make_run(ch)

    def _parse_term(self) -> etree._Element:
        base = self._parse_atom()
        sub_els: Optional[List[etree._Element]] = None
        sup_els: Optional[List[etree._Element]] = None

        while True:
            self._skip_ws()
            if self.pos < self.n and self.src[self.pos] == "_":
                self.pos += 1
                sub_els = self._read_group_elements()
            elif self.pos < self.n and self.src[self.pos] == "^":
                self.pos += 1
                sup_els = self._read_group_elements()
            else:
                break

        if sub_els is not None and sup_els is not None:
            node = etree.Element(_m("sSubSup"))
            e = etree.SubElement(node, _m("e"))
            e.append(base)
            sub = etree.SubElement(node, _m("sub"))
            for el in sub_els:
                sub.append(el)
            sup = etree.SubElement(node, _m("sup"))
            for el in sup_els:
                sup.append(el)
            return node

        if sub_els is not None:
            node = etree.Element(_m("sSub"))
            e = etree.SubElement(node, _m("e"))
            e.append(base)
            sub = etree.SubElement(node, _m("sub"))
            for el in sub_els:
                sub.append(el)
            return node

        if sup_els is not None:
            node = etree.Element(_m("sSup"))
            e = etree.SubElement(node, _m("e"))
            e.append(base)
            sup = etree.SubElement(node, _m("sup"))
            for el in sup_els:
                sup.append(el)
            return node

        return base

    def _parse_sequence(
        self,
        *,
        stop_chars: Optional[set[str]] = None,
        stop_cmd: Optional[str] = None,
    ) -> List[etree._Element]:
        items: List[etree._Element] = []
        while self.pos < self.n:
            self._skip_ws()
            if self.pos >= self.n:
                break
            ch = self.src[self.pos]
            if stop_chars and ch in stop_chars:
                break
            if stop_cmd and ch == "\\" and self.src[self.pos + 1 :].startswith(stop_cmd):
                end_after = self.pos + 1 + len(stop_cmd)
                if end_after >= self.n or not self.src[end_after].isalpha():
                    self.pos = end_after
                    break
            items.append(self._parse_term())
        return items

    def build_omath(self) -> etree._Element:
        omath = etree.Element(_m("oMath"), nsmap=_NSMAP)
        for el in self._parse_sequence():
            omath.append(el)
        return omath


def latex_to_unicode_fallback(latex: str) -> str:
    """Produces a readable plain-Unicode math string for legacy `<mc:Fallback>` viewers."""
    out = latex.strip().strip("$")
    for cmd, comb in _ACCENT_CHARS.items():
        out = re.sub(rf"\\{cmd}\{{([^{{}}]+)\}}", lambda m, c=comb: f"{m.group(1)}{c}", out)
    out = re.sub(r"\\frac\{([^{}]+)\}\{([^{}]+)\}", r"(\1/\2)", out)
    out = re.sub(r"\\sqrt\{([^{}]+)\}", r"√(\1)", out)
    out = re.sub(r"\\(?:text|mathrm|mathbf)\{([^{}]+)\}", r"\1", out)
    for k, v in {**_NARY_CHARS, **_SYMBOLS}.items():
        out = re.sub(rf"\\{k}(?![A-Za-z])", v, out)
    out = out.replace("\\left", "").replace("\\right", "").replace("{", "").replace("}", "")
    out = out.replace("^2", "²").replace("^3", "³")
    return re.sub(r"\s+", " ", out).strip()


def latex_to_omml_element(latex: str, *, font_pt: float = 24.0, color_hex: str = "#FFFFFF") -> etree._Element:
    """Converts a LaTeX expression into an `<m:oMath>` XML element."""
    return _LatexParser(latex, font_pt=font_pt, color_hex=color_hex).build_omath()


def add_omml_math_textbox(
    slide: Any,
    x: float,
    y: float,
    w: float,
    h: float,
    latex: str,
    *,
    font_pt: float = 24.0,
    color: RGBColor = RGBColor(0xFF, 0xFF, 0xFF),
    align: PP_ALIGN = PP_ALIGN.CENTER,
    valign: MSO_ANCHOR = MSO_ANCHOR.MIDDLE,
    name: str = "omml_math_equation",
) -> Any:
    """
    Adds a PowerPoint textbox containing a 100% natively editable `<m:oMath>` equation
    wrapped in `<mc:AlternateContent>` (with clean Unicode fallback).
    """
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = tf.margin_right = Inches(0.06)
    tf.margin_top = tf.margin_bottom = Inches(0.04)

    p = tf.paragraphs[0]
    p.alignment = align

    color_hex = f"{color[0]:02X}{color[1]:02X}{color[2]:02X}"
    omath = latex_to_omml_element(latex, font_pt=font_pt, color_hex=color_hex)

    # Build <mc:AlternateContent> with <a14:m><m:oMathPara><m:oMath>...</m:oMath></m:oMathPara></a14:m>
    ac = etree.Element(f"{{{_MC_NS}}}AlternateContent", nsmap=_NSMAP)
    choice = etree.SubElement(ac, f"{{{_MC_NS}}}Choice", attrib={"Requires": "a14"})
    a14_m = etree.SubElement(choice, f"{{{_A14_NS}}}m")
    omath_para = etree.SubElement(a14_m, _m("oMathPara"))
    omath_para.append(omath)

    fallback = etree.SubElement(ac, f"{{{_MC_NS}}}Fallback")
    fb_r = etree.SubElement(fallback, _a("r"))
    fb_rpr = etree.SubElement(fb_r, _a("rPr"), attrib={"lang": "en-US", "sz": str(int(round(font_pt * 100))), "b": "1"})
    fb_sf = etree.SubElement(fb_rpr, _a("solidFill"))
    etree.SubElement(fb_sf, _a("srgbClr"), attrib={"val": color_hex})
    fb_t = etree.SubElement(fb_r, _a("t"))
    fb_t.text = latex_to_unicode_fallback(latex)

    p._p.append(ac)
    return tb
