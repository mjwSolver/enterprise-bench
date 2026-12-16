"""
Unit tests for Pillar D (Lecture Bench Native OMML Math)
and Pillar E (Headless XLSX Formula Audit + Native Word Track Changes Redlines).
"""

from __future__ import annotations

from pathlib import Path

import openpyxl
from docx import Document
from docx.oxml.ns import qn
from lxml import etree
from pptx import Presentation

from src.docx_engine.redline_generator import generate_docx_redline
from src.ppt_engine.lecture.compiler import compile_lecture_spec
from src.ppt_engine.lecture.omml_math import latex_to_omml_element, latex_to_unicode_fallback
from src.xlsx_engine.formula_auditor import audit_xlsx_formulas

_M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
_A14_NS = "http://schemas.microsoft.com/office/drawing/2010/main"


def test_pillar_d_omml_math_ast_and_lecture_compile(tmp_path: Path):
    latex = r"\text{MSE} = \frac{1}{N} \sum_{i=1}^{N} \left( y_i - \hat{y}_i \right)^2"
    omath = latex_to_omml_element(latex, font_pt=24.0, color_hex="#FFFFFF")
    assert omath.find(f".//{{{_M_NS}}}f") is not None       # fraction
    assert omath.find(f".//{{{_M_NS}}}nary") is not None    # sum
    assert omath.find(f".//{{{_M_NS}}}acc") is not None     # \hat{y}
    assert omath.find(f".//{{{_M_NS}}}sSup") is not None    # ^2
    assert "∑" in latex_to_unicode_fallback(latex)

    spec_yaml = tmp_path / "math_lecture.yaml"
    spec_yaml.write_text(
        r"""
title: "OMML Math Verification"
theme: blue_lecture
slides:
  - archetype: formula_and_cards
    tracker: "01 | LOSS FUNCTIONS"
    title: "Mean Squared Error Uses Native Editable OMML Math"
    formula_latex: '\text{MSE} = \frac{1}{N} \sum_{i=1}^{N} (y_i - \hat{y}_i)^2'
    cards:
      - eyebrow: "TERM 1"
        heading: "Residual Error"
        body: "Measures squared distance between observed and predicted targets."
      - eyebrow: "TERM 2"
        heading: "Normalization"
        body: "Dividing by N keeps gradients invariant to batch size."
""",
        encoding="utf-8",
    )
    out_pptx = tmp_path / "math_lecture.pptx"
    compiled_p, _ = compile_lecture_spec(spec_yaml, output_override=out_pptx, validate=False)
    prs = Presentation(compiled_p)
    slide = prs.slides[0]
    assert slide.element.find(f".//{{{_A14_NS}}}m") is not None
    assert slide.element.find(f".//{{{_M_NS}}}oMath") is not None


def test_pillar_e1_xlsx_formula_audit_errors_and_hardcoded_override(tmp_path: Path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Budget"
    ws["A1"], ws["B1"], ws["C1"] = "Item", "Cost", "Scaled"
    ws["A2"], ws["B2"], ws["C2"] = "Compute", 100, "=B2*1.1"
    ws["A3"], ws["B3"], ws["C3"] = "Storage", 200, 999  # Hardcoded override in formula column!
    ws["A4"], ws["B4"], ws["C4"] = "Network", 0, "=B4*1.1"
    ws["A5"], ws["B5"], ws["C5"] = "Ratio", 10, "=B5/B4"  # #DIV/0!
    ws["A6"], ws["B6"], ws["C6"] = "BadRef", 5, "=UNKNOWNFUNC(B6)"  # #NAME?
    xlsx_p = tmp_path / "budget_broken.xlsx"
    wb.save(xlsx_p)

    rep = audit_xlsx_formulas(xlsx_p, recalculate=True)
    assert rep.sheets_scanned == 1
    assert rep.formula_cells_scanned == 4
    codes = {f.code for f in rep.findings}
    assert "HARDCODED_OVERRIDE" in codes
    if rep.recalculated_via_libreoffice:
        assert "FORMULA_ERROR" in codes
        assert not rep.passed


def test_pillar_e2_native_word_redline_track_changes(tmp_path: Path):
    old_p = tmp_path / "contract_v1.docx"
    new_p = tmp_path / "contract_v2.docx"
    red_p = tmp_path / "contract_redline.docx"

    d1 = Document()
    d1.add_paragraph("1. Scope of Services")
    d1.add_paragraph("The delivery timeline is 12 weeks from kickoff.")
    d1.add_paragraph("Legacy clause to be removed completely.")
    d1.save(str(old_p))

    d2 = Document()
    d2.add_paragraph("1. Scope of Services")
    d2.add_paragraph("The delivery timeline is 16 weeks from kickoff with weekly milestones.")
    d2.add_paragraph("New data residency clause added for compliance.")
    d2.save(str(new_p))

    res = generate_docx_redline(old_p, new_p, output_path=red_p, author="Legal Review")
    assert res.paragraphs_unchanged == 1
    assert res.paragraphs_modified >= 1
    assert res.insertions_count >= 1
    assert res.deletions_count >= 1

    red_doc = Document(str(red_p))
    body = red_doc.element.body
    ins_els = body.findall(f".//{qn('w:ins')}")
    del_els = body.findall(f".//{qn('w:del')}")
    assert len(ins_els) >= 1
    assert len(del_els) >= 1
    assert red_doc.settings.element.find(qn("w:trackRevisions")) is not None
