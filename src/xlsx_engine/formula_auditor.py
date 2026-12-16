"""
Headless XLSX Formula Recalculation & Error Auditor (Pillar E1)
===============================================================
Recalculates Excel workbooks headlessly via LibreOffice Calc (in an isolated temp
directory so the source workbook is never modified) and sweeps every worksheet for:
  1. Formula evaluation errors (#REF!, #DIV/0!, #VALUE!, #NAME?, #N/A, #NUM!, #NULL!, Err:*)
  2. Uncached / unevaluated formula cells
  3. Hardcoded numeric overrides sitting inside formula-driven columns
"""

from __future__ import annotations

import shutil
import subprocess
import tempfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple, Union

import openpyxl

_EXCEL_ERROR_TOKENS = (
    "#REF!",
    "#DIV/0!",
    "#VALUE!",
    "#NAME?",
    "#N/A",
    "#NUM!",
    "#NULL!",
)


@dataclass
class FormulaFinding:
    """One formula error or integrity warning inside an Excel workbook."""

    sheet: str
    cell: str
    code: str  # FORMULA_ERROR | HARDCODED_OVERRIDE | UNCACHED_FORMULA
    severity: str  # CRITICAL | WARNING
    formula: str
    evaluated_value: str
    message: str


@dataclass
class FormulaAuditReport:
    """Aggregated formula recalculation & error audit report."""

    xlsx_path: Path
    sheets_scanned: int = 0
    formula_cells_scanned: int = 0
    recalculated_via_libreoffice: bool = False
    findings: List[FormulaFinding] = field(default_factory=list)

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
            "xlsx_path": str(self.xlsx_path),
            "sheets_scanned": self.sheets_scanned,
            "formula_cells_scanned": self.formula_cells_scanned,
            "recalculated_via_libreoffice": self.recalculated_via_libreoffice,
            "passed": self.passed,
            "critical_count": self.critical_count,
            "warning_count": self.warning_count,
            "findings": [
                {
                    "sheet": f.sheet,
                    "cell": f.cell,
                    "code": f.code,
                    "severity": f.severity,
                    "formula": f.formula,
                    "evaluated_value": f.evaluated_value,
                    "message": f.message,
                }
                for f in self.findings
            ],
        }


def _is_excel_error(val: Any) -> bool:
    if not isinstance(val, str):
        return False
    s = val.strip()
    return s in _EXCEL_ERROR_TOKENS or s.startswith("Err:")


def _recalculate_with_libreoffice(xlsx_path: Path, out_dir: Path) -> Optional[Path]:
    """Runs headless LibreOffice Calc to evaluate all formulas into a temp copy."""
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        return None
    res = subprocess.run(
        [soffice, "--headless", "--convert-to", "xlsx", "--outdir", str(out_dir), str(xlsx_path)],
        capture_output=True,
        text=True,
        timeout=90,
        check=False,
    )
    if res.returncode != 0:
        return None
    candidate = out_dir / xlsx_path.name
    if candidate.exists():
        return candidate
    matches = list(out_dir.glob("*.xlsx"))
    return matches[0] if matches else None


def audit_xlsx_formulas(
    xlsx_path: Union[str, Path],
    *,
    recalculate: bool = True,
    detect_hardcoded_overrides: bool = True,
) -> FormulaAuditReport:
    """Audits an Excel workbook for formula evaluation errors and hardcoded column overrides."""
    src_p = Path(xlsx_path)
    if not src_p.exists():
        raise FileNotFoundError(f"Workbook not found: {src_p}")

    report = FormulaAuditReport(xlsx_path=src_p)

    with tempfile.TemporaryDirectory(prefix="bench_xlsx_audit_") as tmp_dir:
        eval_path = src_p
        if recalculate:
            recalc_p = _recalculate_with_libreoffice(src_p, Path(tmp_dir))
            if recalc_p is not None:
                eval_path = recalc_p
                report.recalculated_via_libreoffice = True

        wb_formulas = openpyxl.load_workbook(src_p, data_only=False)
        wb_values = openpyxl.load_workbook(eval_path, data_only=True)

        try:
            report.sheets_scanned = len(wb_formulas.sheetnames)
            for sheet_name in wb_formulas.sheetnames:
                ws_f = wb_formulas[sheet_name]
                ws_v = wb_values[sheet_name] if sheet_name in wb_values.sheetnames else ws_f

                col_formula_rows: Dict[int, List[int]] = {}
                col_numeric_rows: Dict[int, List[Tuple[int, str, Any]]] = {}

                for row in ws_f.iter_rows():
                    for cell in row:
                        raw_val = cell.value
                        coord = cell.coordinate
                        eval_val = ws_v[coord].value

                        is_formula = isinstance(raw_val, str) and raw_val.startswith("=")
                        if is_formula:
                            report.formula_cells_scanned += 1
                            col_formula_rows.setdefault(cell.column, []).append(cell.row)

                            if _is_excel_error(eval_val):
                                report.findings.append(
                                    FormulaFinding(
                                        sheet=sheet_name,
                                        cell=coord,
                                        code="FORMULA_ERROR",
                                        severity="CRITICAL",
                                        formula=raw_val,
                                        evaluated_value=str(eval_val),
                                        message=f"{sheet_name}!{coord} evaluates to {eval_val} (formula: {raw_val}).",
                                    )
                                )
                            elif eval_val is None:
                                report.findings.append(
                                    FormulaFinding(
                                        sheet=sheet_name,
                                        cell=coord,
                                        code="UNCACHED_FORMULA",
                                        severity="WARNING",
                                        formula=raw_val,
                                        evaluated_value="None",
                                        message=f"{sheet_name}!{coord} has no cached evaluated value (formula: {raw_val}).",
                                    )
                                )
                        else:
                            if _is_excel_error(raw_val) or _is_excel_error(eval_val):
                                err_str = str(eval_val if _is_excel_error(eval_val) else raw_val)
                                report.findings.append(
                                    FormulaFinding(
                                        sheet=sheet_name,
                                        cell=coord,
                                        code="FORMULA_ERROR",
                                        severity="CRITICAL",
                                        formula=str(raw_val or ""),
                                        evaluated_value=err_str,
                                        message=f"{sheet_name}!{coord} contains literal Excel error '{err_str}'.",
                                    )
                                )
                            elif isinstance(raw_val, (int, float)) and not isinstance(raw_val, bool):
                                col_numeric_rows.setdefault(cell.column, []).append((cell.row, coord, raw_val))

                # Detect hardcoded numeric overrides sandwiched inside formula-driven columns
                if detect_hardcoded_overrides:
                    for col_idx, f_rows in col_formula_rows.items():
                        if len(f_rows) < 3:
                            continue
                        lo_r, hi_r = min(f_rows), max(f_rows)
                        for r_idx, coord, num_val in col_numeric_rows.get(col_idx, []):
                            if lo_r < r_idx < hi_r:
                                report.findings.append(
                                    FormulaFinding(
                                        sheet=sheet_name,
                                        cell=coord,
                                        code="HARDCODED_OVERRIDE",
                                        severity="WARNING",
                                        formula=str(num_val),
                                        evaluated_value=str(num_val),
                                        message=(
                                            f"{sheet_name}!{coord} has hardcoded number {num_val} inside a "
                                            f"formula column (rows {lo_r}..{hi_r} contain {len(f_rows)} formulas)."
                                        ),
                                    )
                                )
        finally:
            wb_formulas.close()
            wb_values.close()

    return report
