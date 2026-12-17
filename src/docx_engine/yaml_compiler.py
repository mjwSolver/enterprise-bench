"""
src/docx_engine/yaml_compiler.py
================================
Hardened Unified Declarative YAML-to-DOCX Compiler.

Compiles lightweight, Git-tracked `.yaml` blueprints into audit-ready Microsoft
Word (`.docx`) deliverables across any corporate archetype:
  - `legal_bast`: Official BAST milestone handover certificate (2-gate or 4-tranche)
  - `legal_nda`: Formal Mutual Non-Disclosure Agreement with `PASAL`/Article clauses
  - `legal_summary`: Executive 1-page / multi-page legal briefing
  - `test_plan`: Unit Testing & UAT Plan/Execution Report with status badges & evidence refs
  - `technical_spec`: Technical Architecture / HLD / LLD / Review Memo

Security & Quality Hardening:
  - Fail-closed path traversal guard (`is_relative_to`) on `figure.path`,
    `figure.diagram_ref`, and `markdown_file`.
  - Automatic `.svg` rasterization to high-DPI PNG via `rsvg-convert` with
    deterministic temporary file cleanup.
  - Live `diagram_ref` (`diagram_v2` YAML -> SVG -> PNG) and `mermaid` rendering.
  - Full Markdown delegation (`SpecCompiler.parse_markdown_content`) for
    `markdown_file` includes (tables, fenced code blocks, alerts, Mermaid).
  - Locale-driven legal labels (`id`, `en`, `bilingual`) and clean
    `doc.core_properties` stamping (zero `python-docx` default metadata leaks).
"""

from __future__ import annotations

import shutil
import subprocess
import tempfile
from pathlib import Path
from typing import Dict, List, Optional, Tuple, Union

import docx
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
import yaml

from src.core.config import OUTPUT_DIR
from src.core.slug_registry import EngagementContext
from src.core.theme import EnterpriseTheme, parse_hex
from src.docx_engine.spec_compiler import SpecCompiler, SpecMetadata
from src.docx_engine.table_engine import (
    make_row_header,
    prevent_row_split,
    set_cell_background,
    set_cell_margins,
    style_table,
)
from src.docx_engine.yaml_schemas import (
    ClauseItem,
    FigureRef,
    LocaleMode,
    PartyInfo,
    SectionBlock,
    SignatureBlockSpec,
    TestCaseRow,
    YamlDocumentSpec,
)

_STATUS_BADGES: Dict[str, Tuple[str, RGBColor]] = {
    "PASSED": ("DCFCE7", RGBColor(21, 128, 61)),
    "PASS": ("DCFCE7", RGBColor(21, 128, 61)),
    "APPROVED": ("DCFCE7", RGBColor(21, 128, 61)),
    "DONE": ("DCFCE7", RGBColor(21, 128, 61)),
    "FAILED": ("FEE2E2", RGBColor(185, 28, 28)),
    "FAIL": ("FEE2E2", RGBColor(185, 28, 28)),
    "REJECTED": ("FEE2E2", RGBColor(185, 28, 28)),
    "PENDING": ("FEF3C7", RGBColor(180, 83, 9)),
    "IN PROGRESS": ("FEF3C7", RGBColor(180, 83, 9)),
    "DRAFT": ("FEF3C7", RGBColor(180, 83, 9)),
    "BLOCKED": ("F3E8FF", RGBColor(107, 33, 168)),
}

_CALLOUT_STYLES: Dict[str, Tuple[str, str]] = {
    "NOTE": ("EFF6FF", "2563EB"),
    "IMPORTANT": ("F5F3FF", "7C3AED"),
    "WARNING": ("FFFBEB", "D97706"),
    "TIP": ("ECFDF5", "059669"),
}

_LOCALE_LABELS: Dict[LocaleMode, Dict[str, str]] = {
    "id": {
        "project": "Pekerjaan",
        "order": "No. Order",
        "contract": "No. Kontrak / PKS",
        "bast": "No. BAST",
        "name": "Nama",
        "title": "Jabatan",
        "address": "Alamat",
        "acting_for": "Bertindak untuk dan atas nama {company}, selanjutnya disebut ",
        "ref": "Nomor",
        "empty_cases": "Belum ada skenario pengujian yang didefinisikan.",
    },
    "en": {
        "project": "Project",
        "order": "Purchase Order No.",
        "contract": "Contract / MSA No.",
        "bast": "Handover Certificate No.",
        "name": "Name",
        "title": "Title",
        "address": "Address",
        "acting_for": "Acting for and on behalf of {company}, hereinafter referred to as ",
        "ref": "Reference No.",
        "empty_cases": "No test cases defined.",
    },
    "bilingual": {
        "project": "Pekerjaan / Project",
        "order": "No. Order / PO",
        "contract": "No. Kontrak / PKS",
        "bast": "No. BAST",
        "name": "Nama / Name",
        "title": "Jabatan / Title",
        "address": "Alamat / Address",
        "acting_for": "Bertindak untuk dan atas nama {company}, selanjutnya disebut ",
        "ref": "Nomor / Ref",
        "empty_cases": "No test cases defined / Belum ada skenario pengujian.",
    },
}


def _set_cell_borders(
    cell,
    top: Optional[Tuple[str, str, str]] = None,
    bottom: Optional[Tuple[str, str, str]] = None,
    left: Optional[Tuple[str, str, str]] = None,
    right: Optional[Tuple[str, str, str]] = None,
) -> None:
    """Apply explicit OpenXML borders to a table cell."""
    tc_pr = cell._tc.get_or_add_tcPr()
    existing = tc_pr.find(qn("w:tcBorders"))
    if existing is not None:
        tc_pr.remove(existing)
    borders = OxmlElement("w:tcBorders")
    for side, spec in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        if spec is None:
            continue
        val, sz, color = spec
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), val)
        el.set(qn("w:sz"), sz)
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color.lstrip("#"))
        borders.append(el)
    tc_pr.append(borders)


def _set_table_borderless(table) -> None:
    """Strip all visible borders from a layout table (e.g., signature grids)."""
    tbl_pr = table._tbl.tblPr
    existing = tbl_pr.find(qn("w:tblBorders"))
    if existing is not None:
        tbl_pr.remove(existing)
    tbl_pr.append(
        parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            '<w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '<w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            "</w:tblBorders>"
        )
    )


def _add_page_number_field(paragraph) -> None:
    """Append native Word PAGE field to a footer paragraph."""
    run = paragraph.add_run()
    run._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>'))
    run._r.append(parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve"> PAGE </w:instrText>'))
    run._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="separate"/>'))
    run._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>'))


def _rasterize_svg_to_png(svg_path: Path, png_out: Path) -> Path:
    """Rasterize an SVG asset to high-DPI PNG via rsvg-convert (fail loud if absent)."""
    rsvg = shutil.which("rsvg-convert")
    if not rsvg:
        raise RuntimeError(
            f"Cannot embed SVG '{svg_path.name}': 'rsvg-convert' is not installed on PATH."
        )
    res = subprocess.run(
        [rsvg, "-z", "2", "-o", str(png_out), str(svg_path)],
        capture_output=True,
        text=True,
    )
    if res.returncode != 0 or not png_out.exists():
        raise RuntimeError(f"SVG rasterization failed for '{svg_path}': {res.stderr.strip()}")
    return png_out


class YamlDocumentCompiler:
    """Hardened declarative YAML-to-DOCX compiler supporting all enterprise document archetypes."""

    def __init__(
        self,
        spec: YamlDocumentSpec,
        base_dir: Path,
        theme_override: Optional[Union[str, EnterpriseTheme]] = None,
        engagement_context: Optional[EngagementContext] = None,
        strict_figures: bool = False,
        assets_root: Optional[Path] = None,
    ) -> None:
        self.spec = spec
        self.base_dir = base_dir.resolve()
        self.assets_root = assets_root.resolve() if assets_root else self.base_dir
        self.engagement_context = engagement_context
        self.strict_figures = strict_figures
        self._labels = _LOCALE_LABELS[spec.locale]

        theme_arg = theme_override or spec.theme or "metrodata"
        self.theme: EnterpriseTheme = (
            theme_arg
            if isinstance(theme_arg, EnterpriseTheme)
            else EnterpriseTheme.from_yaml(theme_arg)
        )
        self._hex_primary = self.theme.accent_primary
        self._hex_accent = self.theme.accent_secondary
        self._rgb_primary = RGBColor(*parse_hex(self._hex_primary))
        self._rgb_accent = RGBColor(*parse_hex(self._hex_accent))
        self._rgb_accent_sec = RGBColor(*parse_hex(self._hex_accent))
        self._rgb_text = RGBColor(*parse_hex(self.theme.text_primary))
        self._rgb_muted = RGBColor(*parse_hex(self.theme.text_secondary))
        self.missing_figures: List[str] = []

        self.doc = docx.Document()
        self._configure_page_and_styles()
        self._stamp_core_properties()

    def _t(self, value: Optional[str]) -> str:
        """Apply optional engagement slug substitution to any string."""
        if not value:
            return ""
        if self.engagement_context is not None:
            res = value
            for slug, repl in self.engagement_context.to_slug_replacement_dict().items():
                res = res.replace(slug, repl)
            return res
        return value

    def _resolve_safe_path(self, raw_path: str) -> Path:
        """Fail-closed path traversal defense: restrict external references to base_dir / assets_root."""
        p = Path(raw_path)
        if p.is_absolute():
            candidate = p.resolve()
        else:
            candidate = (self.base_dir / p).resolve()

        allowed_roots = {self.base_dir, self.assets_root}
        if not any(candidate.is_relative_to(root) for root in allowed_roots):
            raise ValueError(
                f"Path traversal blocked: '{raw_path}' resolves outside allowed root(s) "
                f"({', '.join(str(r) for r in sorted(allowed_roots))})"
            )
        return candidate

    def _stamp_core_properties(self) -> None:
        """Stamp clean OpenXML core properties so default 'python-docx' metadata never leaks."""
        meta = self.spec.metadata
        cp = self.doc.core_properties
        cp.title = self._t(meta.title)
        cp.subject = self._t(meta.subtitle or self.spec.doc_type)
        cp.author = self._t(meta.author)
        cp.last_modified_by = self._t(meta.author)
        cp.comments = f"Compiled declaratively by Enterprise Workbench ({self.spec.doc_type})"

    def _configure_page_and_styles(self) -> None:
        """Configure A4 margins, corporate font styles, and running header/footer."""
        sec = self.doc.sections[0]
        sec.page_width = Inches(8.27)
        sec.page_height = Inches(11.69)
        margin = Inches(0.85) if self.spec.doc_type in ("legal_bast", "legal_nda") else Inches(0.75)
        sec.top_margin = margin
        sec.bottom_margin = margin
        sec.left_margin = margin
        sec.right_margin = margin
        sec.different_first_page_header_footer = self.spec.doc_type in (
            "test_plan",
            "technical_spec",
            "legal_nda",
        )

        font_body = getattr(self.theme, "font_body", None) or "Calibri"
        font_heading = getattr(self.theme, "font_heading", None) or font_body
        normal = self.doc.styles["Normal"]
        normal.font.name = font_body
        normal.font.size = Pt(10)
        normal.font.color.rgb = self._rgb_text
        normal.paragraph_format.space_after = Pt(5)
        normal.paragraph_format.line_spacing = 1.15

        heading_specs = [
            ("Heading 1", 14, self._rgb_primary, 12, 5),
            ("Heading 2", 12, self._rgb_accent_sec, 10, 4),
            ("Heading 3", 10.5, self._rgb_primary, 8, 3),
            ("Heading 4", 10, self._rgb_muted, 6, 2),
        ]
        for name, size, color, sb, sa in heading_specs:
            st = self.doc.styles[name]
            st.font.name = font_heading
            st.font.size = Pt(size)
            st.font.bold = True
            st.font.color.rgb = color
            st.paragraph_format.space_before = Pt(sb)
            st.paragraph_format.space_after = Pt(sa)
            st.paragraph_format.keep_with_next = True

        meta = self.spec.metadata
        hdr_p = sec.header.paragraphs[0]
        hdr_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hdr_txt = self._t(
            meta.header_text
            or f"{meta.title}  |  {meta.document_id or meta.bast_number or meta.contract_number or meta.version}"
        )
        r_h = hdr_p.add_run(hdr_txt)
        r_h.font.size = Pt(8)
        r_h.font.color.rgb = self._rgb_muted

        ftr_p = sec.footer.paragraphs[0]
        ftr_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        ftr_txt = self._t(meta.footer_text or f"{meta.classification}  —  Page ")
        r_f = ftr_p.add_run(ftr_txt)
        r_f.font.size = Pt(8)
        r_f.font.color.rgb = self._rgb_muted
        _add_page_number_field(ftr_p)

    def _get_spec_compiler_delegate(self) -> SpecCompiler:
        """Create a SpecCompiler bound to `self.doc` for rich Markdown & Mermaid blocks."""
        meta = self.spec.metadata
        sm = SpecMetadata(
            title=self._t(meta.title),
            subtitle=self._t(meta.subtitle or ""),
            client=self._t(meta.client),
            vendor=self._t(meta.vendor),
            version=meta.version,
            date=self._t(meta.date),
            status=self._t(meta.status),
        )
        delegate = SpecCompiler(theme=self.theme, metadata=sm, base_dir=self.base_dir)
        delegate.doc = self.doc
        return delegate

    # ------------------------------------------------------------------
    # Archetype Header / Cover Renderers
    # ------------------------------------------------------------------

    def _render_archetype_chrome(self) -> None:
        dt = self.spec.doc_type
        if dt == "legal_bast":
            self._render_legal_bast_header()
        elif dt == "legal_summary":
            self._render_legal_summary_banner()
        elif dt == "legal_nda":
            self._render_legal_contract_cover()
        else:
            self._render_structured_cover()

    def _render_legal_bast_header(self) -> None:
        meta = self.spec.metadata
        p_title = self.doc.add_paragraph()
        p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_title.paragraph_format.space_after = Pt(2)
        r = p_title.add_run(self._t(meta.title).upper())
        r.bold = True
        r.font.size = Pt(15)
        r.font.color.rgb = self._rgb_primary

        if meta.subtitle:
            p_sub = self.doc.add_paragraph()
            p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_sub.paragraph_format.space_after = Pt(6)
            rs = p_sub.add_run(self._t(meta.subtitle))
            rs.font.size = Pt(10.5)
            rs.font.color.rgb = self._rgb_muted

        rule_tbl = self.doc.add_table(rows=1, cols=1)
        rule_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        c = rule_tbl.cell(0, 0)
        c.text = ""
        _set_cell_borders(c, bottom=("single", "12", self._hex_primary))

        kv_items: List[Tuple[str, str]] = []
        if meta.project:
            kv_items.append((self._labels["project"], self._t(meta.project)))
        if meta.order_number:
            kv_items.append((self._labels["order"], self._t(meta.order_number)))
        if meta.contract_number:
            kv_items.append((self._labels["contract"], self._t(meta.contract_number)))
        if meta.bast_number:
            kv_items.append((self._labels["bast"], self._t(meta.bast_number)))
        for k, v in meta.document_control.items():
            kv_items.append((k, self._t(v)))

        if kv_items:
            self.doc.add_paragraph().paragraph_format.space_after = Pt(2)
            tbl = self.doc.add_table(rows=len(kv_items), cols=2)
            tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
            _set_table_borderless(tbl)
            for idx, (k, v) in enumerate(kv_items):
                row = tbl.rows[idx]
                prevent_row_split(row)
                c0, c1 = row.cells[0], row.cells[1]
                c0.width = Inches(2.0)
                c1.width = Inches(4.5)
                set_cell_margins(c0, top=30, bottom=30, left=40, right=40)
                set_cell_margins(c1, top=30, bottom=30, left=40, right=40)
                p0 = c0.paragraphs[0]
                p0.paragraph_format.space_after = Pt(0)
                rk = p0.add_run(k)
                rk.bold = True
                rk.font.size = Pt(9.5)
                p1 = c1.paragraphs[0]
                p1.paragraph_format.space_after = Pt(0)
                rv = p1.add_run(f":  {v}")
                rv.font.size = Pt(9.5)
            self.doc.add_paragraph().paragraph_format.space_after = Pt(4)

    def _render_legal_summary_banner(self) -> None:
        meta = self.spec.metadata
        tbl = self.doc.add_table(rows=1, cols=1)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        cell = tbl.cell(0, 0)
        set_cell_background(cell, self._hex_primary.lstrip("#"))
        set_cell_margins(cell, top=140, bottom=140, left=180, right=180)
        p = cell.paragraphs[0]
        p.paragraph_format.space_after = Pt(3)
        if meta.category_banner:
            rb = p.add_run(self._t(meta.category_banner).upper() + "\n")
            rb.font.size = Pt(8.5)
            rb.bold = True
            rb.font.color.rgb = RGBColor(203, 213, 225)
        rt = p.add_run(self._t(meta.title))
        rt.font.size = Pt(15)
        rt.bold = True
        rt.font.color.rgb = RGBColor(255, 255, 255)
        if meta.subtitle:
            p2 = cell.add_paragraph()
            p2.paragraph_format.space_after = Pt(0)
            rs = p2.add_run(self._t(meta.subtitle))
            rs.font.size = Pt(9.5)
            rs.font.color.rgb = RGBColor(226, 232, 240)
        self.doc.add_paragraph().paragraph_format.space_after = Pt(4)

    def _render_legal_contract_cover(self) -> None:
        meta = self.spec.metadata
        p_cat = self.doc.add_paragraph()
        p_cat.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_cat.paragraph_format.space_before = Pt(12)
        p_cat.paragraph_format.space_after = Pt(4)
        rc = p_cat.add_run(self._t(meta.category_banner or "CONFIDENTIAL LEGAL AGREEMENT").upper())
        rc.font.size = Pt(9)
        rc.bold = True
        rc.font.color.rgb = self._rgb_accent

        p_t = self.doc.add_paragraph()
        p_t.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_t.paragraph_format.space_after = Pt(4)
        rt = p_t.add_run(self._t(meta.title).upper())
        rt.font.size = Pt(16)
        rt.bold = True
        rt.font.color.rgb = self._rgb_primary

        if meta.contract_number or meta.document_id:
            p_no = self.doc.add_paragraph()
            p_no.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_no.paragraph_format.space_after = Pt(8)
            rn = p_no.add_run(
                f"{self._labels['ref']}: {self._t(meta.contract_number or meta.document_id)}"
            )
            rn.font.size = Pt(10)
            rn.bold = True
            rn.font.color.rgb = self._rgb_muted

        if meta.subtitle:
            p_sub = self.doc.add_paragraph()
            p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_sub.paragraph_format.space_after = Pt(10)
            rs = p_sub.add_run(self._t(meta.subtitle))
            rs.font.size = Pt(10)
            rs.italic = True
            rs.font.color.rgb = self._rgb_muted

    def _render_structured_cover(self) -> None:
        meta = self.spec.metadata
        bar = self.doc.add_table(rows=1, cols=2)
        bar.alignment = WD_TABLE_ALIGNMENT.CENTER
        _set_table_borderless(bar)
        set_cell_background(bar.cell(0, 0), self._hex_primary.lstrip("#"))
        set_cell_background(bar.cell(0, 1), self._hex_accent.lstrip("#"))
        bar.cell(0, 0).width = Inches(4.8)
        bar.cell(0, 1).width = Inches(1.9)
        set_cell_margins(bar.cell(0, 0), top=40, bottom=40, left=0, right=0)
        set_cell_margins(bar.cell(0, 1), top=40, bottom=40, left=0, right=0)

        p_sp = self.doc.add_paragraph()
        p_sp.paragraph_format.space_before = Pt(28)
        p_sp.paragraph_format.space_after = Pt(4)
        if meta.category_banner:
            rb = p_sp.add_run(self._t(meta.category_banner).upper())
            rb.font.size = Pt(9.5)
            rb.bold = True
            rb.font.color.rgb = self._rgb_accent

        p_title = self.doc.add_paragraph()
        p_title.paragraph_format.space_after = Pt(6)
        rt = p_title.add_run(self._t(meta.title))
        rt.font.size = Pt(22)
        rt.bold = True
        rt.font.color.rgb = self._rgb_primary

        if meta.subtitle:
            p_sub = self.doc.add_paragraph()
            p_sub.paragraph_format.space_after = Pt(16)
            rs = p_sub.add_run(self._t(meta.subtitle))
            rs.font.size = Pt(12)
            rs.font.color.rgb = self._rgb_muted

        prep_rows = {
            "Client": self._t(meta.client),
            "Vendor / Delivery Team": self._t(meta.vendor),
            "Document ID": self._t(meta.document_id or "TBD"),
            "Version / Status": f"v{meta.version}  ({self._t(meta.status)})",
            "Author": self._t(meta.author),
            "Date": self._t(meta.date),
            "Classification": self._t(meta.classification),
        }
        self._render_kv_table(prep_rows, title=None)

        if meta.document_control:
            self.doc.add_paragraph().paragraph_format.space_after = Pt(4)
            self._render_kv_table(meta.document_control, title="DOCUMENT CONTROL")

        if meta.version_history:
            self.doc.add_paragraph().paragraph_format.space_after = Pt(4)
            headers = ["Version", "Date", "Author", "Description"]
            rows = [
                [e.version, self._t(e.date), self._t(e.author), self._t(e.description)]
                for e in meta.version_history
            ]
            self._render_styled_table(headers, rows, title="VERSION HISTORY")

        self.doc.add_page_break()

    # ------------------------------------------------------------------
    # Composable Block Renderers
    # ------------------------------------------------------------------

    def _render_block(self, block: SectionBlock) -> None:
        t = block.type
        if t == "heading":
            self.doc.add_heading(self._t(block.title or block.text), level=block.level)
        elif t == "paragraph":
            if block.title:
                self.doc.add_heading(self._t(block.title), level=block.level)
            p = self.doc.add_paragraph(self._t(block.text))
            p.paragraph_format.space_after = Pt(5)
        elif t == "bullets":
            if block.title:
                self.doc.add_heading(self._t(block.title), level=block.level)
            for item in block.items:
                p = self.doc.add_paragraph(self._t(item), style="List Bullet")
                p.paragraph_format.space_after = Pt(2)
        elif t == "numbered_list":
            if block.title:
                self.doc.add_heading(self._t(block.title), level=block.level)
            for item in block.items:
                p = self.doc.add_paragraph(self._t(item), style="List Number")
                p.paragraph_format.space_after = Pt(2)
        elif t == "callout":
            self._render_callout(block.kind, block.title, block.text or "")
        elif t == "kv_table":
            self._render_kv_table(block.kv, title=block.title)
        elif t == "table":
            self._render_styled_table(block.headers, block.rows, title=block.title)
        elif t == "test_cases":
            self._render_test_cases(block.test_cases, title=block.title)
        elif t == "figure":
            if block.figure:
                self._render_figure(block.figure, title=block.title)
        elif t == "mermaid":
            self._render_mermaid_block(block.code or "", block.caption or block.title or "Diagram", title=block.title)
        elif t == "parties":
            self._render_parties(block.parties, recital_intro=block.recital_intro, title=block.title)
        elif t == "clauses":
            self._render_clauses(block.clauses, title=block.title)
        elif t == "signatures":
            if block.signatures:
                self._render_signatures(block.signatures)
        elif t == "page_break":
            self.doc.add_page_break()
        elif t == "markdown_file":
            self._render_markdown_include(block.file, title=block.title)

    def _render_callout(self, kind: str, title: Optional[str], text: str) -> None:
        bg_hex, accent_hex = _CALLOUT_STYLES.get(
            kind.upper(), ("F1F5F9", self._hex_primary.lstrip("#"))
        )
        tbl = self.doc.add_table(rows=1, cols=1)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        cell = tbl.cell(0, 0)
        set_cell_background(cell, bg_hex)
        set_cell_margins(cell, top=90, bottom=90, left=140, right=120)
        _set_cell_borders(
            cell,
            left=("single", "24", accent_hex),
            top=("single", "4", "E2E8F0"),
            bottom=("single", "4", "E2E8F0"),
            right=("single", "4", "E2E8F0"),
        )
        p = cell.paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        r_lbl = p.add_run(f"{self._t(title or kind.upper())}: ")
        r_lbl.bold = True
        r_lbl.font.size = Pt(9.5)
        r_lbl.font.color.rgb = RGBColor(*parse_hex(accent_hex))
        r_body = p.add_run(self._t(text))
        r_body.font.size = Pt(9.5)
        self.doc.add_paragraph().paragraph_format.space_after = Pt(2)

    def _render_kv_table(self, kv: Dict[str, str], title: Optional[str] = None) -> None:
        if title:
            self.doc.add_heading(self._t(title), level=2)
        if not kv:
            return
        tbl = self.doc.add_table(rows=len(kv), cols=2)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        for idx, (k, v) in enumerate(kv.items()):
            row = tbl.rows[idx]
            prevent_row_split(row)
            c0, c1 = row.cells[0], row.cells[1]
            c0.width = Inches(2.2)
            c1.width = Inches(4.5)
            set_cell_background(c0, "F1F5F9")
            set_cell_margins(c0, top=55, bottom=55, left=90, right=90)
            set_cell_margins(c1, top=55, bottom=55, left=90, right=90)
            for cell in (c0, c1):
                _set_cell_borders(
                    cell,
                    top=("single", "4", "CBD5E1"),
                    bottom=("single", "4", "CBD5E1"),
                    left=("single", "4", "CBD5E1"),
                    right=("single", "4", "CBD5E1"),
                )
            p0 = c0.paragraphs[0]
            p0.paragraph_format.space_after = Pt(0)
            rk = p0.add_run(self._t(k))
            rk.bold = True
            rk.font.size = Pt(9)
            p1 = c1.paragraphs[0]
            p1.paragraph_format.space_after = Pt(0)
            rv = p1.add_run(self._t(v))
            rv.font.size = Pt(9)
        self.doc.add_paragraph().paragraph_format.space_after = Pt(3)

    def _render_styled_table(
        self, headers: List[str], rows: List[List[str]], title: Optional[str] = None
    ) -> None:
        if title:
            self.doc.add_heading(self._t(title), level=2)
        if not headers:
            return
        tbl = self.doc.add_table(rows=len(rows) + 1, cols=len(headers))
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        for ci, h in enumerate(headers):
            tbl.rows[0].cells[ci].text = self._t(str(h) if h is not None else "")
        for ri, row_vals in enumerate(rows):
            for ci in range(len(headers)):
                raw_v = row_vals[ci] if ci < len(row_vals) else ""
                val = self._t(str(raw_v) if raw_v is not None else "")
                tbl.rows[ri + 1].cells[ci].text = val
        style_table(
            tbl,
            header_bg=self._hex_primary.lstrip("#"),
            header_text_color="#FFFFFF",
        )
        for ri in range(1, len(tbl.rows)):
            row = tbl.rows[ri]
            prevent_row_split(row)
            for cell in row.cells:
                key = cell.text.strip().upper()
                if key in _STATUS_BADGES:
                    bg, rgb = _STATUS_BADGES[key]
                    set_cell_background(cell, bg)
                    for p in cell.paragraphs:
                        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        for r in p.runs:
                            r.bold = True
                            r.font.color.rgb = rgb
        make_row_header(tbl.rows[0])
        self.doc.add_paragraph().paragraph_format.space_after = Pt(4)

    def _render_test_cases(self, cases: List[TestCaseRow], title: Optional[str] = None) -> None:
        """Render a Unit Test / SIT / UAT execution matrix (guards empty lists)."""
        if not cases:
            if title:
                self.doc.add_heading(self._t(title), level=2)
            p = self.doc.add_paragraph()
            r = p.add_run(self._labels["empty_cases"])
            r.italic = True
            r.font.color.rgb = self._rgb_muted
            return

        has_steps = any(c.steps for c in cases)
        has_actual = any(c.actual for c in cases)
        headers = ["ID", "Area", "Scenario / Target"]
        if has_steps:
            headers.append("Steps")
        headers.append("Expected Result")
        if has_actual:
            headers.append("Actual Result")
        headers.extend(["Status", "Evidence Ref"])

        rows: List[List[str]] = []
        for c in cases:
            r = [c.id, c.area, c.scenario]
            if has_steps:
                r.append(c.steps or "-")
            r.append(c.expected)
            if has_actual:
                r.append(c.actual or "-")
            r.extend([c.status.upper(), c.evidence or "-"])
            rows.append(r)

        self._render_styled_table(headers, rows, title=title)

    def _compile_diagram_ref_to_png(self, diag_yaml: Path, out_png: Path) -> Path:
        """Compile a declarative diagram_v2 .yaml spec to PNG via SVG + rsvg-convert."""
        from src.ppt_engine.diagram_v2.models import DiagramSpec
        from src.ppt_engine.diagram_v2.svg_compiler import compile_diagram_to_svg

        raw = yaml.safe_load(diag_yaml.read_text(encoding="utf-8"))
        dspec = DiagramSpec.model_validate(raw)
        tmp_svg = out_png.with_suffix(".svg")
        compile_diagram_to_svg(dspec, tmp_svg)
        try:
            return _rasterize_svg_to_png(tmp_svg, out_png)
        finally:
            if tmp_svg.exists():
                tmp_svg.unlink()

    def _render_figure(self, fig: FigureRef, title: Optional[str] = None) -> None:
        """Embed referenced raster/SVG/diagram_v2 asset, or render placeholder if absent."""
        if title:
            self.doc.add_heading(self._t(title), level=3)

        source_label = fig.diagram_ref or fig.path or ""
        resolved = self._resolve_safe_path(source_label)

        if resolved.exists() and resolved.is_file():
            with tempfile.TemporaryDirectory() as td:
                embed_path = resolved
                if fig.diagram_ref:
                    embed_path = self._compile_diagram_ref_to_png(
                        resolved, Path(td) / "diagram.png"
                    )
                elif resolved.suffix.lower() == ".svg":
                    embed_path = _rasterize_svg_to_png(resolved, Path(td) / "raster.png")

                p_img = self.doc.add_paragraph()
                p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p_img.paragraph_format.space_after = Pt(3)
                p_img.add_run().add_picture(str(embed_path), width=Inches(fig.width_inches))
        else:
            self.missing_figures.append(source_label)
            if self.strict_figures:
                raise FileNotFoundError(f"Referenced figure not found: {resolved}")
            tbl = self.doc.add_table(rows=1, cols=1)
            tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
            cell = tbl.cell(0, 0)
            set_cell_background(cell, "F8FAFC")
            set_cell_margins(cell, top=180, bottom=180, left=160, right=160)
            _set_cell_borders(
                cell,
                top=("dashed", "8", "94A3B8"),
                bottom=("dashed", "8", "94A3B8"),
                left=("dashed", "8", "94A3B8"),
                right=("dashed", "8", "94A3B8"),
            )
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_after = Pt(2)
            r1 = p.add_run("[ VISUALIZATION / SCREENSHOT PLACEHOLDER ]\n")
            r1.bold = True
            r1.font.size = Pt(9.5)
            r1.font.color.rgb = self._rgb_primary
            r2 = p.add_run(f"Expected Asset Path: {source_label}\n")
            r2.font.size = Pt(8.5)
            r2.font.color.rgb = self._rgb_muted
            if fig.placeholder_note:
                r3 = p.add_run(self._t(fig.placeholder_note))
                r3.italic = True
                r3.font.size = Pt(8.5)
                r3.font.color.rgb = self._rgb_muted

        p_cap = self.doc.add_paragraph()
        p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_cap.paragraph_format.space_after = Pt(8)
        rc = p_cap.add_run(self._t(fig.caption))
        rc.italic = True
        rc.font.size = Pt(8.5)
        rc.font.color.rgb = self._rgb_muted

    def _render_mermaid_block(self, code: str, caption: str, title: Optional[str] = None) -> None:
        if title:
            self.doc.add_heading(self._t(title), level=3)
        if not code.strip():
            return
        delegate = self._get_spec_compiler_delegate()
        delegate.add_mermaid_diagram(self._t(code), caption=self._t(caption))

    def _render_parties(
        self,
        parties: List[PartyInfo],
        recital_intro: Optional[str] = None,
        title: Optional[str] = None,
    ) -> None:
        if title:
            self.doc.add_heading(self._t(title), level=2)
        if recital_intro:
            p = self.doc.add_paragraph(self._t(recital_intro))
            p.paragraph_format.space_after = Pt(6)
        for idx, party in enumerate(parties, start=1):
            p = self.doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.25)
            p.paragraph_format.space_after = Pt(4)
            r_num = p.add_run(f"{idx}.  ")
            r_num.bold = True
            p.add_run(f"{self._labels['name']}: {self._t(party.name)}\n")
            p.add_run(f"     {self._labels['title']}: {self._t(party.title)}\n")
            if party.address:
                p.add_run(f"     {self._labels['address']}: {self._t(party.address)}\n")
            p.add_run("     " + self._labels["acting_for"].format(company=self._t(party.company)))
            r_lbl = p.add_run(self._t(party.label))
            r_lbl.bold = True
            p.add_run(".")

    def _render_clauses(self, clauses: List[ClauseItem], title: Optional[str] = None) -> None:
        if title:
            self.doc.add_heading(self._t(title), level=2)
        for cl in clauses:
            p_hdr = self.doc.add_paragraph()
            p_hdr.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_hdr.paragraph_format.space_before = Pt(10)
            p_hdr.paragraph_format.space_after = Pt(4)
            p_hdr.paragraph_format.keep_with_next = True
            r1 = p_hdr.add_run(f"{self._t(cl.number).upper()}\n")
            r1.bold = True
            r1.font.size = Pt(10.5)
            r1.font.color.rgb = self._rgb_primary
            r2 = p_hdr.add_run(self._t(cl.title).upper())
            r2.bold = True
            r2.font.size = Pt(10)

            if cl.body:
                p_b = self.doc.add_paragraph(self._t(cl.body))
                p_b.paragraph_format.space_after = Pt(4)
            for si, sub in enumerate(cl.subclauses, start=1):
                p_s = self.doc.add_paragraph()
                p_s.paragraph_format.left_indent = Inches(0.25)
                p_s.paragraph_format.space_after = Pt(3)
                r_n = p_s.add_run(f"({si})  ")
                r_n.bold = True
                p_s.add_run(self._t(sub))

    def _render_signatures(self, sig: SignatureBlockSpec) -> None:
        if sig.heading:
            self.doc.add_heading(self._t(sig.heading), level=2)
        if sig.location_date:
            p_ld = self.doc.add_paragraph(self._t(sig.location_date))
            p_ld.paragraph_format.space_before = Pt(8)
            p_ld.paragraph_format.space_after = Pt(6)
        if not sig.parties:
            return

        cols = len(sig.parties)
        tbl = self.doc.add_table(rows=3, cols=cols)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        _set_table_borderless(tbl)

        for ci, party in enumerate(sig.parties):
            c0 = tbl.rows[0].cells[ci]
            c0.vertical_alignment = WD_ALIGN_VERTICAL.TOP
            p0 = c0.paragraphs[0]
            p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r_l = p0.add_run(f"{self._t(party.label)}\n")
            r_l.bold = True
            r_l.font.size = Pt(9.5)
            r_c = p0.add_run(self._t(party.company))
            r_c.bold = True
            r_c.font.size = Pt(9.5)
            r_c.font.color.rgb = self._rgb_primary

            c1 = tbl.rows[1].cells[ci]
            p1 = c1.paragraphs[0]
            p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p1.paragraph_format.space_before = Pt(22)
            p1.paragraph_format.space_after = Pt(22)
            if sig.include_materai and ci == 0:
                rm = p1.add_run("[ MATERAI / STAMP ]")
                rm.font.size = Pt(8)
                rm.font.color.rgb = self._rgb_muted
            else:
                p1.add_run("")

            c2 = tbl.rows[2].cells[ci]
            p2 = c2.paragraphs[0]
            p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r_n = p2.add_run(f"{self._t(party.name)}\n")
            r_n.bold = True
            r_n.underline = True
            r_n.font.size = Pt(9.5)
            r_t = p2.add_run(self._t(party.title))
            r_t.font.size = Pt(9)
            r_t.font.color.rgb = self._rgb_muted

        for row in tbl.rows:
            prevent_row_split(row)

    def _render_markdown_include(self, rel_file: Optional[str], title: Optional[str] = None) -> None:
        """Delegate Markdown include to SpecCompiler for full table, code, alert, and Mermaid parity."""
        if title:
            self.doc.add_heading(self._t(title), level=1)
        if not rel_file:
            return
        md_path = self._resolve_safe_path(rel_file)
        if not md_path.exists():
            raise FileNotFoundError(f"Markdown include not found: {md_path}")
        md_text = self._t(md_path.read_text(encoding="utf-8"))
        delegate = self._get_spec_compiler_delegate()
        delegate.parse_markdown_content(md_text)

    def compile(self, output_path: Union[str, Path]) -> Path:
        """Render the complete YAML document specification to `.docx`."""
        self._render_archetype_chrome()
        for block in self.spec.sections:
            self._render_block(block)
        out = Path(output_path)
        out.parent.mkdir(parents=True, exist_ok=True)
        self.doc.save(str(out))
        return out


def compile_yaml_to_docx(
    yaml_path: Union[str, Path],
    output_path: Optional[Union[str, Path]] = None,
    theme: Optional[Union[str, EnterpriseTheme]] = None,
    engagement_context: Optional[EngagementContext] = None,
    strict_figures: bool = False,
    assets_root: Optional[Union[str, Path]] = None,
) -> Tuple[Path, List[str]]:
    """Load, validate, and compile a declarative `.yaml` document spec into `.docx`."""
    in_p = Path(yaml_path).resolve()
    raw = yaml.safe_load(in_p.read_text(encoding="utf-8"))
    spec = YamlDocumentSpec.model_validate(raw)

    out_p = Path(output_path) if output_path else OUTPUT_DIR / f"{in_p.stem}.docx"
    compiler = YamlDocumentCompiler(
        spec=spec,
        base_dir=in_p.parent,
        theme_override=theme,
        engagement_context=engagement_context,
        strict_figures=strict_figures,
        assets_root=Path(assets_root) if assets_root else None,
    )
    compiled = compiler.compile(out_p)
    return compiled, compiler.missing_figures
