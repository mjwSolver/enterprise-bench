"""
src/docx_engine/yaml_extractor.py
=================================
Reverse Decompiler: Microsoft Word (`.docx`) -> Declarative YAML Blueprint.

Walks an existing `.docx` in exact chronological body order (`<w:p>` and
`<w:tbl>`), deduplicates merged table cells (`id(cell._tc)`), auto-detects the
`doc_type` archetype (`legal_bast`, `legal_nda`, `legal_summary`, `test_plan`,
`technical_spec`), and optionally extracts embedded images/screenshots into a
sibling `evidence/` folder referenced via `type: figure` blocks.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Optional, Tuple, Union

from docx import Document
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph
import yaml

from src.docx_engine.yaml_schemas import (
    DocType,
    DocumentMetadata,
    FigureRef,
    SectionBlock,
    YamlDocumentSpec,
)

_HEADING_STYLE_RE = re.compile(r"^Heading\s+(\d)$", re.I)
_BLIP_TAG = qn("a:blip")
_R_EMBED = qn("r:embed")


@dataclass
class ExtractionResult:
    yaml_path: Path
    doc_type: DocType
    sections_count: int
    tables_count: int
    figures_count: int
    extracted_images: List[Path]


def _detect_doc_type(sample_text: str) -> DocType:
    low = sample_text.lower()
    if "berita acara serah terima" in low or re.search(r"\bbast\b", low):
        return "legal_bast"
    if any(k in low for k in ("unit testing", "unit test", "user acceptance", "skenario pengujian", "test case")) or re.search(r"\buat\b", low):
        return "test_plan"
    if "ringkasan" in low and re.search(r"\bnda\b", low):
        return "legal_summary"
    if "non-disclosure agreement" in low or "perjanjian kerahasiaan" in low or re.search(r"\bnda\b", low):
        return "legal_nda"
    return "technical_spec"


def _extract_table_rows_deduped(table: Table) -> List[List[str]]:
    """Extract table rows while deduplicating horizontally merged cells per row."""
    matrix: List[List[str]] = []
    for row in table.rows:
        seen_tc = set()
        vals: List[str] = []
        for cell in row.cells:
            tc_id = id(cell._tc)
            if tc_id in seen_tc:
                continue
            seen_tc.add(tc_id)
            vals.append(" ".join(cell.text.split()))
        if any(v for v in vals):
            matrix.append(vals)
    return matrix


def extract_docx_to_yaml(
    docx_path: Union[str, Path],
    output_yaml: Union[str, Path],
    doc_type_override: Optional[DocType] = None,
    extract_images: bool = True,
    evidence_subdir: str = "evidence",
) -> ExtractionResult:
    """Decompile a Word `.docx` file into a validated declarative YAML blueprint."""
    in_p = Path(docx_path).resolve()
    if not in_p.exists():
        raise FileNotFoundError(f"Word document not found: {in_p}")

    out_p = Path(output_yaml).resolve()
    out_p.parent.mkdir(parents=True, exist_ok=True)
    ev_dir = out_p.parent / evidence_subdir

    doc = Document(str(in_p))
    # Build sample text for title & doc_type detection
    non_empty_paras = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
    sample = "\n".join(non_empty_paras[:20])
    doc_type: DocType = doc_type_override or _detect_doc_type(sample)
    title = non_empty_paras[0] if non_empty_paras else in_p.stem.replace("_", " ")

    sections: List[SectionBlock] = []
    bullet_buf: List[str] = []
    tables_count = 0
    figures_count = 0
    extracted_images: List[Path] = []
    seen_rids: Dict[str, str] = {}

    def flush_bullets() -> None:
        if bullet_buf:
            sections.append(SectionBlock(type="bullets", items=list(bullet_buf)))
            bullet_buf.clear()

    body = doc.element.body
    for child in body.iterchildren():
        tag = child.tag
        if tag == qn("w:p"):
            para = Paragraph(child, doc)
            # Check for embedded images inside this paragraph
            blips = child.findall(f".//{_BLIP_TAG}")
            for blip in blips:
                rid = blip.get(_R_EMBED)
                if not rid or rid not in doc.part.related_parts:
                    continue
                flush_bullets()
                if rid in seen_rids:
                    rel_img_path = seen_rids[rid]
                else:
                    figures_count += 1
                    part = doc.part.related_parts[rid]
                    ext = Path(str(part.partname)).suffix.lower() or ".png"
                    fname = f"fig_{figures_count:03d}{ext}"
                    rel_img_path = f"{evidence_subdir}/{fname}"
                    seen_rids[rid] = rel_img_path
                    if extract_images:
                        ev_dir.mkdir(parents=True, exist_ok=True)
                        img_out = ev_dir / fname
                        img_out.write_bytes(part.blob)
                        extracted_images.append(img_out)
                sections.append(
                    SectionBlock(
                        type="figure",
                        figure=FigureRef(
                            path=rel_img_path,
                            caption=f"Figure {figures_count}",
                            width_inches=5.8,
                        ),
                    )
                )

            txt = para.text.strip()
            if not txt:
                continue
            style_name = (para.style.name if para.style else "") or ""
            m_h = _HEADING_STYLE_RE.match(style_name)
            if m_h:
                flush_bullets()
                lvl = max(1, min(4, int(m_h.group(1))))
                sections.append(SectionBlock(type="heading", level=lvl, title=txt))
            elif "List Bullet" in style_name or txt.startswith(("• ", "- ", "* ")):
                clean_item = re.sub(r"^[•\-*]\s+", "", txt)
                bullet_buf.append(clean_item)
            else:
                flush_bullets()
                sections.append(SectionBlock(type="paragraph", text=txt))

        elif tag == qn("w:tbl"):
            flush_bullets()
            tbl = Table(child, doc)
            rows = _extract_table_rows_deduped(tbl)
            if not rows:
                continue
            tables_count += 1
            # Normalize column count to widest row
            max_cols = max(len(r) for r in rows)
            norm = [r + [""] * (max_cols - len(r)) for r in rows]
            if max_cols == 2 and len(norm) >= 2 and len(norm[0][0]) < 45:
                kv = {}
                for k, v in norm:
                    key = k or f"Field {len(kv)+1}"
                    if key in kv:
                        kv[key] = f"{kv[key]}; {v}" if v else kv[key]
                    else:
                        kv[key] = v
                sections.append(SectionBlock(type="kv_table", kv=kv))
            else:
                headers = norm[0]
                body_rows = norm[1:] if len(norm) > 1 else []
                sections.append(SectionBlock(type="table", headers=headers, rows=body_rows))

    flush_bullets()

    spec = YamlDocumentSpec(
        schema_version="1.0",
        doc_type=doc_type,
        locale="bilingual",
        theme="metrodata",
        metadata=DocumentMetadata(
            title=title[:140],
            document_id=in_p.stem.upper(),
            author=(doc.core_properties.author or "Enterprise Workbench"),
        ),
        sections=sections,
    )

    # Validate & dump clean YAML (omitting unset defaults for maximum readability)
    payload = spec.model_dump(exclude_defaults=True)
    # Keep essential top-level keys explicit
    ordered = {
        "schema_version": spec.schema_version,
        "doc_type": spec.doc_type,
        "locale": spec.locale,
        "theme": spec.theme,
        "metadata": payload.get("metadata", {"title": spec.metadata.title}),
        "sections": payload.get("sections", []),
    }
    out_p.write_text(
        yaml.safe_dump(ordered, sort_keys=False, allow_unicode=True, width=100),
        encoding="utf-8",
    )

    return ExtractionResult(
        yaml_path=out_p,
        doc_type=doc_type,
        sections_count=len(sections),
        tables_count=tables_count,
        figures_count=figures_count,
        extracted_images=extracted_images,
    )
