"""
src/docx_engine/yaml_schemas.py
===============================
Pydantic v2 schemas for the Unified Declarative YAML-to-DOCX Document Engine.

Supports any enterprise Microsoft Word deliverable via composable `doc_type`
archetypes (`legal_bast`, `legal_nda`, `legal_summary`, `test_plan`,
`technical_spec`) and structured section blocks — keeping Git repositories
lightweight, diffable, and free of binary `.docx` pollution.
"""

from __future__ import annotations

from typing import Dict, List, Literal, Optional
from pydantic import BaseModel, Field, model_validator


DocType = Literal[
    "legal_bast",
    "legal_nda",
    "legal_summary",
    "test_plan",
    "technical_spec",
]

LocaleMode = Literal["id", "en", "bilingual"]


class DocumentControlEntry(BaseModel):
    """Single row in a Document Version History / Control table."""

    version: str
    date: str
    author: str
    description: str


class PartyInfo(BaseModel):
    """Legal party entry for BAST / NDA / PKS recital blocks."""

    label: str = Field(..., description="e.g. 'PIHAK I' or 'FIRST PARTY'")
    name: str = Field(..., description="Authorized signatory name")
    title: str = Field(..., description="Signatory job title")
    company: str = Field(..., description="Legal entity name")
    address: Optional[str] = None


class SignatureBlockSpec(BaseModel):
    """Bilateral or multi-party signature and stamp/materai grid."""

    heading: Optional[str] = None
    location_date: Optional[str] = Field(
        default=None, description="e.g. 'Jakarta, [SIGNING_DATE]'"
    )
    include_materai: bool = Field(
        default=False, description="Render a [MATERAI / STAMP] placeholder box"
    )
    parties: List[PartyInfo] = Field(default_factory=list)


class FigureRef(BaseModel):
    """External image, SVG, screenshot, or declarative diagram_v2 YAML reference."""

    path: Optional[str] = Field(
        default=None,
        description="Relative path to PNG/JPG/SVG asset or evidence screenshot",
    )
    diagram_ref: Optional[str] = Field(
        default=None,
        description="Relative path to a diagram_v2 .yaml spec compiled to PNG on the fly",
    )
    caption: str = Field(..., description="Figure caption displayed beneath image")
    width_inches: float = Field(default=6.0, ge=1.0, le=6.8)
    placeholder_note: Optional[str] = Field(
        default=None,
        description="Fallback instruction shown inside placeholder box if file is absent",
    )

    @model_validator(mode="after")
    def _require_source(self) -> "FigureRef":
        if not self.path and not self.diagram_ref:
            raise ValueError("FigureRef requires either 'path' or 'diagram_ref'")
        return self


class TestCaseRow(BaseModel):
    """Standardized Unit Test / SIT / UAT scenario row."""

    id: str
    area: str
    scenario: str
    steps: Optional[str] = None
    expected: str
    actual: Optional[str] = None
    status: str = Field(default="PENDING", description="PASSED | FAILED | PENDING | BLOCKED")
    evidence: Optional[str] = Field(
        default=None, description="Evidence screenshot filename or reference ID"
    )


class ClauseItem(BaseModel):
    """Formal numbered legal article / clause (`PASAL 1`, `Article 1`, etc.)."""

    number: str = Field(..., description="e.g. 'PASAL 1' or 'Article 1'")
    title: str
    body: Optional[str] = None
    subclauses: List[str] = Field(default_factory=list)


class SectionBlock(BaseModel):
    """Composable content block inside a YAML document specification."""

    type: Literal[
        "heading",
        "paragraph",
        "bullets",
        "numbered_list",
        "callout",
        "kv_table",
        "table",
        "test_cases",
        "figure",
        "mermaid",
        "parties",
        "clauses",
        "signatures",
        "page_break",
        "markdown_file",
    ]
    title: Optional[str] = None
    level: int = Field(default=1, ge=1, le=4)
    text: Optional[str] = None
    items: List[str] = Field(default_factory=list)
    kind: str = Field(default="NOTE", description="Callout kind: NOTE | IMPORTANT | WARNING | TIP")
    rows: List[List[str]] = Field(default_factory=list)
    headers: List[str] = Field(default_factory=list)
    kv: Dict[str, str] = Field(default_factory=dict)
    test_cases: List[TestCaseRow] = Field(default_factory=list)
    figure: Optional[FigureRef] = None
    code: Optional[str] = Field(default=None, description="Inline Mermaid source for `mermaid` block")
    caption: Optional[str] = Field(default=None, description="Caption for `mermaid` diagram block")
    parties: List[PartyInfo] = Field(default_factory=list)
    recital_intro: Optional[str] = None
    clauses: List[ClauseItem] = Field(default_factory=list)
    signatures: Optional[SignatureBlockSpec] = None
    file: Optional[str] = Field(
        default=None, description="Relative path to .md file for `markdown_file` block"
    )


class DocumentMetadata(BaseModel):
    """Header, cover, and governance metadata for any YAML Word document."""

    title: str
    subtitle: Optional[str] = None
    category_banner: Optional[str] = Field(
        default=None, description="Top eyebrow label, e.g. 'QUALITY ASSURANCE / TEST DOCUMENT'"
    )
    document_id: Optional[str] = None
    order_number: Optional[str] = None
    contract_number: Optional[str] = None
    bast_number: Optional[str] = None
    version: str = "1.0"
    date: str = "[DOCUMENT_DATE]"
    status: str = "Draft"
    classification: str = "CONFIDENTIAL"
    client: str = "[CLIENT_COMPANY_NAME]"
    vendor: str = "[VENDOR_COMPANY_NAME]"
    project: Optional[str] = None
    author: str = "Enterprise Workbench"
    header_text: Optional[str] = None
    footer_text: Optional[str] = None
    document_control: Dict[str, str] = Field(default_factory=dict)
    version_history: List[DocumentControlEntry] = Field(default_factory=list)


class YamlDocumentSpec(BaseModel):
    """Root declarative specification for compiling any Microsoft Word deliverable."""

    schema_version: str = "1.0"
    doc_type: DocType
    locale: LocaleMode = "bilingual"
    theme: str = "metrodata"
    metadata: DocumentMetadata
    sections: List[SectionBlock] = Field(default_factory=list)
