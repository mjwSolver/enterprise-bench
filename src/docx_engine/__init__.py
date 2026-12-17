"""
Deterministic Document Engine Package
"""
from src.docx_engine.template_stamper import (
    TemplateStamper,
    stamp_template,
)
from src.docx_engine.table_engine import (
    set_cell_background,
    set_cell_margins,
    make_row_header,
    prevent_row_split,
    style_table,
)
from src.docx_engine.document_linter import (
    LintIssue,
    LintReport,
    lint_document,
)
from src.docx_engine.spec_compiler import (
    SpecCompiler,
    SpecMetadata,
    compile_markdown_to_docx,
    compile_spec_directory,
)
from src.docx_engine.document_inspector import (
    DocumentInspector,
    DocumentInfo,
    HeadingInfo,
    TableInfo,
)
from src.docx_engine.yaml_schemas import YamlDocumentSpec
from src.docx_engine.yaml_compiler import (
    YamlDocumentCompiler,
    compile_yaml_to_docx,
)
from src.docx_engine.yaml_extractor import (
    ExtractionResult,
    extract_docx_to_yaml,
)

__all__ = [
    "TemplateStamper",
    "stamp_template",
    "set_cell_background",
    "set_cell_margins",
    "make_row_header",
    "prevent_row_split",
    "style_table",
    "LintIssue",
    "LintReport",
    "lint_document",
    "SpecCompiler",
    "SpecMetadata",
    "compile_markdown_to_docx",
    "compile_spec_directory",
    "DocumentInspector",
    "DocumentInfo",
    "HeadingInfo",
    "TableInfo",
    "YamlDocumentSpec",
    "YamlDocumentCompiler",
    "compile_yaml_to_docx",
    "ExtractionResult",
    "extract_docx_to_yaml",
]

