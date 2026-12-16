"""
Diagram Engine V3 (Sandbox) - JSON Schema Exporter for IDE IntelliSense
=======================================================================
Exports Draft-2020-12 JSON Schemas from Pydantic models so VS Code's
Red Hat YAML extension (`yaml-language-server`) gives real-time autocomplete,
hover descriptions, and inline validation for declarative diagram specs.
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Dict, Any, Union

from src.ppt_engine.diagram_v2.models import DiagramSpec
from src.ppt_engine.diagram_v3.models import DiagramV3Spec


def build_schema_payload(version: str = "v3") -> Dict[str, Any]:
    """Generates a JSON Schema dict with explicit $schema URI and title."""
    model_cls = DiagramV3Spec if version.lower() == "v3" else DiagramSpec
    schema = model_cls.model_json_schema()
    schema["$schema"] = "https://json-schema.org/draft/2020-12/schema"
    schema["title"] = (
        "Enterprise Workbench — Diagram Engine V3 Specification"
        if version.lower() == "v3"
        else "Enterprise Workbench — Diagram Engine V2 Specification"
    )
    return schema


def export_json_schema(output_path: Union[str, Path], version: str = "v3") -> Path:
    """Writes the JSON Schema file to disk for `yaml-language-server` consumption."""
    out_p = Path(output_path)
    out_p.parent.mkdir(parents=True, exist_ok=True)
    payload = build_schema_payload(version=version)
    out_p.write_text(json.dumps(payload, indent=2) + "\n", encoding="utf-8")
    return out_p
