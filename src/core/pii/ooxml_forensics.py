"""
Deep OOXML Forensic PII & Hidden-Metadata Scrubber (Pillar F)
=============================================================
Inspects and sanitizes hidden forensic channels inside Office Open XML packages
(`.pptx`, `.docx`, `.xlsx`) that standard visible-text scanners miss:
  1. Document properties (`docProps/core.xml`, `app.xml`, `custom.xml`)
  2. Embedded workbooks & nested Office archives (`*/embeddings/*.xlsx|*.docx|*.pptx`)
  3. Hidden / veryHidden Excel sheets (`xl/workbook.xml`) & pivot caches (`xl/pivotCache/*`)
  4. Comments, notes, and Word tracked-revision authors (`w:ins/@w:author`, `w:del/@w:author`)
  5. Local file paths, `mailto:`, and SharePoint/OneDrive URLs in `*.rels`
  6. Embedded image EXIF / GPS / author / PNG text metadata (`*/media/*`)
"""

from __future__ import annotations

import io
import os
import re
import uuid
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple, Union

from lxml import etree
from PIL import Image

from src.core.slug_registry import DEFAULT_FORBIDDEN_PATTERNS

_OOXML_EXTENSIONS = {".pptx", ".docx", ".xlsx"}
_IMAGE_EXTENSIONS = {".jpg", ".jpeg", ".png", ".tif", ".tiff", ".webp"}

_EMAIL_RE = re.compile(r"\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}\b")
_LOCAL_PATH_RE = re.compile(r"(?:[Ff]ile:///|[A-Za-z]:\\[Uu]sers\\|/[Uu]sers/[A-Za-z0-9._-]+/|/[Hh]ome/[A-Za-z0-9._-]+/)[^\s\"'<>]{2,120}")
_CLOUD_INTERNAL_RE = re.compile(r"https?://[^\s\"'<>]*(?:sharepoint\.com|onedrive\.live\.com|-my\.sharepoint\.com)[^\s\"'<>]*", re.IGNORECASE)

# Standard PNG info keys that are structural (not forensic text leaks)
_SAFE_PNG_INFO_KEYS = {"dpi", "gamma", "chromaticity", "icc_profile", "transparency", "aspect", "srgb"}

# XML tags inside docProps that commonly leak personal/corporate identity
_SENSITIVE_CORE_TAGS = {"creator", "lastModifiedBy", "keywords", "description", "subject"}
_SENSITIVE_APP_TAGS = {"Company", "Manager"}


@dataclass
class ForensicFinding:
    """One forensic metadata or hidden-PII finding inside an OOXML archive."""

    file_path: Path
    member: str
    channel: str  # DOC_PROPERTIES | EMBEDDED_WORKBOOK | HIDDEN_SHEET | PIVOT_CACHE | COMMENTS_REVISIONS | EXTERNAL_RELS | IMAGE_EXIF | PII_PATTERN
    severity: str  # CRITICAL | WARNING | INFO
    detail: str


@dataclass
class ForensicAuditReport:
    """Aggregated forensic audit result across one or more Office files."""

    files_scanned: int = 0
    findings: List[ForensicFinding] = field(default_factory=list)

    @property
    def critical_count(self) -> int:
        return sum(1 for f in self.findings if f.severity == "CRITICAL")

    @property
    def warning_count(self) -> int:
        return sum(1 for f in self.findings if f.severity == "WARNING")

    @property
    def passed(self) -> bool:
        return self.critical_count == 0 and self.warning_count == 0

    def to_dict(self) -> Dict[str, Any]:
        return {
            "files_scanned": self.files_scanned,
            "passed": self.passed,
            "critical_count": self.critical_count,
            "warning_count": self.warning_count,
            "findings": [
                {
                    "file": str(f.file_path),
                    "member": f.member,
                    "channel": f.channel,
                    "severity": f.severity,
                    "detail": f.detail,
                }
                for f in self.findings
            ],
        }


@dataclass
class ScrubResult:
    """Summary of atomic OOXML forensic metadata scrubbing."""

    input_path: Path
    output_path: Path
    properties_cleared: int = 0
    images_scrubbed: int = 0
    embedded_archives_scrubbed: int = 0
    comments_cleared: int = 0


def _compile_patterns(custom_patterns: Optional[Sequence[str]] = None) -> List[Tuple[str, re.Pattern[str]]]:
    pats: List[Tuple[str, re.Pattern[str]]] = [
        (p, re.compile(p, re.IGNORECASE)) for p in DEFAULT_FORBIDDEN_PATTERNS
    ]
    for cp in custom_patterns or []:
        if cp and cp.strip():
            pats.append((cp.strip(), re.compile(re.escape(cp.strip()), re.IGNORECASE)))
    return pats


def _scan_zip_bytes(
    raw_bytes: bytes,
    file_path: Path,
    *,
    prefix: str,
    patterns: Sequence[Tuple[str, re.Pattern[str]]],
    findings: List[ForensicFinding],
    depth: int = 0,
) -> None:
    """Recursively audits an OOXML ZIP container and any nested embedded Office files."""
    if depth > 3:
        return
    try:
        zf = zipfile.ZipFile(io.BytesIO(raw_bytes), "r")
    except zipfile.BadZipFile:
        return

    with zf:
        for name in zf.namelist():
            member_label = f"{prefix}{name}"
            lower = name.lower()

            try:
                data = zf.read(name)
            except Exception:
                continue

            # 1. Nested Embedded Office Files (e.g. ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx)
            ext = Path(lower).suffix
            if "embeddings/" in lower and ext in _OOXML_EXTENSIONS:
                findings.append(
                    ForensicFinding(
                        file_path=file_path,
                        member=member_label,
                        channel="EMBEDDED_WORKBOOK",
                        severity="WARNING",
                        detail=f"Embedded Office archive ({len(data):,} bytes) may contain backing chart data or hidden tabs.",
                    )
                )
                _scan_zip_bytes(
                    data,
                    file_path,
                    prefix=f"{member_label}::",
                    patterns=patterns,
                    findings=findings,
                    depth=depth + 1,
                )
                continue

            # 2. Embedded Image EXIF / PNG Text Metadata
            if "media/" in lower and ext in _IMAGE_EXTENSIONS:
                try:
                    with Image.open(io.BytesIO(data)) as im:
                        exif = im.getexif()
                        exif_keys = [k for k in exif.keys()] if exif else []
                        png_meta = [
                            k for k, v in (im.info or {}).items()
                            if k.lower() not in _SAFE_PNG_INFO_KEYS and isinstance(v, (str, bytes)) and len(str(v).strip()) > 0
                        ]
                        if exif_keys or png_meta:
                            detail_parts: List[str] = []
                            if exif_keys:
                                detail_parts.append(f"{len(exif_keys)} EXIF tag(s)")
                            if png_meta:
                                detail_parts.append(f"PNG metadata keys: {', '.join(png_meta[:5])}")
                            findings.append(
                                ForensicFinding(
                                    file_path=file_path,
                                    member=member_label,
                                    channel="IMAGE_EXIF",
                                    severity="WARNING",
                                    detail="Embedded image carries hidden metadata (" + "; ".join(detail_parts) + ").",
                                )
                            )
                except Exception:
                    pass
                continue

            # Only XML / rels parts below
            if not (lower.endswith(".xml") or lower.endswith(".rels")):
                continue

            # 3. Document Properties (core.xml, app.xml, custom.xml)
            if lower in ("docprops/core.xml", "docprops/app.xml", "docprops/custom.xml"):
                try:
                    root = etree.fromstring(data)
                    if lower == "docprops/custom.xml":
                        props = [etree.QName(el).localname for el in root]
                        if props:
                            findings.append(
                                ForensicFinding(
                                    file_path=file_path,
                                    member=member_label,
                                    channel="DOC_PROPERTIES",
                                    severity="WARNING",
                                    detail=f"Contains {len(props)} custom document property entry(ies).",
                                )
                            )
                    else:
                        watch_tags = _SENSITIVE_CORE_TAGS if lower.endswith("core.xml") else _SENSITIVE_APP_TAGS
                        leaked: List[str] = []
                        for el in root.iter():
                            local = etree.QName(el).localname
                            val = (el.text or "").strip()
                            if local in watch_tags and val and val.lower() not in ("python-pptx", "python-docx", "openpyxl", "microsoft office"):
                                leaked.append(f"{local}='{val[:40]}'")
                        if leaked:
                            findings.append(
                                ForensicFinding(
                                    file_path=file_path,
                                    member=member_label,
                                    channel="DOC_PROPERTIES",
                                    severity="WARNING",
                                    detail="Populated identity metadata: " + ", ".join(leaked),
                                )
                            )
                except etree.XMLSyntaxError:
                    pass

            # 4. Hidden / VeryHidden Excel Worksheets & Pivot Caches
            if lower == "xl/workbook.xml":
                try:
                    root = etree.fromstring(data)
                    for el in root.iter():
                        if etree.QName(el).localname == "sheet":
                            state = (el.get("state") or "").lower()
                            if state in ("hidden", "veryhidden"):
                                findings.append(
                                    ForensicFinding(
                                        file_path=file_path,
                                        member=member_label,
                                        channel="HIDDEN_SHEET",
                                        severity="CRITICAL",
                                        detail=f"Worksheet '{el.get('name', 'unknown')}' has state='{state}' (hidden data survives visual review).",
                                    )
                                )
                except etree.XMLSyntaxError:
                    pass

            if "pivotcache/" in lower:
                findings.append(
                    ForensicFinding(
                        file_path=file_path,
                        member=member_label,
                        channel="PIVOT_CACHE",
                        severity="WARNING",
                        detail="Excel PivotCache XML retains raw source rows even after source tabs are removed.",
                    )
                )

            # 5. Comments & Word Tracked Revision Authors
            if "comments" in lower and lower.endswith(".xml"):
                findings.append(
                    ForensicFinding(
                        file_path=file_path,
                        member=member_label,
                        channel="COMMENTS_REVISIONS",
                        severity="WARNING",
                        detail="Document contains reviewer comments XML.",
                    )
                )
            elif lower == "word/document.xml":
                try:
                    root = etree.fromstring(data)
                    authors: set[str] = set()
                    for el in root.iter():
                        local = etree.QName(el).localname
                        if local in ("ins", "del"):
                            for k, v in el.attrib.items():
                                if k.endswith("}author") or k == "author":
                                    if v.strip():
                                        authors.add(v.strip())
                    if authors:
                        findings.append(
                            ForensicFinding(
                                file_path=file_path,
                                member=member_label,
                                channel="COMMENTS_REVISIONS",
                                severity="WARNING",
                                detail=f"Tracked revisions retain author name(s): {', '.join(sorted(authors)[:5])}.",
                            )
                        )
                except etree.XMLSyntaxError:
                    pass

            # 6. External Relationships (file://, local user paths, SharePoint, mailto:)
            if lower.endswith(".rels"):
                try:
                    root = etree.fromstring(data)
                    for el in root.iter():
                        target = el.get("Target") or ""
                        if not target:
                            continue
                        if _LOCAL_PATH_RE.search(target) or _CLOUD_INTERNAL_RE.search(target) or target.lower().startswith("mailto:"):
                            findings.append(
                                ForensicFinding(
                                    file_path=file_path,
                                    member=member_label,
                                    channel="EXTERNAL_RELS",
                                    severity="CRITICAL" if _LOCAL_PATH_RE.search(target) else "WARNING",
                                    detail=f"Relationship target exposes sensitive link/path: '{target[:90]}'",
                                )
                            )
                except etree.XMLSyntaxError:
                    pass
                continue

            # 7. Deep XML Text Scan (emails, local paths, forbidden legacy entities, custom patterns)
            text_str = data.decode("utf-8", errors="ignore")
            for pat_label, rx in patterns:
                m = rx.search(text_str)
                if m:
                    findings.append(
                        ForensicFinding(
                            file_path=file_path,
                            member=member_label,
                            channel="PII_PATTERN",
                            severity="CRITICAL",
                            detail=f"Matched forbidden pattern '{pat_label}' -> '{m.group(0)[:60]}'",
                        )
                    )
            for m_path in _LOCAL_PATH_RE.finditer(text_str):
                findings.append(
                    ForensicFinding(
                        file_path=file_path,
                        member=member_label,
                        channel="PII_PATTERN",
                        severity="CRITICAL",
                        detail=f"Local workstation path exposed in XML: '{m_path.group(0)[:80]}'",
                    )
                )
                break
            if lower.startswith("ppt/notesslides/") or "comments" in lower:
                em = _EMAIL_RE.search(text_str)
                if em:
                    findings.append(
                        ForensicFinding(
                            file_path=file_path,
                            member=member_label,
                            channel="PII_PATTERN",
                            severity="WARNING",
                            detail=f"Email address in notes/comments: '{em.group(0)}'",
                        )
                    )


def forensic_audit_ooxml(
    target: Union[str, Path],
    *,
    custom_patterns: Optional[Sequence[str]] = None,
) -> ForensicAuditReport:
    """Runs deep recursive OOXML forensic PII & metadata auditing on a file or directory."""
    p = Path(target)
    if not p.exists():
        raise FileNotFoundError(f"Target path not found: {p}")

    patterns = _compile_patterns(custom_patterns)
    report = ForensicAuditReport()

    files = [p] if p.is_file() else sorted(
        f for f in p.rglob("*") if f.is_file() and f.suffix.lower() in _OOXML_EXTENSIONS and not f.name.startswith("~$")
    )
    for f in files:
        if f.suffix.lower() not in _OOXML_EXTENSIONS:
            continue
        report.files_scanned += 1
        _scan_zip_bytes(f.read_bytes(), f, prefix="", patterns=patterns, findings=report.findings)

    return report


# ============================================================================
# Atomic OOXML Forensic Metadata Scrubber
# ============================================================================

def _scrub_docprops_xml(member_lower: str, data: bytes) -> Tuple[bytes, int]:
    """Clears sensitive author/company/custom fields in docProps XML while keeping schema valid."""
    try:
        root = etree.fromstring(data)
    except etree.XMLSyntaxError:
        return data, 0

    cleared = 0
    if member_lower == "docprops/custom.xml":
        for ch in list(root):
            root.remove(ch)
            cleared += 1
    else:
        watch = _SENSITIVE_CORE_TAGS if member_lower.endswith("core.xml") else _SENSITIVE_APP_TAGS
        for el in root.iter():
            local = etree.QName(el).localname
            if local in watch and (el.text or "").strip():
                el.text = ""
                cleared += 1

    if cleared == 0:
        return data, 0
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True), cleared


def _scrub_image_bytes(ext: str, data: bytes) -> Tuple[bytes, bool]:
    """Strips EXIF / PNG text chunks cleanly without distorting pixel dimensions."""
    try:
        with Image.open(io.BytesIO(data)) as im:
            exif = im.getexif()
            has_exif = bool(exif and len(exif) > 0)
            has_png_meta = any(
                k.lower() not in _SAFE_PNG_INFO_KEYS and isinstance(v, (str, bytes)) and len(str(v).strip()) > 0
                for k, v in (im.info or {}).items()
            )
            if not has_exif and not has_png_meta:
                return data, False

            buf = io.BytesIO()
            fmt = (im.format or ("PNG" if ext == ".png" else "JPEG")).upper()
            clean = im.copy()
            if fmt == "PNG":
                clean.save(buf, format="PNG")
            elif fmt in ("JPEG", "JPG"):
                if clean.mode not in ("RGB", "L"):
                    clean = clean.convert("RGB")
                clean.save(buf, format="JPEG", quality=95)
            else:
                clean.save(buf, format=fmt)
            return buf.getvalue(), True
    except Exception:
        return data, False


def _scrub_zip_bytes(
    raw_bytes: bytes,
    *,
    strip_properties: bool,
    strip_exif: bool,
    strip_comments: bool,
    counters: Dict[str, int],
    depth: int = 0,
) -> bytes:
    """Rewrites an OOXML ZIP in memory, scrubbing metadata, EXIF, and nested embeddings."""
    if depth > 3:
        return raw_bytes

    in_buf = io.BytesIO(raw_bytes)
    out_buf = io.BytesIO()

    with zipfile.ZipFile(in_buf, "r") as zin, zipfile.ZipFile(out_buf, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            name = info.filename
            lower = name.lower()
            data = zin.read(name)
            ext = Path(lower).suffix

            if strip_properties and lower in ("docprops/core.xml", "docprops/app.xml", "docprops/custom.xml"):
                data, cleared = _scrub_docprops_xml(lower, data)
                counters["properties_cleared"] += cleared
            elif strip_exif and "media/" in lower and ext in _IMAGE_EXTENSIONS:
                data, scrubbed = _scrub_image_bytes(ext, data)
                if scrubbed:
                    counters["images_scrubbed"] += 1
            elif "embeddings/" in lower and ext in _OOXML_EXTENSIONS:
                before_props = counters["properties_cleared"] + counters["images_scrubbed"]
                data = _scrub_zip_bytes(
                    data,
                    strip_properties=strip_properties,
                    strip_exif=strip_exif,
                    strip_comments=strip_comments,
                    counters=counters,
                    depth=depth + 1,
                )
                if counters["properties_cleared"] + counters["images_scrubbed"] > before_props:
                    counters["embedded_archives_scrubbed"] += 1
            elif strip_comments and "comments" in lower and lower.endswith(".xml"):
                try:
                    root = etree.fromstring(data)
                    removed_here = 0
                    for ch in list(root):
                        root.remove(ch)
                        removed_here += 1
                    if removed_here:
                        data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                        counters["comments_cleared"] += removed_here
                except etree.XMLSyntaxError:
                    pass

            zout.writestr(info, data)

    return out_buf.getvalue()


def scrub_ooxml_metadata(
    input_path: Union[str, Path],
    output_path: Optional[Union[str, Path]] = None,
    *,
    strip_properties: bool = True,
    strip_exif: bool = True,
    strip_comments: bool = False,
) -> ScrubResult:
    """
    Atomically scrubs forensic metadata (docProps, image EXIF/PNG text, nested embedded
    workbooks, and optional comments) from an OOXML file with ZIP CRC-32 verification.
    """
    in_p = Path(input_path)
    if not in_p.exists():
        raise FileNotFoundError(f"Input Office file not found: {in_p}")
    if in_p.suffix.lower() not in _OOXML_EXTENSIONS:
        raise ValueError(f"Unsupported file format '{in_p.suffix}'. Expected .pptx, .docx, or .xlsx.")

    out_p = Path(output_path) if output_path else in_p.with_name(f"{in_p.stem}_scrubbed{in_p.suffix}")
    out_p.parent.mkdir(parents=True, exist_ok=True)

    counters = {
        "properties_cleared": 0,
        "images_scrubbed": 0,
        "embedded_archives_scrubbed": 0,
        "comments_cleared": 0,
    }
    cleaned_bytes = _scrub_zip_bytes(
        in_p.read_bytes(),
        strip_properties=strip_properties,
        strip_exif=strip_exif,
        strip_comments=strip_comments,
        counters=counters,
    )

    tmp_p = out_p.parent / f".tmp_{out_p.stem}_{uuid.uuid4().hex[:8]}{out_p.suffix}"
    try:
        tmp_p.write_bytes(cleaned_bytes)
        with zipfile.ZipFile(tmp_p, "r") as zf:
            bad = zf.testzip()
            if bad is not None:
                raise zipfile.BadZipFile(f"Corrupt ZIP member after scrub: {bad}")
        os.replace(tmp_p, out_p)
    except Exception:
        if tmp_p.exists():
            try:
                tmp_p.unlink()
            except OSError:
                pass
        raise

    return ScrubResult(
        input_path=in_p,
        output_path=out_p,
        properties_cleared=counters["properties_cleared"],
        images_scrubbed=counters["images_scrubbed"],
        embedded_archives_scrubbed=counters["embedded_archives_scrubbed"],
        comments_cleared=counters["comments_cleared"],
    )
