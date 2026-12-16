"""
Native Word Track Changes (Redline) Generator (Pillar E2)
=========================================================
Diffs two `.docx` documents at the paragraph and word/token level and emits a
100% Word-native redlined `.docx` containing genuine OOXML `<w:ins>` (insertions)
and `<w:del>` (deletions) revisions that reviewers can Accept/Reject in Microsoft Word.
"""

from __future__ import annotations

import difflib
import os
import re
import uuid
import zipfile
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import List, Optional, Tuple, Union

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

_TOKEN_RE = re.compile(r"\S+|\s+")


@dataclass
class RedlineResult:
    """Summary telemetry from native Word Track Changes generation."""

    old_path: Path
    new_path: Path
    output_path: Path
    author: str
    paragraphs_unchanged: int = 0
    paragraphs_modified: int = 0
    paragraphs_inserted: int = 0
    paragraphs_deleted: int = 0
    insertions_count: int = 0
    deletions_count: int = 0


def _make_run_el(text: str, *, deleted: bool = False) -> OxmlElement:
    r = OxmlElement("w:r")
    t = OxmlElement("w:delText" if deleted else "w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = text
    r.append(t)
    return r


def _make_revision_el(
    tag: str,
    text: str,
    *,
    rev_id: int,
    author: str,
    iso_date: str,
) -> OxmlElement:
    rev = OxmlElement(f"w:{tag}")
    rev.set(qn("w:id"), str(rev_id))
    rev.set(qn("w:author"), author)
    rev.set(qn("w:date"), iso_date)
    rev.append(_make_run_el(text, deleted=(tag == "del")))
    return rev


def _clear_paragraph_runs(p_el: OxmlElement) -> None:
    """Removes all run/revision children from `<w:p>` while preserving `<w:pPr>`."""
    for child in list(p_el):
        if child.tag != qn("w:pPr"):
            p_el.remove(child)


def _enable_track_revisions(doc: Document) -> None:
    """Sets `<w:trackRevisions/>` in `word/settings.xml` so Word opens in Review mode."""
    settings_el = doc.settings.element
    if settings_el.find(qn("w:trackRevisions")) is None:
        settings_el.append(OxmlElement("w:trackRevisions"))


def _atomic_save_docx(doc: Document, target_path: Path) -> Path:
    target_path.parent.mkdir(parents=True, exist_ok=True)
    tmp_p = target_path.parent / f".tmp_{target_path.stem}_{uuid.uuid4().hex[:8]}.docx"
    try:
        doc.save(str(tmp_p))
        with zipfile.ZipFile(tmp_p, "r") as zf:
            bad = zf.testzip()
            if bad is not None:
                raise zipfile.BadZipFile(f"Corrupt DOCX ZIP member after save: {bad}")
        os.replace(tmp_p, target_path)
        return target_path
    except Exception:
        if tmp_p.exists():
            try:
                tmp_p.unlink()
            except OSError:
                pass
        raise


def generate_docx_redline(
    old_path: Union[str, Path],
    new_path: Union[str, Path],
    output_path: Optional[Union[str, Path]] = None,
    *,
    author: str = "Enterprise Workbench",
    revision_date: Optional[str] = None,
) -> RedlineResult:
    """
    Compares `old_path` vs. `new_path` and writes a Word-native Track Changes redline `.docx`.
    """
    old_p = Path(old_path)
    new_p = Path(new_path)
    if not old_p.exists():
        raise FileNotFoundError(f"Original document not found: {old_p}")
    if not new_p.exists():
        raise FileNotFoundError(f"Revised document not found: {new_p}")

    out_p = Path(output_path) if output_path else new_p.with_name(f"{new_p.stem}_redline.docx")
    iso_date = revision_date or datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")

    old_doc = Document(str(old_p))
    new_doc = Document(str(new_p))

    old_texts = [p.text for p in old_doc.paragraphs]
    new_paras = list(new_doc.paragraphs)
    new_texts = [p.text for p in new_paras]

    res = RedlineResult(old_path=old_p, new_path=new_p, output_path=out_p, author=author)
    rev_id = 1

    def _next_id() -> int:
        nonlocal rev_id
        cur = rev_id
        rev_id += 1
        return cur

    matcher = difflib.SequenceMatcher(None, old_texts, new_texts, autojunk=False)
    body = new_doc.element.body
    pending_deletions: List[Tuple[Optional[OxmlElement], List[str]]] = []

    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == "equal":
            res.paragraphs_unchanged += (j2 - j1)
        elif tag == "insert":
            for j in range(j1, j2):
                txt = new_texts[j]
                if not txt:
                    continue
                p_el = new_paras[j]._p
                _clear_paragraph_runs(p_el)
                p_el.append(_make_revision_el("ins", txt, rev_id=_next_id(), author=author, iso_date=iso_date))
                res.paragraphs_inserted += 1
                res.insertions_count += 1
        elif tag == "delete":
            anchor = new_paras[j1]._p if j1 < len(new_paras) else None
            deleted_lines = [old_texts[i] for i in range(i1, i2) if old_texts[i]]
            if deleted_lines:
                pending_deletions.append((anchor, deleted_lines))
        elif tag == "replace":
            pair_count = min(i2 - i1, j2 - j1)
            for k in range(pair_count):
                old_t = old_texts[i1 + k]
                new_t = new_texts[j1 + k]
                p_el = new_paras[j1 + k]._p
                _clear_paragraph_runs(p_el)

                old_toks = _TOKEN_RE.findall(old_t)
                new_toks = _TOKEN_RE.findall(new_t)
                w_matcher = difflib.SequenceMatcher(None, old_toks, new_toks, autojunk=False)
                for w_tag, wi1, wi2, wj1, wj2 in w_matcher.get_opcodes():
                    if w_tag == "equal":
                        seg = "".join(new_toks[wj1:wj2])
                        if seg:
                            p_el.append(_make_run_el(seg, deleted=False))
                    elif w_tag == "delete":
                        seg = "".join(old_toks[wi1:wi2])
                        if seg:
                            p_el.append(_make_revision_el("del", seg, rev_id=_next_id(), author=author, iso_date=iso_date))
                            res.deletions_count += 1
                    elif w_tag == "insert":
                        seg = "".join(new_toks[wj1:wj2])
                        if seg:
                            p_el.append(_make_revision_el("ins", seg, rev_id=_next_id(), author=author, iso_date=iso_date))
                            res.insertions_count += 1
                    elif w_tag == "replace":
                        del_seg = "".join(old_toks[wi1:wi2])
                        ins_seg = "".join(new_toks[wj1:wj2])
                        if del_seg:
                            p_el.append(_make_revision_el("del", del_seg, rev_id=_next_id(), author=author, iso_date=iso_date))
                            res.deletions_count += 1
                        if ins_seg:
                            p_el.append(_make_revision_el("ins", ins_seg, rev_id=_next_id(), author=author, iso_date=iso_date))
                            res.insertions_count += 1
                res.paragraphs_modified += 1

            # Handle leftover inserted paragraphs in replace block
            for j in range(j1 + pair_count, j2):
                txt = new_texts[j]
                if not txt:
                    continue
                p_el = new_paras[j]._p
                _clear_paragraph_runs(p_el)
                p_el.append(_make_revision_el("ins", txt, rev_id=_next_id(), author=author, iso_date=iso_date))
                res.paragraphs_inserted += 1
                res.insertions_count += 1

            # Handle leftover deleted paragraphs in replace block
            if (i2 - i1) > pair_count:
                anchor = new_paras[j2]._p if j2 < len(new_paras) else None
                leftover = [old_texts[i] for i in range(i1 + pair_count, i2) if old_texts[i]]
                if leftover:
                    pending_deletions.append((anchor, leftover))

    # Splice deleted-paragraph `<w:p>` elements cleanly before their anchor (or before `<w:sectPr>`)
    sect_pr = body.find(qn("w:sectPr"))
    for anchor, lines in pending_deletions:
        for line in lines:
            p_del = OxmlElement("w:p")
            p_del.append(_make_revision_el("del", line, rev_id=_next_id(), author=author, iso_date=iso_date))
            if anchor is not None:
                anchor.addprevious(p_del)
            elif sect_pr is not None:
                sect_pr.addprevious(p_del)
            else:
                body.append(p_del)
            res.paragraphs_deleted += 1
            res.deletions_count += 1

    _enable_track_revisions(new_doc)
    _atomic_save_docx(new_doc, out_p)
    return res
