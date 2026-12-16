"""
Unit tests for Pillar C (PPTX Accessibility & Machado CVD QA)
and Pillar F (Deep OOXML Forensic PII Audit & Atomic Scrubber).
"""

from __future__ import annotations

import io
import zipfile
from pathlib import Path

from PIL import Image, PngImagePlugin
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt

from src.core.pii.ooxml_forensics import forensic_audit_ooxml, scrub_ooxml_metadata
from src.ppt_engine.accessibility_qa import (
    apca_contrast_lc,
    audit_pptx_accessibility,
    enrich_missing_alt_text,
    simulate_cvd_image,
    wcag_contrast_ratio,
    _CVD_MATRICES,
)


def test_pillar_c_apca_wcag_and_a11y_audit(tmp_path: Path):
    # Sanity check APCA + WCAG math
    assert wcag_contrast_ratio((15, 23, 42), (255, 255, 255)) > 15.0
    assert apca_contrast_lc((15, 23, 42), (255, 255, 255)) > 100.0
    assert abs(apca_contrast_lc((220, 220, 220), (255, 255, 255))) < 20.0

    # Build a synthetic PPTX with: (1) low-contrast text, (2) missing alt text on image, (3) reading-order inversion
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Add bottom body boxes BEFORE top title to trigger reading-order inversion
    for idx in range(3):
        tb = slide.shapes.add_textbox(Inches(0.6 + idx * 3.5), Inches(4.5), Inches(3.0), Inches(1.2))
        tb.name = f"card_{idx}"
        p = tb.text_frame.paragraphs[0]
        p.text = f"Body card {idx}"
        p.font.size = Pt(12)
        p.font.color.rgb = RGBColor(0xDC, 0xDC, 0xDC)  # Very low contrast on white!

    title_tb = slide.shapes.add_textbox(Inches(0.6), Inches(0.3), Inches(8.0), Inches(0.6))
    title_tb.name = "header:title"
    tp = title_tb.text_frame.paragraphs[0]
    tp.text = "Executive Architecture Summary"
    tp.font.size = Pt(22)
    tp.font.color.rgb = RGBColor(0x0F, 0x17, 0x2A)

    # Add a PNG picture with no alt text
    img_p = tmp_path / "sample.png"
    Image.new("RGB", (120, 80), (0, 87, 231)).save(img_p)
    pic = slide.shapes.add_picture(str(img_p), Inches(1.0), Inches(2.0), Inches(2.0), Inches(1.3))
    pic.name = "architecture_diagram"

    deck_p = tmp_path / "a11y_test.pptx"
    prs.save(str(deck_p))

    rep = audit_pptx_accessibility(deck_p)
    codes = {f.code for f in rep.findings}
    assert "LOW_CONTRAST_APCA" in codes
    assert "MISSING_ALT_TEXT" in codes
    assert "READING_ORDER_INVERSION" in codes

    # Auto-alt-text enrichment resolves MISSING_ALT_TEXT cleanly
    fixed_p = tmp_path / "a11y_fixed.pptx"
    enriched = enrich_missing_alt_text(deck_p, fixed_p)
    assert enriched == 1
    rep2 = audit_pptx_accessibility(fixed_p)
    assert not any(f.code == "MISSING_ALT_TEXT" for f in rep2.findings)


def test_pillar_c_machado_cvd_simulation():
    im = Image.new("RGB", (32, 32), (220, 38, 38))
    sim = simulate_cvd_image(im, _CVD_MATRICES["Deuteranopia (Red-Green)"])
    assert sim.size == (32, 32)
    r, g, b = sim.getpixel((0, 0))
    # Pure red shifts strongly toward yellow-olive under deuteranopia (g rises significantly)
    assert g > 80 and r > 100


def test_pillar_f_forensic_audit_and_atomic_scrub(tmp_path: Path):
    # Create a PNG carrying hidden PNG text metadata
    png_buf = io.BytesIO()
    meta = PngImagePlugin.PngInfo()
    meta.add_text("Author", "Confidential Analyst")
    Image.new("RGB", (40, 40), (30, 64, 175)).save(png_buf, format="PNG", pnginfo=meta)

    # Create a nested embedded .xlsx containing a veryHidden sheet + docProps author + forbidden text
    nested_xlsx = io.BytesIO()
    with zipfile.ZipFile(nested_xlsx, "w", compression=zipfile.ZIP_DEFLATED) as z_in:
        z_in.writestr(
            "docProps/core.xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
            'xmlns:dc="http://purl.org/dc/elements/1.1/">'
            "<dc:creator>Secret Author</dc:creator></cp:coreProperties>",
        )
        z_in.writestr(
            "xl/workbook.xml",
            '<?xml version="1.0" encoding="UTF-8"?><workbook><sheets>'
            '<sheet name="Public" sheetId="1"/><sheet name="RawClientSalaries" sheetId="2" state="veryHidden"/>'
            "</sheets></workbook>",
        )
        z_in.writestr("xl/pivotCache/pivotCacheDefinition1.xml", "<pivotCacheDefinition/>")
        z_in.writestr("xl/sharedStrings.xml", "<sst><si><t>Project Phoenix Leak</t></si></sst>")

    # Wrap everything into a synthetic .pptx package
    dirty_pptx = tmp_path / "dirty_deck.pptx"
    with zipfile.ZipFile(dirty_pptx, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(
            "docProps/core.xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
            'xmlns:dc="http://purl.org/dc/elements/1.1/">'
            "<dc:creator>Jane Doe</dc:creator><cp:lastModifiedBy>John Smith</cp:lastModifiedBy></cp:coreProperties>",
        )
        zf.writestr(
            "docProps/app.xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
            "<Company>Acme Internal Corp</Company></Properties>",
        )
        zf.writestr(
            "docProps/custom.xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties">'
            '<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="ClientID"/></Properties>',
        )
        zf.writestr("ppt/media/image1.png", png_buf.getvalue())
        zf.writestr("ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx", nested_xlsx.getvalue())
        zf.writestr(
            "ppt/slides/_rels/slide1.xml.rels",
            '<?xml version="1.0" encoding="UTF-8"?><Relationships>'
            '<Relationship Id="rId1" Target="file:///Users/jdoe/Desktop/secret.xlsx"/></Relationships>',
        )

    rep = forensic_audit_ooxml(dirty_pptx, custom_patterns=["Project Phoenix"])
    channels = {f.channel for f in rep.findings}
    assert "DOC_PROPERTIES" in channels
    assert "IMAGE_EXIF" in channels
    assert "EMBEDDED_WORKBOOK" in channels
    assert "HIDDEN_SHEET" in channels
    assert "PIVOT_CACHE" in channels
    assert "EXTERNAL_RELS" in channels
    assert "PII_PATTERN" in channels

    # Scrub metadata atomically and confirm properties + EXIF + nested docProps are wiped cleanly
    clean_pptx = tmp_path / "clean_deck.pptx"
    scrub_res = scrub_ooxml_metadata(dirty_pptx, clean_pptx)
    assert scrub_res.properties_cleared >= 4  # outer core(2) + app(1) + custom(1) + nested core(1)
    assert scrub_res.images_scrubbed == 1
    assert scrub_res.embedded_archives_scrubbed == 1

    rep_after = forensic_audit_ooxml(clean_pptx)
    channels_after = {f.channel for f in rep_after.findings}
    assert "DOC_PROPERTIES" not in channels_after
    assert "IMAGE_EXIF" not in channels_after
