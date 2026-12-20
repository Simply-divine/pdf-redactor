"""Tests for deterministic email/phone redaction on text PDFs."""

from __future__ import annotations

import io
import re
import sys
from pathlib import Path

import pymupdf as fitz
import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from redactor import ScannedPdfError, extract_text, process_pdf  # noqa: E402


def _pdf_with_text(lines: list[str], *, split_chars: bool = False) -> bytes:
    doc = fitz.open()
    page = doc.new_page()
    y = 72
    for line in lines:
        if split_chars:
            font = fitz.Font("helv")
            x = 72
            for ch in line:
                page.insert_text((x, y), ch, fontsize=12)
                x += font.text_length(ch, fontsize=12) + 1.4
        else:
            page.insert_text((72, y), line, fontsize=12)
        y += 18
    data = doc.tobytes()
    doc.close()
    return data


def _image_only_pdf() -> bytes:
    doc = fitz.open()
    page = doc.new_page()
    pix = fitz.Pixmap(fitz.csRGB, fitz.IRect(0, 0, 200, 200), 1)
    pix.clear_with(255)
    page.insert_image(page.rect, pixmap=pix)
    data = doc.tobytes()
    doc.close()
    return data


def test_redacts_common_contact_formats():
    pdf = _pdf_with_text(
        [
            "Jane Doe",
            "Email: jane.doe+cv@example.com",
            "Mobile: +91 98765 43210",
            "Alt: (415) 555-2671",
            "Year 2020  PIN 391410  CGPA 7.74",
            "Joined 03/05/2021",
            "Degree B.Tech",
        ]
    )
    out, report = process_pdf(pdf, default_region="IN")
    text = extract_text(out)
    assert "jane.doe+cv@example.com" not in text
    assert "98765" not in text
    assert "555-2671" not in text
    assert "Jane Doe" in text
    assert "2020" in text
    assert "391410" in text
    assert "B.Tech" in text
    assert report.emails
    assert report.phones


def test_keeps_websites_and_degree_labels():
    pdf = _pdf_with_text(
        [
            "Jane Doe",
            "Email: jane.doe@example.com",
            "LinkedIn: https://www.linkedin.com/in/jane-doe",
            "Site: https://janedoe.dev/portfolio",
            "Degree B.Tech from GTU",
            "Company site alembic.co.in",
        ]
    )
    out, report = process_pdf(pdf)
    text = extract_text(out)
    assert "jane.doe@example.com" not in text
    assert "https://www.linkedin.com/in/jane-doe" in text
    assert "https://janedoe.dev/portfolio" in text
    assert "B.Tech" in text
    assert "alembic.co.in" in text
    assert report.emails


def test_redacts_character_split_text():
    pdf = _pdf_with_text(
        ["Contact hidden@example.org or 9123456780 for details"],
        split_chars=True,
    )
    out, _report = process_pdf(pdf, default_region="IN")
    text = extract_text(out)
    assert "hidden@example.org" not in text
    assert "9123456780" not in text
    assert "Contact" in text
    assert "details" in text


def test_redacts_letter_spaced_email():
    doc = fitz.open()
    page = doc.new_page()
    page.insert_text((72, 72), "Mail h i d d e n @ e x a m p l e . o r g now", fontsize=12)
    pdf = doc.tobytes()
    doc.close()
    out, report = process_pdf(pdf)
    text = extract_text(out)
    assert "example" not in text.replace(" ", "")
    assert "Mail" in text
    assert report.emails


def test_redacts_mailto_link_with_label():
    doc = fitz.open()
    page = doc.new_page()
    page.insert_text((72, 72), "Write to me", fontsize=12)
    page.insert_link(
        {
            "kind": fitz.LINK_URI,
            "from": fitz.Rect(72, 60, 160, 78),
            "uri": "mailto:secret.person@company.com",
        }
    )
    pdf = doc.tobytes()
    doc.close()

    out, report = process_pdf(pdf)
    result = fitz.open(stream=out, filetype="pdf")
    try:
        links = result[0].get_links()
        assert not any((link.get("uri") or "").startswith("mailto:") for link in links)
    finally:
        result.close()
    assert any("secret.person@company.com" in email for email in report.emails)


def _fill_stroke_pdf() -> bytes:
    doc = fitz.open()
    page = doc.new_page()
    page.insert_text((72, 72), "HEADING LINE", fontsize=16)
    page.insert_text((72, 100), "Email: jane.doe@example.com", fontsize=12)
    raw = page.read_contents().decode("latin1")
    raw = re.sub(r"(/[^\s]+)\s+([0-9.]+)\s+Tf", r"\1 \2 Tf 2 Tr 0.28 w", raw)
    page.parent.update_stream(page.get_contents()[0], raw.encode("latin1"))
    data = doc.tobytes()
    doc.close()
    return data


def _dark_pixel_ratio(pdf_bytes: bytes) -> float:
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    try:
        pix = doc[0].get_pixmap(matrix=fitz.Matrix(2, 2), clip=fitz.Rect(60, 50, 260, 90), alpha=False)
    finally:
        doc.close()
    samples = pix.samples
    dark = sum(1 for i in range(0, len(samples), 3) if samples[i] < 80)
    return dark / max(pix.width * pix.height, 1)


def test_keeps_fill_stroke_text_weight():
    pdf = _fill_stroke_pdf()
    out, report = process_pdf(pdf)
    text = extract_text(out)
    assert "jane.doe@example.com" not in text
    assert "HEADING LINE" in text
    assert report.emails

    doc = fitz.open(stream=out, filetype="pdf")
    try:
        content = doc[0].read_contents().decode("latin1", errors="ignore")
    finally:
        doc.close()
    assert "2 Tr" in content or "2Tr" in content.replace(" ", "")
    assert "0.28 w" in content or "0.28w" in content.replace(" ", "")
    assert _dark_pixel_ratio(out) < _dark_pixel_ratio(pdf) * 1.25


def test_rejects_scanned_pdf():
    with pytest.raises(ScannedPdfError):
        process_pdf(_image_only_pdf())
