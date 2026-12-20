"""Tests for Excel candidate matching and CTC details."""

from __future__ import annotations

import io
import sys
from pathlib import Path

import pymupdf as fitz
from openpyxl import Workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from candidates import load_candidate_sheet, match_candidate  # noqa: E402
from redactor import extract_text, process_pdf  # noqa: E402


def _excel_bytes(rows: list[list[str]]) -> bytes:
    workbook = Workbook()
    sheet = workbook.active
    sheet.append(["Candidate Name", "Total Experience", "Present CTC", "Expected CTC", "Notice Period"])
    for row in rows:
        sheet.append(row)
    buffer = io.BytesIO()
    workbook.save(buffer)
    return buffer.getvalue()


def _pdf_with_text(lines: list[str]) -> bytes:
    doc = fitz.open()
    page = doc.new_page()
    y = 72
    for line in lines:
        page.insert_text((72, y), line, fontsize=12)
        y += 18
    data = doc.tobytes()
    doc.close()
    return data


def test_loads_candidate_sheet_format():
    candidates = load_candidate_sheet(
        _excel_bytes(
            [
                ["Jane Doe", "6 years", "12 LPA", "16 LPA", "30 days"],
                ["John Smith", "8 years", "18 LPA", "22 LPA", "Immediate"],
            ]
        )
    )
    assert [item.name for item in candidates] == ["Jane Doe", "John Smith"]
    assert candidates[0].present_ctc == "12 LPA"
    assert candidates[1].notice_period == "Immediate"


def test_matches_name_in_resume_and_filename():
    candidates = load_candidate_sheet(
        _excel_bytes([["Jane Doe", "6 years", "12 LPA", "16 LPA", "30 days"]])
    )
    resume = "Jane Doe\nElectrical Engineer\nEmail: jane.doe@example.com"
    matched = match_candidate(resume, "Naukri_JaneDoe[6y_0m].pdf", candidates)
    assert matched is not None
    assert matched.name == "Jane Doe"
    assert matched.expected_ctc == "16 LPA"


def test_matches_short_resume_name_to_full_excel_name():
    candidates = load_candidate_sheet(
        _excel_bytes(
            [
                ["Ajaykumar Manubhai Parmar", "6 years", "12 LPA", "16 LPA", "30 days"],
                ["Arjun Amitbhai Rathod", "8 years", "18 LPA", "22 LPA", "60 days"],
            ]
        )
    )
    ajay = match_candidate("Ajay M Parmar\nElectrical Engineer", "resume.pdf", candidates)
    arjun = match_candidate("ARJUN RATHOD\nHR Manager", "cv.pdf", candidates)
    assert ajay is not None and ajay.name == "Ajaykumar Manubhai Parmar"
    assert arjun is not None and arjun.name == "Arjun Amitbhai Rathod"


def test_does_not_match_on_last_name_alone():
    candidates = load_candidate_sheet(
        _excel_bytes([["Ajaykumar Manubhai Parmar", "6 years", "12 LPA", "16 LPA", "30 days"]])
    )
    assert match_candidate("Priya Parmar\nEngineer", "resume.pdf", candidates) is None


def test_appends_ctc_details_to_pdf():
    pdf = _pdf_with_text(
        [
            "Jane Doe",
            "Email: jane.doe@example.com",
            "Mobile: +91 98765 43210",
        ]
    )
    out, report = process_pdf(
        pdf,
        candidate_details={
            "name": "Jane Doe",
            "present_ctc": "12 LPA",
            "expected_ctc": "16 LPA",
            "notice_period": "30 days",
        },
    )
    text = extract_text(out)
    assert "jane.doe@example.com" not in text
    assert "Present CTC: 12 LPA" in text
    assert "Expected CTC: 16 LPA" in text
    assert "Notice Period: 30 days" in text
    assert report.details_added
    assert report.candidate_name == "Jane Doe"
    assert report.details_page == 0


def _two_page_pdf_with_footer() -> bytes:
    doc = fitz.open()
    page1 = doc.new_page()
    page1.insert_text((72, 72), "Jane Doe", fontsize=12)
    page1.insert_text((72, 96), "Email: jane.doe@example.com", fontsize=12)
    page1.insert_text((72, 800), "Jane Doe  |  Page 1", fontsize=9)
    page2 = doc.new_page()
    page2.insert_text((72, 72), "Experience", fontsize=12)
    page2.insert_text((72, 98), "Project work ends here with space below.", fontsize=12)
    page2.insert_text((72, 800), "Jane Doe  |  Page 2", fontsize=9)
    data = doc.tobytes()
    doc.close()
    return data


def test_ctc_details_stay_on_last_page_when_space_remains():
    out, report = process_pdf(
        _two_page_pdf_with_footer(),
        candidate_details={
            "name": "Jane Doe",
            "present_ctc": "12 LPA",
            "expected_ctc": "16 LPA",
            "notice_period": "30 days",
        },
    )
    assert report.pages == 2
    assert report.details_page == 1
    doc = fitz.open(stream=out, filetype="pdf")
    try:
        page_text = doc[1].get_text()
    finally:
        doc.close()
    assert "Present CTC: 12 LPA" in page_text
    assert "Expected CTC: 16 LPA" in page_text
    assert "Notice Period: 30 days" in page_text


def test_ctc_details_use_new_page_when_last_page_is_full():
    doc = fitz.open()
    page = doc.new_page()
    y = 72
    while y < 760:
        page.insert_text((72, y), "Resume content line", fontsize=12)
        y += 16
    pdf = doc.tobytes()
    doc.close()

    out, report = process_pdf(
        pdf,
        candidate_details={
            "name": "Jane Doe",
            "present_ctc": "12 LPA",
            "expected_ctc": "16 LPA",
            "notice_period": "30 days",
        },
    )
    assert report.pages == 2
    assert report.details_page == 1
    text = extract_text(out)
    assert "Present CTC: 12 LPA" in text
