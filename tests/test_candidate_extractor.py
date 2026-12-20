
"""Tests for PDF resume candidate extraction and Excel export."""
import io
import sys
from pathlib import Path
import pymupdf as fitz
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from candidate_extractor import extract_candidate, build_candidate_workbook

def make_pdf(lines):
    doc = fitz.open()
    page = doc.new_page()
    y = 72
    for line in lines:
        page.insert_text((72, y), line, fontsize=11)
        y += 20
    data = doc.tobytes()
    doc.close()
    return data

def test_extracts_labelled_candidate_fields():
    pdf = make_pdf([
        "Priya Sharma", "Qualification: B.Tech Computer Science",
        "Current Company: Acme Technologies", "Current Designation: Senior Developer",
        "Current Location: Hyderabad", "Total Experience: 7 years",
        "Current CTC: 12 LPA", "Expected CTC: 16 LPA", "Notice Period: 30 days",
    ])
    record = extract_candidate(pdf, "priya.pdf")
    assert record.candidate_name == "Priya Sharma"
    assert record.qualification == "B.Tech Computer Science"
    assert record.current_company_name == "Acme Technologies"
    assert record.current_company_designation == "Senior Developer"
    assert record.current_location == "Hyderabad"
    assert record.total_experience == "7 years"
    assert record.annual_salary == "12 LPA"
    assert record.expected_ctc == "16 LPA"
    assert record.notice_period == "30 days"

def test_workbook_has_nine_requested_columns():
    record = extract_candidate(make_pdf(["Jane Doe", "Expected CTC: 18 LPA"]), "jane.pdf")
    output = build_candidate_workbook([record])
    wb = load_workbook(io.BytesIO(output), read_only=True)
    ws = wb["Candidates"]
    assert [cell.value for cell in ws[1]] == [
        "Candidate Name", "Qualification", "Current Company Name",
        "Current Company Designation", "Current Location", "Total Experience",
        "Annual Salary", "Expected CTC", "Notice Period",
    ]
    assert ws["A2"].value == "Jane Doe"
    assert ws["H2"].value == "18 LPA"
    wb.close()


def test_sensitive_workbook_includes_phone_and_email_only_in_sensitive_export():
    record = extract_candidate(make_pdf(["Jane Doe"]), "jane.pdf")
    record.phone_number = "+91 98765 43210"
    record.email = "jane@example.com"

    sensitive = load_workbook(io.BytesIO(build_candidate_workbook([record], include_sensitive=True)), read_only=True)
    sensitive_ws = sensitive["Candidates"]
    assert [cell.value for cell in sensitive_ws[1]][-2:] == ["Phone Number", "Email"]
    assert [cell.value for cell in sensitive_ws[2]][-2:] == ["+91 98765 43210", "jane@example.com"]
    sensitive.close()

    standard = load_workbook(io.BytesIO(build_candidate_workbook([record])), read_only=True)
    standard_ws = standard["Candidates"]
    assert standard_ws.max_column == 9
    assert [cell.value for cell in standard_ws[1]] == [
        "Candidate Name", "Qualification", "Current Company Name",
        "Current Company Designation", "Current Location", "Total Experience",
        "Annual Salary", "Expected CTC", "Notice Period",
    ]
    standard.close()
