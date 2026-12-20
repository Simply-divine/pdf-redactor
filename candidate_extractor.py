
"""Extract structured candidate details from text-based resume PDFs."""
from __future__ import annotations
import io, re, json
from dataclasses import dataclass, asdict
import pymupdf as fitz
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

COLUMNS = [
    "Candidate Name", "Qualification", "Current Company Name",
    "Current Company Designation", "Current Location", "Total Experience",
    "Annual Salary", "Expected CTC", "Notice Period",
]
SENSITIVE_COLUMNS = COLUMNS + ["Phone Number", "Email"]

@dataclass
class CandidateRecord:
    candidate_name: str = ""
    qualification: str = ""
    current_company_name: str = ""
    current_company_designation: str = ""
    current_location: str = ""
    total_experience: str = ""
    annual_salary: str = ""
    expected_ctc: str = ""
    notice_period: str = ""
    phone_number: str = ""
    email: str = ""
    source_file: str = ""

    def row(self):
        return [getattr(self, f) for f in (
            "candidate_name", "qualification", "current_company_name",
            "current_company_designation", "current_location", "total_experience",
            "annual_salary", "expected_ctc", "notice_period")]

    def sensitive_row(self):
        return self.row() + [self.phone_number, self.email]

def extract_pdf_text(pdf_bytes: bytes) -> str:
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    try:
        return "\n".join(page.get_text("text") or "" for page in doc)
    finally:
        doc.close()

def extract_candidate(pdf_bytes: bytes, filename: str = "") -> CandidateRecord:
    """Legacy deterministic parser retained for backwards compatibility and tests."""
    text = extract_pdf_text(pdf_bytes)
    lines = [re.sub(r"\s+", " ", x).strip() for x in text.splitlines() if x.strip()]
    record = CandidateRecord(source_file=filename)
    def labelled(pattern):
        match = re.search(rf"(?im)^\s*(?:{pattern})\s*[:\\-|]\s*(.+?)\s*$", text)
        return re.sub(r"\s+", " ", match.group(1)).strip(" |,;") if match else ""
    record.candidate_name = labelled(r"candidate\s*name|name")
    if not record.candidate_name and lines:
        record.candidate_name = lines[0]
    record.qualification = labelled(r"qualification|education|highest\s+qualification|degree")
    record.current_company_name = labelled(r"current\s+company|present\s+company|organization|organisation|employer")
    record.current_company_designation = labelled(r"current\s+designation|present\s+designation|designation|current\s+role|job\s+title")
    record.current_location = labelled(r"current\s+location|location|based\s+in|address")
    record.total_experience = labelled(r"total\s+(?:work\s+)?experience|professional\s+experience|experience")
    record.annual_salary = labelled(r"annual\s+salary|current\s+(?:salary|ctc)|present\s+ctc|current\s+ctc")
    record.expected_ctc = labelled(r"expected\s+(?:salary|ctc)|expected\s+compensation")
    record.notice_period = labelled(r"notice\s+period|availability|joining\s+time")
    return record


def extract_candidate_ai(pdf_bytes: bytes, filename: str = "", api_key: str = "", model: str = "gpt-4o-mini") -> CandidateRecord:
    """Use an LLM to map resume text into the fixed candidate schema."""
    if not api_key or not api_key.strip():
        raise ValueError("An OpenAI API key is required for AI extraction.")
    text = extract_pdf_text(pdf_bytes)
    if not text.strip():
        raise ValueError("No selectable text found; this appears to be a scanned/image-only PDF. OCR support is not enabled.")
    # Keep requests bounded while retaining the resume's original wording and context.
    text = text[:60000]
    from openai import OpenAI
    client = OpenAI(api_key=api_key.strip())
    fields = [
        "candidate_name", "qualification", "current_company_name",
        "current_company_designation", "current_location", "total_experience",
        "annual_salary", "expected_ctc", "notice_period", "phone_number", "email",
    ]
    prompt = """Extract candidate details from the resume below. Return ONLY a JSON object
with exactly these keys: candidate_name, qualification, current_company_name,
current_company_designation, current_location, total_experience, annual_salary,
expected_ctc, notice_period, phone_number, email.

Rules:
- Interpret varied resume wording and layouts; map equivalent concepts to the requested fields.
- Use only information explicitly supported by the resume. Do not infer or fabricate.
- For missing, ambiguous, or not-current information, use an empty string.
- Current company/designation must describe the candidate's present role, not a past role.
- Preserve salary currency and units as written. Do not calculate or convert compensation.
- Preserve experience wording/value; do not derive it by adding employment dates.
- Qualification may include the highest clearly stated degree and specialization.
- Return plain strings for every value; no markdown or additional keys.

RESUME TEXT:
""" + text
    response = client.chat.completions.create(
        model=model,
        temperature=0,
        response_format={"type": "json_object"},
        messages=[
            {"role": "system", "content": "You extract structured recruiting data accurately and conservatively."},
            {"role": "user", "content": prompt},
        ],
    )
    content = response.choices[0].message.content or "{}"
    try:
        payload = json.loads(content)
    except (TypeError, json.JSONDecodeError) as exc:
        raise ValueError("AI returned invalid structured data. Please retry or review the resume.") from exc
    values = {}
    for field in fields:
        value = payload.get(field, "")
        values[field] = str(value).strip() if value is not None and not isinstance(value, (dict, list)) else ""
    return CandidateRecord(**values, source_file=filename)


def build_candidate_workbook(records: list[CandidateRecord], include_sensitive: bool = False) -> bytes:
    """Build the standard workbook, optionally including contact details."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Candidates"
    columns = SENSITIVE_COLUMNS if include_sensitive else COLUMNS
    ws.append(columns)
    for record in records:
        ws.append(record.sensitive_row() if include_sensitive else record.row())
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="244062")
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    widths = [26, 28, 28, 30, 24, 20, 20, 20, 20] + ([20, 32] if include_sensitive else [])
    for i, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = width
    for row in ws.iter_rows(min_row=2):
        for cell in row: cell.alignment = Alignment(vertical="top", wrap_text=True)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
