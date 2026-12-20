"""Extract candidate profile fields from resume text and write them to Excel."""

from __future__ import annotations

import io
import re
from dataclasses import dataclass

from openpyxl import Workbook

from redactor import extract_text

EXCEL_COLUMNS = [
    "Candidate Name",
    "Qualification",
    "Current Company name",
    "Current Company designation",
    "Current location",
    "Total Experience",
    "Annual Salary",
    "Expected CTC",
    "Notice Period",
]

DEGREE_RANKS: list[tuple[int, re.Pattern[str], str]] = [
    (100, re.compile(r"\b(ph\.?\s*d|doctorate)\b", re.I), "PhD"),
    (90, re.compile(r"\b(m\.?\s*tech|m\.?\s*e\.?|mba|m\.?\s*s\.?\s*w|msw|mca|m\.?\s*sc|m\.?\s*com|m\.?\s*a\.?|ll\.?\s*m)\b", re.I), ""),
    (80, re.compile(r"\b(b\.?\s*tech|b\.?\s*e\.?|b\.?\s*sc|b\.?\s*com|b\.?\s*a\.?|bba|bca|ll\.?\s*b)\b", re.I), ""),
    (70, re.compile(r"\b(pgd|post graduate diploma|pg diploma)\b", re.I), "Post Graduate Diploma"),
    (60, re.compile(r"\b(diploma(?:\s+engg\.?)?|polytechnic)\b", re.I), "Diploma"),
    (50, re.compile(r"\b(h\.?\s*r\.?\s*m\.?|hrm)\b", re.I), "HRM"),
    (40, re.compile(r"\b(iti)\b", re.I), "ITI"),
    (30, re.compile(r"\b(h\.?\s*s\.?\s*c\.?|hsc|12th|higher secondary)\b", re.I), "HSC"),
    (20, re.compile(r"\b(s\.?\s*s\.?\s*c\.?|ssc|10th)\b", re.I), "SSC"),
]

SECTION_HEADERS = re.compile(
    r"^(educational credentials|education qualification|education|qualification|"
    r"professional experience|work experience|experience|employment|"
    r"personal detail|additional information|technical skills|declaration)\b",
    re.I,
)
PRESENT_RE = re.compile(r"\b(present|current|till\s*date|till\s*now|to\s*date|ongoing)\b", re.I)
DATE_RANGE_RE = re.compile(
    r"("
    r"(?:\d{1,2}(?:st|nd|rd|th)?\s+)?"
    r"(?:jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\.?\s+"
    r"(?:\d{1,2}(?:st|nd|rd|th)?,?\s+)?"
    r"\d{4}"
    r"|\d{1,2}[/-]\d{1,2}[/-]\d{2,4}"
    r"|\d{4}"
    r")"
    r"\s*[-–to]+\s*"
    r"("
    r"(?:\d{1,2}(?:st|nd|rd|th)?\s+)?"
    r"(?:jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\.?\s+"
    r"(?:\d{1,2}(?:st|nd|rd|th)?,?\s+)?"
    r"\d{4}"
    r"|\d{1,2}[/-]\d{1,2}[/-]\d{2,4}"
    r"|\d{4}"
    r"|present|current|till\s*date|till\s*now|to\s*date"
    r")",
    re.I,
)
COMPANY_HINT_RE = re.compile(
    r"\b(pvt\.?\s*ltd\.?|private limited|limited|ltd\.?|llp|inc\.?|corp\.?|company|services|industries|pharmaceutical)\b",
    re.I,
)
DESIGNATION_HINT_RE = re.compile(
    r"\b(manager|engineer|officer|executive|assistant|associate|lead|head|director|"
    r"consultant|specialist|analyst|technician|supervisor|admin|hr|developer)\b",
    re.I,
)
LOCATION_RE = re.compile(
    r"\b([A-Z][A-Za-z]+(?:\s+[A-Z][A-Za-z]+)?),\s*"
    r"(Gujarat|Maharashtra|Rajasthan|Delhi|Karnataka|Tamil Nadu|Telangana|"
    r"Uttar Pradesh|Madhya Pradesh|West Bengal|Punjab|Haryana|Kerala|Goa|"
    r"Andhra Pradesh|India)\b"
)
INDIAN_CITIES = {
    "vadodara", "baroda", "ahmedabad", "surat", "mumbai", "navi mumbai", "pune",
    "delhi", "new delhi", "bengaluru", "bangalore", "hyderabad", "chennai",
    "kolkata", "noida", "gurgaon", "gurugram", "jaipur", "lucknow", "indore",
    "ankleshwar", "bharuch", "anand", "karjan", "goa",
}


@dataclass
class ResumeProfile:
    candidate_name: str = ""
    qualification: str = ""
    current_company: str = ""
    current_designation: str = ""
    current_location: str = ""
    total_experience: str = ""
    annual_salary: str = ""
    expected_ctc: str = ""
    notice_period: str = ""

    def as_row(self) -> list[str]:
        return [
            self.candidate_name,
            self.qualification,
            self.current_company,
            self.current_designation,
            self.current_location,
            self.total_experience,
            self.annual_salary,
            self.expected_ctc,
            self.notice_period,
        ]

    def as_dict(self) -> dict[str, str]:
        return {
            "Candidate Name": self.candidate_name,
            "Qualification": self.qualification,
            "Current Company name": self.current_company,
            "Current Company designation": self.current_designation,
            "Current location": self.current_location,
            "Total Experience": self.total_experience,
            "Annual Salary": self.annual_salary,
            "Expected CTC": self.expected_ctc,
            "Notice Period": self.notice_period,
        }


def _clean_lines(text: str) -> list[str]:
    lines = []
    for raw in text.replace("\r", "\n").split("\n"):
        line = re.sub(r"\s+", " ", raw).strip(" \t•●▪◦*-–>\uf0b7\uf076\uf0d8")
        if line:
            lines.append(line)
    return lines


def _looks_like_name(line: str) -> bool:
    if not line or len(line) > 60 or any(ch.isdigit() for ch in line):
        return False
    if "@" in line or "http" in line.lower():
        return False
    words = [w for w in re.split(r"\s+", line) if w]
    if not 2 <= len(words) <= 6:
        return False
    letters = sum(ch.isalpha() or ch in " .'" for ch in line)
    return letters / max(len(line), 1) > 0.85


def _name_from_filename(filename: str) -> str:
    stem = re.sub(r"\.pdf$", "", filename, flags=re.I)
    stem = re.sub(r"^naukri[_\s-]*", "", stem, flags=re.I)
    stem = re.sub(r"\[\d+y[_\s-]*\d+m\]", "", stem, flags=re.I)
    stem = re.sub(r"\(\d+\)$", "", stem).strip(" _-")
    if not stem:
        return ""
    if " " in stem:
        return stem
    parts = re.findall(r"[A-Z]?[a-z]+|[A-Z]+(?![a-z])", stem)
    if len(parts) >= 2:
        return " ".join(part.capitalize() if part.islower() or part.isupper() else part for part in parts)
    return stem


def extract_name(lines: list[str], filename: str) -> str:
    for index, line in enumerate(lines[:12]):
        if re.fullmatch(r"name\s*:?\s*-?", line, re.I) and index + 1 < len(lines):
            candidate = lines[index + 1]
            if _looks_like_name(candidate) or len(candidate.split()) >= 2:
                return candidate.title() if candidate.isupper() else candidate
        labeled = re.match(r"name\s*:?\s*-?\s*(.+)$", line, re.I)
        if labeled and labeled.group(1).strip(" -"):
            value = labeled.group(1).strip()
            return value.title() if value.isupper() else value

    for line in lines[:8]:
        cleaned = re.sub(r"\([^)]*\)", "", line).strip(" |")
        cleaned = cleaned.split("|")[0].strip()
        if _looks_like_name(cleaned):
            return cleaned.title() if cleaned.isupper() else cleaned
    return _name_from_filename(filename)


def _normalize_degree(raw: str) -> str:
    text = re.sub(r"\s+", " ", raw).strip(" .")
    aliases = {
        "msw": "M.S.W",
        "m.s.w": "M.S.W",
        "mba": "MBA",
        "llb": "LL.B",
        "ll.b": "LL.B",
        "bcom": "B.Com",
        "b.com": "B.Com",
        "ba": "B.A",
        "b.a": "B.A",
        "btech": "B.Tech",
        "b.tech": "B.Tech",
        "hsc": "HSC",
        "h.s.c": "HSC",
        "ssc": "SSC",
        "hrm": "HRM",
        "h.r.m": "HRM",
        "iti": "ITI",
    }
    key = re.sub(r"[^a-z.]", "", text.lower())
    return aliases.get(key, text)


def extract_qualification(lines: list[str], text: str) -> str:
    haystack_lines = lines[:]
    start = next((i for i, line in enumerate(lines) if re.search(r"educat|qualification", line, re.I)), None)
    if start is not None:
        haystack_lines = lines[start:start + 40]

    best_rank = -1
    best_value = ""
    blob = "\n".join(haystack_lines) + "\n" + text
    for rank, pattern, fallback in DEGREE_RANKS:
        match = pattern.search(blob)
        if not match:
            continue
        value = fallback or _normalize_degree(match.group(0))
        for line in haystack_lines:
            if pattern.search(line) and not SECTION_HEADERS.match(line):
                cleaned = re.sub(r"^[•\-\d.\s]+", "", line).strip()
                cleaned = re.split(r"\s+[—–-]\s+\d{4}|\s{2,}", cleaned)[0].strip(" ,")
                if 2 < len(cleaned) <= 110:
                    value = cleaned
                    break
        if rank > best_rank:
            best_rank = rank
            best_value = value
    return best_value


def _section_lines(lines: list[str], start_pat: str, end_pats: tuple[str, ...]) -> list[str]:
    start = next((i for i, line in enumerate(lines) if re.search(start_pat, line, re.I)), None)
    if start is None:
        return []
    end = len(lines)
    for i in range(start + 1, len(lines)):
        if any(re.search(pat, lines[i], re.I) for pat in end_pats):
            end = i
            break
    return lines[start + 1:end]


def _clean_company(value: str) -> str:
    value = re.sub(r"\s+", " ", value).strip(" -|,")
    value = re.sub(r"\([^)]*(?:from|to|year)[^)]*\)", "", value, flags=re.I)
    value = re.sub(r"\([^)]*$", "", value)
    return value.strip(" -|,")


def _split_company_designation(line: str) -> tuple[str, str]:
    if "|" in line:
        left, right = [part.strip() for part in line.split("|", 1)]
        right = right.split("|")[0].strip()
        if DESIGNATION_HINT_RE.search(left) and not COMPANY_HINT_RE.search(left):
            return "", left
        if COMPANY_HINT_RE.search(left) or not DESIGNATION_HINT_RE.search(left):
            location_like = right.lower() in INDIAN_CITIES or bool(LOCATION_RE.search(right))
            return left, "" if location_like else right
    paren = re.match(r"(.+?)\s*\(([^)]+)\)\s*$", line)
    if paren and DESIGNATION_HINT_RE.search(paren.group(2)):
        return _clean_company(paren.group(1)), paren.group(2).strip()
    if paren and COMPANY_HINT_RE.search(paren.group(1)):
        return _clean_company(paren.group(1)), ""
    return "", ""


def extract_current_role(lines: list[str], text: str) -> tuple[str, str]:
    current_match = re.search(
        r"currently working (?:with|in|at)\s+(.+?)(?:\s+from\s+|\s+since\s+|$)",
        text,
        re.I,
    )
    company = _clean_company(current_match.group(1)) if current_match else ""
    designation = ""

    experience = _section_lines(
        lines,
        r"^(professional experience|work experience|experience|employment)\b",
        (r"^(education|educational|declaration|references|additional information)\b",),
    )
    merged: list[str] = []
    for line in experience:
        if merged and (
            merged[-1].lower().endswith(("till", "to", "from", "-"))
            or line.lower() in {"date", "date)", "present"}
        ):
            merged[-1] = f"{merged[-1]} {line}"
        else:
            merged.append(line)
    experience = merged
    jobs: list[dict[str, str]] = []
    pending_company = ""
    pending_designation = ""
    for index, line in enumerate(experience):
        company_part, designation_part = _split_company_designation(line)
        if company_part:
            pending_company = _clean_company(company_part)
            if designation_part:
                pending_designation = designation_part
        elif designation_part:
            pending_designation = designation_part
        elif COMPANY_HINT_RE.search(line) and not DATE_RANGE_RE.search(line) and len(line) < 110:
            pending_company = _clean_company(re.sub(r"^[>\-•]+\s*", "", line))
        elif DESIGNATION_HINT_RE.search(line) and not DATE_RANGE_RE.search(line) and len(line) < 80:
            pending_designation = line.split("|")[0].strip()
        labeled = re.match(r"designation\s*:?\s*-?\s*(.+)$", line, re.I)
        if labeled:
            pending_designation = labeled.group(1).strip()

        date_match = DATE_RANGE_RE.search(line) or (PRESENT_RE.search(line) and index > 0)
        if date_match or PRESENT_RE.search(line):
            company_for_job = pending_company
            if not company_for_job and index + 1 < len(experience):
                next_company, _ = _split_company_designation(experience[index + 1])
                if next_company:
                    company_for_job = _clean_company(next_company)
                elif COMPANY_HINT_RE.search(experience[index + 1]):
                    company_for_job = _clean_company(experience[index + 1].split("|")[0])
            jobs.append(
                {
                    "company": company_for_job,
                    "designation": pending_designation,
                    "current": "1" if PRESENT_RE.search(line) or re.search(r"\btill\b", line, re.I) else "",
                }
            )

    current_jobs = [job for job in jobs if job["current"]]
    chosen = current_jobs[0] if current_jobs else (jobs[0] if jobs else None)
    if chosen:
        company = company or chosen["company"]
        designation = chosen["designation"] or designation

    if company and not designation:
        for line in lines[:6]:
            if DESIGNATION_HINT_RE.search(line) and not _looks_like_name(line):
                designation = line.split("|")[0].strip()
                break
    if company:
        company = re.split(r"\s+from\s+", company, flags=re.I)[0].strip()
    return company, designation


def extract_location(lines: list[str], text: str) -> str:
    for line in lines[:15]:
        labeled = re.match(r"(?:current\s+)?location\s*:?\s*-?\s*(.+)$", line, re.I)
        if labeled:
            return labeled.group(1).strip()
        match = LOCATION_RE.search(line)
        if match:
            return match.group(0)
        if "|" in line:
            for part in line.split("|"):
                part = part.strip()
                if part.lower() in INDIAN_CITIES or LOCATION_RE.search(part):
                    return part
    dist = re.search(r"\b(?:dist(?:rict)?|location)\b\s*[.:]?\s*-?\s*([A-Za-z][A-Za-z .]{1,40})", text, re.I)
    if dist:
        city = dist.group(1).split(",")[0].strip(" .")
        if city.lower() in INDIAN_CITIES or (city and len(city.split()) <= 3):
            return city.title() if city.isupper() else city
    for line in lines[:15]:
        if line.lower() in INDIAN_CITIES:
            return line
        match = re.search(
            r"\b(Vadodara|Baroda|Mumbai|Navi Mumbai|Ahmedabad|Surat|Pune|Lucknow|Jaipur)\b",
            line,
            re.I,
        )
        if match and len(line) < 80:
            return match.group(1)
    return ""


def extract_experience(text: str, filename: str) -> str:
    labeled = re.search(
        r"(?:total\s+)?(?:work\s+)?experience\s*:?\s*-?\s*(\d+(?:\.\d+)?\s*\+?\s*(?:years?|yrs?)(?:\s*\d+\s*(?:months?|mos?))?)",
        text,
        re.I,
    )
    if labeled:
        return labeled.group(1).strip()
    summary = re.search(r"(\d+(?:\.\d+)?\s*\+?\s*(?:years?|yrs?)\s+of\s+experience)", text, re.I)
    if summary:
        return summary.group(1).strip()
    file_match = re.search(r"\[(\d+)\s*y[_\s-]*(\d+)\s*m\]", filename, re.I)
    if file_match:
        years, months = int(file_match.group(1)), int(file_match.group(2))
        if months:
            return f"{years} years {months} months"
        return f"{years} years"
    return ""


def _labeled_value(text: str, labels: tuple[str, ...]) -> str:
    for label in labels:
        match = re.search(
            rf"{label}\s*[:\-–]?\s*(.+)",
            text,
            re.I,
        )
        if match:
            value = match.group(1).strip(" -:\t")
            value = re.split(r"\s{2,}|\n", value)[0].strip(" -:")
            if value and value not in {":", "-", "--"}:
                return value
    return ""


def extract_profile(pdf_bytes: bytes, filename: str = "") -> ResumeProfile:
    text = extract_text(pdf_bytes)
    lines = _clean_lines(text)
    company, designation = extract_current_role(lines, text)
    return ResumeProfile(
        candidate_name=extract_name(lines, filename),
        qualification=extract_qualification(lines, text),
        current_company=company,
        current_designation=designation,
        current_location=extract_location(lines, text),
        total_experience=extract_experience(text, filename),
        annual_salary=_labeled_value(
            text,
            (r"current\s*ctc", r"present\s*ctc", r"annual\s*salary", r"current\s*salary", r"ctc"),
        ),
        expected_ctc=_labeled_value(text, (r"expected\s*ctc", r"expected\s*salary")),
        notice_period=_labeled_value(text, (r"notice\s*period", r"notice")),
    )


def profiles_to_excel(profiles: list[ResumeProfile]) -> bytes:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Candidates"
    sheet.append(EXCEL_COLUMNS)
    for profile in profiles:
        sheet.append(profile.as_row())
    buffer = io.BytesIO()
    workbook.save(buffer)
    return buffer.getvalue()


def extract_profiles(files: list[tuple[str, bytes]]) -> list[ResumeProfile]:
    return [extract_profile(pdf_bytes, filename) for filename, pdf_bytes in files]
