"""Read candidate CTC details from Excel and match them to resume PDFs."""

from __future__ import annotations

import io
import re
from dataclasses import dataclass

from openpyxl import load_workbook

HEADER_ALIASES = {
    "candidate_name": {"candidate name", "name", "candidate"},
    "total_experience": {"total experience", "experience", "work experience"},
    "present_ctc": {"present ctc", "current ctc", "ctc"},
    "expected_ctc": {"expected ctc"},
    "notice_period": {"notice period", "notice"},
}


@dataclass(frozen=True)
class CandidateDetails:
    name: str
    present_ctc: str
    expected_ctc: str
    notice_period: str
    total_experience: str = ""


def _cell_text(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def _normalize_header(value: object) -> str:
    return re.sub(r"\s+", " ", _cell_text(value).lower())


def compact_text(value: str) -> str:
    return re.sub(r"[^a-z0-9]", "", value.lower())


NAME_SUFFIXES = ("kumar", "bhai", "ben", "lal")


def name_tokens(value: str) -> list[str]:
    return [token for token in re.findall(r"[a-z0-9]+", value.lower()) if len(token) >= 2]


def name_initials(value: str) -> set[str]:
    return {token for token in re.findall(r"[a-z0-9]+", value.lower()) if len(token) == 1}


def first_names_align(left: str, right: str) -> bool:
    if not left or not right:
        return False
    if left == right:
        return True
    for suffix in NAME_SUFFIXES:
        if left == right + suffix or right == left + suffix:
            return True
    return False


def _score_candidate(candidate: CandidateDetails, resume_text: str, filename: str) -> int:
    tokens = name_tokens(candidate.name)
    if not tokens:
        return 0

    first, last = tokens[0], tokens[-1]
    compact_name = compact_text(candidate.name)
    compact_resume = compact_text(resume_text)
    compact_filename = compact_text(filename)
    resume_tokens = set(name_tokens(resume_text))
    resume_initials = name_initials(resume_text)

    score = 0
    if compact_name and compact_name in compact_resume:
        score += 20
    if compact_name and compact_name in compact_filename:
        score += 18
    if first != last and compact_text(first + last) in compact_resume:
        score += 14
    if first != last and first in compact_filename and last in compact_filename:
        score += 10

    first_hit = any(first_names_align(first, token) for token in resume_tokens)
    last_hit = last in resume_tokens or (len(last) >= 4 and last in compact_resume)
    if first_hit and last_hit:
        score += 12
        for middle in tokens[1:-1]:
            if middle in resume_tokens or middle[:1] in resume_initials:
                score += 2
                break
    return score


def load_candidate_sheet(excel_bytes: bytes) -> list[CandidateDetails]:
    workbook = load_workbook(io.BytesIO(excel_bytes), data_only=True, read_only=True)
    try:
        sheet = workbook[workbook.sheetnames[0]]
        rows = sheet.iter_rows(values_only=True)
        header = next(rows, None)
        if not header:
            raise ValueError("The Excel sheet is empty.")

        columns: dict[str, int] = {}
        for index, cell in enumerate(header):
            label = _normalize_header(cell)
            for field, aliases in HEADER_ALIASES.items():
                if label in aliases and field not in columns:
                    columns[field] = index

        missing = [field for field in ("candidate_name", "present_ctc", "expected_ctc", "notice_period") if field not in columns]
        if missing:
            raise ValueError(
                "The Excel sheet must include Candidate Name, Present CTC, Expected CTC, and Notice Period."
            )

        candidates: list[CandidateDetails] = []
        for row in rows:
            if row is None:
                continue
            name = _cell_text(row[columns["candidate_name"]] if columns["candidate_name"] < len(row) else "")
            if not name:
                continue
            candidates.append(
                CandidateDetails(
                    name=name,
                    total_experience=_cell_text(row[columns["total_experience"]] if "total_experience" in columns and columns["total_experience"] < len(row) else ""),
                    present_ctc=_cell_text(row[columns["present_ctc"]] if columns["present_ctc"] < len(row) else ""),
                    expected_ctc=_cell_text(row[columns["expected_ctc"]] if columns["expected_ctc"] < len(row) else ""),
                    notice_period=_cell_text(row[columns["notice_period"]] if columns["notice_period"] < len(row) else ""),
                )
            )
        if not candidates:
            raise ValueError("The Excel sheet has no candidate rows.")
        return candidates
    finally:
        workbook.close()


def match_candidate(
    resume_text: str,
    filename: str,
    candidates: list[CandidateDetails],
) -> CandidateDetails | None:
    scored: list[tuple[int, CandidateDetails]] = []
    for candidate in candidates:
        score = _score_candidate(candidate, resume_text, filename)
        if score >= 12:
            scored.append((score, candidate))

    if not scored:
        return None
    scored.sort(key=lambda item: (item[0], len(compact_text(item[1].name))), reverse=True)
    best_score, best = scored[0]
    ties = [candidate for score, candidate in scored if score == best_score and candidate.name != best.name]
    if ties:
        return None
    return best
