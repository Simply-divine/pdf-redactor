"""Streamlit app: upload text PDFs and a candidate Excel sheet, then download the results."""

from __future__ import annotations

import io
import zipfile

import pymupdf as fitz
import streamlit as st
from openpyxl import Workbook

from candidates import load_candidate_sheet, match_candidate
from candidate_extractor import extract_candidate_ai, build_candidate_workbook
from redactor import (
    ScannedPdfError,
    extract_text,
    load_default_logo,
    process_pdf,
    render_page_png,
)

DEFAULT_OPACITY = 0.10


def pdf_page_count(pdf_bytes: bytes) -> int:
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    try:
        return len(doc)
    finally:
        doc.close()


def make_sample_pdf(label: str = "Sample Candidate") -> bytes:
    doc = fitz.open()
    page = doc.new_page()
    lines = [
        label,
        "Email: alex.sample@example.com",
        "Mobile: +91 98765 43210",
        "Alt phone: (415) 555-2671",
        "PIN 391410 and year 2020 should stay.",
        "This is a text PDF used to try the redactor.",
    ]
    y = 72
    for line in lines:
        page.insert_text((72, y), line, fontsize=12)
        y += 22
    page.insert_text((72, 800), f"{label}  |  Page 1", fontsize=9)

    page2 = doc.new_page()
    page2.insert_text((72, 72), "Experience", fontsize=12)
    page2.insert_text((72, 98), "Sample project work ends here, with space left below.", fontsize=12)
    page2.insert_text((72, 800), f"{label}  |  Page 2", fontsize=9)
    data = doc.tobytes()
    doc.close()
    return data


def make_sample_excel() -> bytes:
    workbook = Workbook()
    sheet = workbook.active
    sheet.append(["Candidate Name", "Total Experience", "Present CTC", "Expected CTC", "Notice Period"])
    sheet.append(["Sample Candidate One", "6 years", "12 LPA", "16 LPA", "30 days"])
    sheet.append(["Sample Candidate Two", "8 years", "18 LPA", "22 LPA", "60 days"])
    buffer = io.BytesIO()
    workbook.save(buffer)
    return buffer.getvalue()


def unique_download_name(source_name: str, used: set[str]) -> str:
    name = source_name if source_name.lower().endswith(".pdf") else f"{source_name}.pdf"
    if name not in used:
        used.add(name)
        return name
    stem = name.rsplit(".", 1)[0] or "document"
    index = 2
    candidate = f"{stem}_{index}.pdf"
    while candidate in used:
        index += 1
        candidate = f"{stem}_{index}.pdf"
    used.add(candidate)
    return candidate


def zip_results(results: list[dict]) -> bytes:
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for item in results:
            if item.get("bytes"):
                archive.writestr(item["name"], item["bytes"])
    return buffer.getvalue()


def batch_key(files: list[tuple[str, bytes]], excel_bytes: bytes | None) -> str:
    parts = [f"{name}:{len(data)}" for name, data in files]
    if excel_bytes is not None:
        parts.append(f"excel:{len(excel_bytes)}")
    return "|".join(parts)


st.set_page_config(page_title="PDF Contact Redactor", page_icon="📄", layout="wide")

st.title("PDF Contact Redactor")
st.write(
    "Upload one or more text PDFs and the candidate Excel sheet. Phone numbers and "
    "email addresses are removed from each file, a light logo watermark is added, "
    "and Present CTC, Expected CTC, and Notice Period are written at the end of "
    "each matched CV. Scanned PDFs are not supported yet."
)
st.caption("Files are processed in memory for this session and are not stored.")


with st.sidebar:
    st.header("Settings")
    default_region = st.selectbox(
        "Default phone country",
        options=["IN", "US", "GB", "AE", "SG", "AU", "CA"],
        index=0,
        help="Used for numbers written without a country code.",
    )
    opacity = st.slider(
        "Watermark opacity",
        min_value=0.06,
        max_value=0.35,
        value=DEFAULT_OPACITY,
        step=0.01,
    )
    custom_logo = st.file_uploader("Custom logo (optional)", type=["png", "jpg", "jpeg", "webp"])
    st.caption("If no logo is uploaded, the default Transcend logo is used.")

uploaded_files = st.file_uploader(
    "Upload text PDFs",
    type=["pdf"],
    accept_multiple_files=True,
)

excel_file = st.file_uploader(
    "Upload candidate Excel sheet",
    type=["xlsx"],
    help="Use the columns Candidate Name, Total Experience, Present CTC, Expected CTC, Notice Period.",
)
use_sample = st.button("Try sample PDFs")
if use_sample:
    st.session_state["sample_pdfs"] = [
        ("sample_one.pdf", make_sample_pdf("Sample Candidate One")),
        ("sample_two.pdf", make_sample_pdf("Sample Candidate Two")),
    ]
    st.session_state["sample_excel"] = make_sample_excel()
    st.session_state.pop("results", None)

sources: list[tuple[str, bytes]] = []
excel_bytes: bytes | None = None
if uploaded_files:
    sources = [(uploaded.name, uploaded.getvalue()) for uploaded in uploaded_files]
    st.session_state.pop("sample_pdfs", None)
elif st.session_state.get("sample_pdfs"):
    sources = list(st.session_state["sample_pdfs"])

if excel_file:
    excel_bytes = excel_file.getvalue()
    st.session_state.pop("sample_excel", None)
elif st.session_state.get("sample_excel") and not uploaded_files:
    excel_bytes = st.session_state["sample_excel"]

if not sources:
    st.info("Choose one or more PDFs to begin.")
    st.stop()
if not excel_bytes:
    st.info("Upload the candidate Excel sheet to begin.")
    st.stop()

try:
    candidates = load_candidate_sheet(excel_bytes)
except Exception as exc:
    st.error(f"Could not read the Excel sheet: {exc}")
    st.stop()

with st.expander("Resume PDF → Candidate Excel", expanded=True):
    st.write(
        "Generate two candidate workbooks from the uploaded PDFs and the candidate CTC Excel sheet. "
        "The CTC sheet supplies Total Experience, Annual Salary (Present CTC), Expected CTC, "
        "and Notice Period for candidates matched by name."
    )
    try:
        extraction_api_key = st.secrets["OPENAI_API_KEY"]
    except Exception:
        extraction_api_key = ""

    if st.button("Generate two Excel files", type="primary", key="extract-candidate-details"):
        if not extraction_api_key or not str(extraction_api_key).strip():
            st.error("OpenAI API key is not configured. Please contact the application administrator.")
        else:
            extracted_records = []
            extraction_errors = []
            for uploaded_name, uploaded_bytes in sources:
                try:
                    record = extract_candidate_ai(
                        uploaded_bytes, uploaded_name, str(extraction_api_key), "gpt-4o-mini"
                    )
                    # Enrich the resume extraction with the matching row from the uploaded CTC sheet.
                    resume_text = extract_text(uploaded_bytes)
                    matched_ctc = match_candidate(resume_text, uploaded_name, candidates)
                    if matched_ctc:
                        record.candidate_name = matched_ctc.name or record.candidate_name
                        record.total_experience = matched_ctc.total_experience or record.total_experience
                        record.annual_salary = matched_ctc.present_ctc or record.annual_salary
                        record.expected_ctc = matched_ctc.expected_ctc or record.expected_ctc
                        record.notice_period = matched_ctc.notice_period or record.notice_period
                    extracted_records.append(record)
                except Exception as exc:
                    extraction_errors.append(f"{uploaded_name}: {exc}")
            st.session_state["candidate_extraction_records"] = extracted_records
            st.session_state["candidate_extraction_errors"] = extraction_errors
            st.session_state["candidate_extraction_batch_key"] = batch_key(sources, excel_bytes)

    extraction_is_current = (
        st.session_state.get("candidate_extraction_batch_key") == batch_key(sources, excel_bytes)
    )
    extraction_records = st.session_state.get("candidate_extraction_records", []) if extraction_is_current else []
    extraction_errors = st.session_state.get("candidate_extraction_errors", []) if extraction_is_current else []
    if extraction_records:
        st.success(f"Generated candidate data for {len(extraction_records)} resume(s).")
        import pandas as pd
        extraction_df = pd.DataFrame(
            [record.row() for record in extraction_records],
            columns=[
                "Candidate Name", "Qualification", "Current Company Name",
                "Current Company Designation", "Current Location", "Total Experience",
                "Annual Salary", "Expected CTC", "Notice Period",
            ],
        )
        st.dataframe(extraction_df, width="stretch", hide_index=True)
        download_col1, download_col2 = st.columns(2)
        with download_col1:
            st.download_button(
                "Download sensitive Excel",
                data=build_candidate_workbook(extraction_records, include_sensitive=True),
                file_name="candidate_details_sensitive.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="download-candidate-extraction-sensitive",
            )
            st.caption("Includes phone number and email.")
        with download_col2:
            st.download_button(
                "Download non-sensitive Excel",
                data=build_candidate_workbook(extraction_records, include_sensitive=False),
                file_name="candidate_details.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="download-candidate-extraction-standard",
            )
            st.caption("Excludes phone number and email.")
    for extraction_error in extraction_errors:
        st.warning(extraction_error)

st.write(f"{len(sources)} PDF(s) and {len(candidates)} candidate row(s) ready.")
logo_bytes = custom_logo.getvalue() if custom_logo else load_default_logo()
current_key = batch_key(sources, excel_bytes)

preview_labels = [f"{index}. {name}" for index, (name, _) in enumerate(sources, start=1)]
preview_label = st.selectbox("Preview file", options=preview_labels)
preview_index = preview_labels.index(preview_label)
preview_name, preview_bytes = sources[preview_index]

stored = st.session_state.get("results")
preview_result = None
if stored and stored.get("batch_key") == current_key:
    items = stored.get("items") or []
    if preview_index < len(items):
        preview_result = items[preview_index]

try:
    original_pages = pdf_page_count(preview_bytes)
except Exception as exc:
    st.error(f"Could not read {preview_name}: {exc}")
    st.stop()

processed_pages = original_pages
if preview_result and preview_result.get("report"):
    processed_pages = preview_result["report"].pages
page_count = max(original_pages, processed_pages, 1)
default_page = 0
if preview_result and preview_result.get("report") and preview_result["report"].details_page >= 0:
    default_page = preview_result["report"].details_page
page_labels = [f"Page {index}" for index in range(1, page_count + 1)]
page_label = st.selectbox(
    "Preview page",
    options=page_labels,
    index=min(default_page, page_count - 1),
    key=f"preview-page-{current_key}-{preview_index}-{bool(preview_result and preview_result.get('bytes'))}",
)
preview_page = page_labels.index(page_label)

col_in, col_out = st.columns(2)
with col_in:
    if preview_page < original_pages:
        st.subheader(f"Original (page {preview_page + 1})")
        st.image(render_page_png(preview_bytes, preview_page), width="stretch")
    else:
        st.subheader("Original")
        st.info("This page was added while writing CTC details.")

process = st.button("Redact and watermark", type="primary")
stored = st.session_state.get("results")
if not process and (not stored or stored.get("batch_key") != current_key):
    st.stop()

if process:
    results: list[dict] = []
    used_names: set[str] = set()
    progress = st.progress(0, text="Removing contact details, adding CTC details, and watermarking...")
    for index, (source_name, pdf_bytes) in enumerate(sources, start=1):
        progress.progress(index / len(sources), text=f"Processing {source_name}...")
        item: dict = {"source_name": source_name}
        try:
            resume_text = extract_text(pdf_bytes)
            matched = match_candidate(resume_text, source_name, candidates)
            details = None
            if matched:
                details = {
                    "name": matched.name,
                    "present_ctc": matched.present_ctc,
                    "expected_ctc": matched.expected_ctc,
                    "notice_period": matched.notice_period,
                }
            out_bytes, report = process_pdf(
                pdf_bytes,
                logo_bytes=logo_bytes,
                default_region=default_region,
                watermark_opacity=opacity,
                candidate_details=details,
            )
            if not matched:
                report.warnings.append(
                    "No Excel candidate name matched this resume, so CTC details were not added."
                )
            item.update(
                {
                    "bytes": out_bytes,
                    "report": report,
                    "name": unique_download_name(source_name, used_names),
                    "matched_name": matched.name if matched else "",
                }
            )
        except ScannedPdfError as exc:
            item["error"] = str(exc)
        except Exception as exc:
            item["error"] = f"Could not process this PDF: {exc}"
        results.append(item)
    progress.empty()
    st.session_state["results"] = {"batch_key": current_key, "items": results}
    st.rerun()

stored = st.session_state.get("results")
if not stored or stored.get("batch_key") != current_key:
    st.stop()

results = stored["items"]
preview_result = results[preview_index] if preview_index < len(results) else None
if preview_result and preview_result.get("bytes"):
    processed_page = min(preview_page, preview_result["report"].pages - 1)
    with col_out:
        st.subheader(f"Processed (page {processed_page + 1})")
        st.image(render_page_png(preview_result["bytes"], processed_page), width="stretch")
elif preview_result and preview_result.get("error"):
    with col_out:
        st.subheader("Processed")
        st.error(preview_result["error"])

ok_items = [item for item in results if item.get("bytes")]
failed_items = [item for item in results if item.get("error")]

if ok_items:
    total_emails = sum(len(item["report"].emails) for item in ok_items)
    total_phones = sum(len(item["report"].phones) for item in ok_items)
    matched_count = sum(1 for item in ok_items if item["report"].details_added)
    st.success(
        f"Processed {len(ok_items)} PDF(s). Removed {total_emails} email(s) and "
        f"{total_phones} phone number(s). Added CTC details to {matched_count} CV(s)."
    )
if failed_items:
    st.warning(f"{len(failed_items)} PDF(s) could not be processed.")

if len(ok_items) > 1:
    st.download_button(
        "Download all processed PDFs",
        data=zip_results(ok_items),
        file_name="processed_pdfs.zip",
        mime="application/zip",
        type="primary",
    )

for item in results:
    with st.expander(item["source_name"], expanded=len(results) == 1):
        if item.get("error"):
            st.error(item["error"])
            continue

        report = item["report"]
        if item.get("matched_name"):
            st.write(f"Matched candidate: {item['matched_name']}")
        st.write(
            f"Removed {len(report.emails)} email(s) and {len(report.phones)} phone number(s) "
            f"across {report.pages} page(s)."
        )
        left, right = st.columns(2)
        with left:
            st.markdown("**Emails removed**")
            if report.emails:
                for email in report.emails:
                    st.write(f"- {email}")
            else:
                st.write("None found")
        with right:
            st.markdown("**Phone numbers removed**")
            if report.phones:
                for phone in report.phones:
                    st.write(f"- {phone}")
            else:
                st.write("None found")

        leftover = extract_text(item["bytes"])
        remaining_hits = [
            value for value in (report.emails + report.phones) if value and value in leftover
        ]
        if remaining_hits:
            st.warning("Some matched strings are still present in extracted text. Please review the download.")
        else:
            st.caption("Extracted text from the output no longer contains the matched emails or phone numbers.")

        for warning in report.warnings:
            st.warning(warning)

        st.download_button(
            f"Download {item['name']}",
            data=item["bytes"],
            file_name=item["name"],
            mime="application/pdf",
            key=f"download-{item['name']}",
        )
