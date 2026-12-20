"""Streamlit app: upload a text PDF, redact contact details, download the result."""

from __future__ import annotations

import pymupdf as fitz
import streamlit as st

from redactor import (
    ScannedPdfError,
    extract_text,
    load_default_logo,
    process_pdf,
    render_page_png,
)


def make_sample_pdf() -> bytes:
    doc = fitz.open()
    page = doc.new_page()
    lines = [
        "Sample Candidate",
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
    data = doc.tobytes()
    doc.close()
    return data

st.set_page_config(page_title="PDF Contact Redactor", page_icon="📄", layout="wide")

st.title("PDF Contact Redactor")
st.write(
    "Upload a text PDF. Phone numbers and email addresses are removed from the "
    "file, and a light logo watermark is added to every page. Scanned PDFs are "
    "not supported yet."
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
    opacity = st.slider("Watermark opacity", min_value=0.06, max_value=0.35, value=0.16, step=0.01)
    custom_logo = st.file_uploader("Custom logo (optional)", type=["png", "jpg", "jpeg", "webp"])
    st.caption("If no logo is uploaded, the default Transcend logo is used.")

uploaded = st.file_uploader("Upload a text PDF", type=["pdf"])
use_sample = st.button("Try a sample PDF")
if use_sample:
    st.session_state["sample_pdf"] = make_sample_pdf()
    st.session_state.pop("result", None)

if uploaded:
    pdf_bytes = uploaded.getvalue()
    source_name = uploaded.name
elif st.session_state.get("sample_pdf"):
    pdf_bytes = st.session_state["sample_pdf"]
    source_name = "sample.pdf"
else:
    st.info("Choose a PDF to begin.")
    st.stop()

logo_bytes = custom_logo.getvalue() if custom_logo else load_default_logo()

try:
    original_preview = render_page_png(pdf_bytes, 0)
except Exception as exc:
    st.error(f"Could not read this PDF: {exc}")
    st.stop()

col_in, col_out = st.columns(2)
with col_in:
    st.subheader("Original (page 1)")
    st.image(original_preview, use_container_width=True)

process = st.button("Redact and watermark", type="primary")
if not process and "result" not in st.session_state:
    st.stop()

if process:
    with st.spinner("Removing contact details and adding the watermark..."):
        try:
            out_bytes, report = process_pdf(
                pdf_bytes,
                logo_bytes=logo_bytes,
                default_region=default_region,
                watermark_opacity=opacity,
            )
        except ScannedPdfError as exc:
            st.error(str(exc))
            st.stop()
        except Exception as exc:
            st.error(f"Could not process this PDF: {exc}")
            st.stop()
    st.session_state["result"] = {
        "bytes": out_bytes,
        "report": report,
        "name": source_name.rsplit(".", 1)[0] + "_redacted.pdf",
        "source_name": source_name,
    }

result = st.session_state.get("result")
if not result or result.get("source_name") != source_name:
    st.stop()

out_bytes = result["bytes"]
report = result["report"]

with col_out:
    st.subheader("Redacted (page 1)")
    st.image(render_page_png(out_bytes, 0), use_container_width=True)

st.success(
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

leftover = extract_text(out_bytes)
remaining_hits = [value for value in (report.emails + report.phones) if value and value in leftover]
if remaining_hits:
    st.warning("Some matched strings are still present in extracted text. Please review the download.")
else:
    st.caption("Extracted text from the output no longer contains the matched emails or phone numbers.")

for warning in report.warnings:
    st.warning(warning)

st.download_button(
    "Download redacted PDF",
    data=out_bytes,
    file_name=result["name"],
    mime="application/pdf",
    type="primary",
)
