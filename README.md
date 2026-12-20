# PDF Contact Redactor

Streamlit app that removes phone numbers and email addresses from **text PDFs**, stamps a light logo watermark on every page, and appends Present CTC, Expected CTC, and Notice Period from a candidate Excel sheet.

Scanned / image-only PDFs are not supported yet.

## Why this works across layouts

The tool does not look for labels such as `Phone:` or a fixed resume header. For every page it:

1. Reads the character stream and glyph boxes.
2. Finds emails with a fixed pattern, including spaced and `[at]` / `[dot]` forms.
3. Finds phone numbers with Google's libphonenumber plus an Indian mobile fallback.
4. Maps each match back to the original glyphs, even when the PDF stored the text in pieces.
5. Permanently deletes those glyphs (true redaction, not a visual overlay).
6. Draws a faint logo on each page.

Years, PIN codes, websites, and other non-contact text are left in place.

## Run

```bash
cd pdf-redactor
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
streamlit run app.py
```

Upload one or more PDFs and the candidate Excel sheet (`assets/Candidate details.xlsx` shows the required columns), click **Redact and watermark**, then download each result or a zip of all successful files. Output PDFs keep the original file names. You can also click **Try sample PDFs** to see the flow without uploading a file. The default watermark opacity is 0.10.

## Deploy

This app is set up for [Streamlit Community Cloud](https://share.streamlit.io), which hosts it for free from a GitHub repository. Use `app.py` as the entrypoint and Python 3.12.

## Tests

```bash
pytest -q
```
