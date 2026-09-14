# Etrade Bulk Invoice Merge

Streamlit utility for merging multiple supported Etrade invoice PDFs into one public invoice-items Excel workbook.

This repository is the bulk invoice processing app. The Streamlit UI, CLI, tests, and documentation are all organized around multi-file invoice batches.

## Purpose

Finance users can upload multiple supported Etrade invoice PDFs in a single run and download one merged public workbook.

The public workbook contains:

- One sheet named `Invoice Items`.
- One vertically appended item table for all successfully parsed invoices.
- Shipping Address and Receiver Address as the first two columns.
- Vertically merged address cells for invoice blocks with multiple item rows.

The app also creates a detailed/internal workbook, runtime log, attachment manifest, and original upload attachment for admin email only.

## Supported Input

Upload only Etrade invoice PDFs that follow the supported invoice layout pattern used during development.

The parser expects text/table extraction to work through `pdfplumber`. It works best when uploaded PDFs have the same or very similar:

- Table layout and column order.
- Field placement.
- Tax layout.
- Address placement.
- PDF text quality.
- Page structure.

## Unsupported Input

The app is not intended for:

- Non-PDF files.
- Empty files.
- Files without a valid PDF signature.
- Scanned-image PDFs that require OCR.
- Etrade invoices with major layout changes.
- Non-Etrade invoices.
- Documents whose table structure cannot be extracted as PDF text/tables.

OCR is not included.

## Bulk Upload Behavior

- Each uploaded file is validated and processed independently.
- One failed file does not stop the rest of the batch.
- Duplicate filenames are handled.
- Duplicate uploaded filenames and derived internal sheet-name references are made unique.
- Internal sheet-name references are sanitized and kept within Excel's 31-character limit.
- Temporary directories are used for each run.
- The app does not assume durable Streamlit filesystem storage.

Default safeguards:

- `MAX_FILES_PER_RUN = 30`
- `MAX_TOTAL_UPLOAD_MB = 200`
- `.streamlit/config.toml` sets `server.maxUploadSize = 200`
- The Streamlit uploader also uses `max_upload_size` from secrets/defaults.

Streamlit's current docs state that uploaded files are limited to 200 MB by default and can be configured with `server.maxUploadSize`; the `st.file_uploader` API also supports a per-widget `max_upload_size` parameter. See:

- https://docs.streamlit.io/develop/api-reference/widgets/st.file_uploader
- https://docs.streamlit.io/knowledge-base/deploy/increase-file-uploader-limit-streamlit-cloud

## Public Workbook Behavior

The Streamlit UI exposes only the public merged workbook, generated as `etrade_merged_invoice_items.xlsx`.

The public workbook has exactly one sheet named `Invoice Items`:

- Row 1 is a merged title: `Invoice Items`
- Row 3 is the table header.
- Row 4 onward contains item rows.
- All successful invoice item rows are appended vertically.
- Each invoice's rows remain contiguous.
- Shipping Address and Receiver Address are the first two columns for every invoice block.
- Address cells are vertically merged for invoice blocks with more than one item row.
- Freeze panes are set at `A4`.
- Gridlines are hidden.
- Styling is muted and minimal.

The public sheet exposes exactly these columns:

1. Shipping Address
2. Receiver Address
3. Invoice Type
4. Invoice Number
5. Invoice Date
6. System Reference Number
7. ASIN
8. Quantity
9. Price / Unit
10. Net Amount
11. CGST Rate
12. CGST Amount
13. SGST Rate
14. SGST Amount
15. IGST Rate
16. IGST Amount
17. Other Tax Type
18. Other Tax Rate
19. Other Tax Amount
20. Total Amount

No parser internals, validation internals, tracebacks, local paths, SMTP details, or debug fields are exposed in the public workbook.

## Failure Handling

Failed invoice files do not stop the public workbook from being generated. Successfully parsed invoice items still appear in `Invoice Items`.

Failed invoice details are intentionally kept out of the public workbook and preserved in the internal/admin workbook and admin email artifacts. If all files fail, the public workbook still contains the expected title and header structure plus a safe note that no successfully parsed invoice items were available.

## Admin Email Behavior

Admin notification is best-effort and never blocks workbook generation or public download.

When SMTP secrets are configured, the admin email attaches available artifacts:

- Public merged invoice workbook.
- Detailed/internal workbook.
- Runtime log.
- Original upload attachment. Multiple uploads are zipped as `original_uploads.zip`.
- Attachment manifest.

If SMTP secrets are missing or incomplete, processing still succeeds and the UI shows an email-skipped warning.

If SMTP delivery fails, processing still succeeds and the UI shows an email-failed warning. SMTP errors are sanitized.

The internal workbook is not exposed in the public UI.

## Internal Workbook

The internal/admin workbook contains detailed diagnostics, including:

- `Run_Summary`
- `Input_Files`
- `Invoice_Header`
- `Invoice_Line_Items`
- `Invoice_Summary`
- `Validation`
- `Exceptions`
- `Attachment_Status`

The internal workbook may include raw parser fields, validation details, exception traces, source filenames, invoice numbers, system reference numbers, row counts, and totals.

## Human Verification Warning

PDF text/table extraction is not guaranteed to be 100% accurate. The generated workbook must be verified by a human before use for finance, accounting, GST, reconciliation, reporting, payment, audit, or any official business process.

## Local Run

Install dependencies:

```bash
python -m pip install -r requirements.txt
```

Create local secrets:

```bash
copy .streamlit\secrets.example.toml .streamlit\secrets.toml
```

Edit `.streamlit/secrets.toml` and replace placeholders. Never commit `.streamlit/secrets.toml`.

Run the app:

```bash
python -m streamlit run app.py
```

Optional CLI run after placing one or more supported PDFs in `input_pdfs/`:

```bash
python main.py --input-dir input_pdfs --output-dir output
```

The `input_pdfs/`, `logs/`, and `output/` folders are kept in the repo with `.gitkeep` files. Actual PDFs, generated logs, generated workbooks, and context dumps are ignored so the repository stays source-only.

## Streamlit Secrets

Use this shape in local `.streamlit/secrets.toml` or Streamlit Community Cloud secrets:

```toml
APP_PASSWORD = "replace-with-app-password"

[BULK]
MAX_FILES_PER_RUN = 30
MAX_TOTAL_UPLOAD_MB = 200
MAX_UPLOAD_SIZE_MB = 200

[SMTP]
HOST = "smtp.example.com"
PORT = 587
USERNAME = "sender@example.com"
APP_PASSWORD = "replace-with-smtp-app-password"
FROM_EMAIL = "sender@example.com"
ADMIN_EMAIL = "admin@example.com"
```

Use an SMTP app password when required by the email provider. Do not commit real credentials.

## Deploy on Streamlit Community Cloud

1. Push this repository to GitHub.
2. Open https://streamlit.io/cloud.
3. Create a new app from this repository.
4. Set the main file path to `app.py`.
5. Add secrets using the shape above.
6. Deploy.
7. Test with a known supported Etrade invoice PDF before sharing the app.

The included `.streamlit/config.toml` sets:

```toml
[server]
maxUploadSize = 200

[client]
showErrorDetails = "none"
```

## Tests

Run:

```bash
python -m unittest discover -s tests
```

Tests use fake parser outputs and mocked email behavior. They do not require real SMTP credentials, network access, external PDFs, or machine-specific paths.

## Known Limitations

- The parser is layout-dependent.
- Major invoice design changes can reduce extraction accuracy.
- Scanned-image PDFs and OCR-dependent documents are unsupported.
- The app is not an accounting-certified system of record.
- Streamlit Community Cloud filesystem storage is not durable.
- Very large batches or attachments may exceed hosting or SMTP limits.
- Human verification is mandatory before official use.
