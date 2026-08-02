# AI Document Extractor 📄🤖

Turns a folder of PDFs — invoices, contracts, receipts — into a **clean, structured Excel spreadsheet** using the Claude AI API. No more manual data entry.

Point it at a folder, get back: document type, number, issuer, recipient, dates, total amount, currency and a one-line summary — for every file, in one spreadsheet.

![Demo run](docs/demo.svg)

## Why this matters

Businesses receive dozens of PDFs a day from vendors and clients. Extracting dates, amounts and parties by hand is slow and error-prone. This tool automates the whole pipeline **and treats your data with care**: files are processed locally, nothing is stored on third-party servers, and API credentials live only in environment variables.

## Quick start

```bash
python -m venv .venv
.venv\Scripts\activate        # Windows  (Linux/Mac: source .venv/bin/activate)
pip install -r requirements.txt

python generate_samples.py    # creates 4 fictional sample PDFs
python extract.py --no-ai     # instant offline demo (regex-based)
```

For full AI-powered extraction (far more accurate — handles any layout, any language):

```bash
set ANTHROPIC_API_KEY=sk-ant-...
python extract.py
```

## How it works

```
input_pdfs/*.pdf  →  text extraction (pdfplumber)  →  Claude API structured
extraction (Pydantic-validated JSON schema)  →  output/extracted_data.xlsx
```

- **AI mode**: sends the document text to Claude with a strict JSON schema — the response is validated with Pydantic, so the output is always well-formed. Fields not present in the document come back as `null`, never guessed.
- **Offline mode** (`--no-ai`): regex-based fallback for demos and testing without an API key.

## Output example

| File | Type | Number | Date | Total |
|---|---|---|---|---|
| invoice_orbit_media.pdf | invoice | INV-2026-0142 | 2026-07-15 | $ 1,650.00 |
| service_contract.pdf | contract | CT-2026-031 | 2026-06-01 | $ 8,900.00 |
| receipt_cloudhost.pdf | receipt | RC-77120 | 2026-08-01 | $ 355.00 |

## Tech stack

- **Python 3.11+**, Anthropic SDK (structured outputs with `messages.parse`)
- pdfplumber (PDF text extraction), Pydantic (schema validation), openpyxl (Excel), rich (console UI)

## Security & compliance by design

- Documents are processed **locally** — only the extracted text is sent to the AI API over TLS
- API keys via environment variables only; nothing sensitive is ever written to disk or logs
- Anti-hallucination policy: the schema forces `null` for missing fields — the model is instructed to never guess
- Built by a developer with a background in **Law and Cybersecurity** — GDPR/LGPD-aware data handling

---

*Need this connected to your email inbox, Google Drive, or accounting system? Custom fields for your document types? Get in touch.*
