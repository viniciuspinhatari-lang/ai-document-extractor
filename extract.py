"""AI Document Extractor
Reads a folder of PDFs (invoices, contracts, receipts), extracts structured
data using the Claude API, and writes everything to a clean Excel file.

Usage:
    python extract.py                    # AI mode (needs ANTHROPIC_API_KEY)
    python extract.py --no-ai            # offline mode (regex-based, for demo)
    python extract.py --input ./my_pdfs --output ./results.xlsx
"""

from __future__ import annotations

import argparse
import os
import re
import sys
from pathlib import Path

import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from pydantic import BaseModel
from rich.console import Console
from rich.progress import track
from rich.table import Table

BASE_DIR = Path(__file__).resolve().parent
DEFAULT_INPUT = BASE_DIR / "input_pdfs"
DEFAULT_OUTPUT = BASE_DIR / "output" / "extracted_data.xlsx"
MAX_TEXT_CHARS = 20_000

console = Console()


class DocumentData(BaseModel):
    """Structured fields extracted from one document."""

    document_type: str          # invoice | contract | receipt | other
    document_number: str | None
    issuer: str | None          # who issued the document
    recipient: str | None       # who it is addressed to
    issue_date: str | None      # ISO format YYYY-MM-DD when possible
    due_date: str | None
    total_amount: float | None
    currency: str | None
    summary: str                # one-sentence summary of the document


def read_pdf_text(path: Path) -> str:
    with pdfplumber.open(path) as pdf:
        pages = [page.extract_text() or "" for page in pdf.pages]
    return "\n".join(pages)[:MAX_TEXT_CHARS]


# ---------------------------------------------------------------- AI mode ---

def extract_with_ai(text: str, client) -> DocumentData:
    response = client.messages.parse(
        model=os.getenv("EXTRACTOR_MODEL", "claude-opus-5"),
        max_tokens=2000,
        system=(
            "You are a document data extraction engine. Extract the requested "
            "fields exactly as they appear in the document. Use ISO dates "
            "(YYYY-MM-DD). If a field is not present, return null. Never guess."
        ),
        messages=[{
            "role": "user",
            "content": f"Extract the structured data from this document:\n\n{text}",
        }],
        output_format=DocumentData,
    )
    return response.parsed_output


# ------------------------------------------------------------ offline mode ---

DATE_RE = re.compile(r"\b(\d{4}-\d{2}-\d{2})\b")
AMOUNT_RE = re.compile(r"(?:USD|EUR|GBP|R\$|\$|€|£)\s?([\d.,]+\d)")
DOCNUM_RE = re.compile(r"(?:invoice|contract|receipt|document)\s*(?:no\.?|number|#)?[:\s]*([A-Z]{0,4}-?\d[\w-]*)", re.I)


# Who issued the document and who receives it. Two shapes cover most business
# paperwork: the "Bill to:" style (issuer is the letterhead, recipient labelled)
# and the "Between: X And: Y" style used by contracts.
RECIPIENT_RE = re.compile(
    r"^\s*(?:bill(?:ed)? to|invoice to|sold to|client|customer|and)\s*[:\-]\s*(.+)$",
    re.I | re.M,
)
ISSUER_RE = re.compile(
    r"^\s*(?:from|issued by|provider|vendor|supplier|between)\s*[:\-]\s*(.+)$",
    re.I | re.M,
)


def _clean_party(raw: str | None) -> str | None:
    """Corta parentetico descritivo e pontuacao de borda. Sem inventar nada."""
    if not raw:
        return None
    value = re.sub(r"\s*\([^)]*\)\s*$", "", raw.strip()).strip(" .,;:")
    return value or None


def extract_with_regex(text: str) -> DocumentData:
    """Offline fallback — pattern-based extraction (less accurate than AI mode)."""
    lower = text.lower()
    doc_type = next(
        (t for t in ("invoice", "contract", "receipt") if t in lower), "other"
    )

    dates = DATE_RE.findall(text)
    amounts = []
    for raw in AMOUNT_RE.findall(text):
        try:
            amounts.append(float(raw.replace(",", "")))
        except ValueError:
            pass
    docnum = DOCNUM_RE.search(text)

    currency = None
    for symbol, code in (("$", "USD"), ("€", "EUR"), ("£", "GBP"), ("R$", "BRL")):
        if symbol in text:
            currency = code
    first_line = next((ln.strip() for ln in text.splitlines() if ln.strip()), "")

    # Emissor: se houver rotulo explicito, usa. Senao, o timbre — a primeira
    # linha — mas so quando ela nao e o proprio titulo do documento, senao
    # "INVOICE No: BP-889" viraria nome de empresa.
    issuer_match = ISSUER_RE.search(text)
    issuer = _clean_party(issuer_match.group(1)) if issuer_match else None
    if not issuer and first_line and not DOCNUM_RE.search(first_line):
        if not re.match(r"^\s*(invoice|receipt|contract)\b", first_line, re.I):
            issuer = _clean_party(first_line)

    recipient_match = RECIPIENT_RE.search(text)
    recipient = _clean_party(recipient_match.group(1)) if recipient_match else None

    return DocumentData(
        document_type=doc_type,
        document_number=docnum.group(1) if docnum else None,
        issuer=issuer,
        recipient=recipient,
        issue_date=dates[0] if dates else None,
        due_date=dates[1] if len(dates) > 1 else None,
        total_amount=max(amounts) if amounts else None,
        currency=currency,
        summary=f"{doc_type.title()} — {first_line[:80]}" if first_line else doc_type,
    )


# ---------------------------------------------------------------- reporting ---

COLUMNS = [
    ("File", 28), ("Type", 12), ("Number", 16), ("Issuer", 24),
    ("Recipient", 24), ("Issue date", 12), ("Due date", 12),
    ("Total", 12), ("Currency", 10), ("Summary", 60),
]


def write_excel(rows: list[tuple[str, DocumentData]], output: Path) -> None:
    output.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Extracted Data"

    ws.append([name for name, _ in COLUMNS])
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E79")
    for idx, (_, width) in enumerate(COLUMNS):
        ws.column_dimensions[chr(ord("A") + idx)].width = width

    for filename, d in rows:
        ws.append([
            filename, d.document_type, d.document_number, d.issuer, d.recipient,
            d.issue_date, d.due_date, d.total_amount, d.currency, d.summary,
        ])
    wb.save(output)


def print_summary(rows: list[tuple[str, DocumentData]]) -> None:
    table = Table(title="Extraction Summary")
    table.add_column("File")
    table.add_column("Type")
    table.add_column("Number")
    table.add_column("Date")
    table.add_column("Total", justify="right")
    for filename, d in rows:
        total = f"{d.currency or ''} {d.total_amount:,.2f}" if d.total_amount else "—"
        table.add_row(filename, d.document_type, d.document_number or "—",
                      d.issue_date or "—", total)
    console.print(table)


def main() -> int:
    parser = argparse.ArgumentParser(description="AI-powered PDF data extractor")
    parser.add_argument("--input", default=DEFAULT_INPUT, type=Path)
    parser.add_argument("--output", default=DEFAULT_OUTPUT, type=Path)
    parser.add_argument("--no-ai", action="store_true",
                        help="offline regex mode (no API key needed, less accurate)")
    args = parser.parse_args()

    pdfs = sorted(args.input.glob("*.pdf"))
    if not pdfs:
        console.print(f"[red]No PDFs found in {args.input}.[/red] "
                      "Run [bold]python generate_samples.py[/bold] to create demo files.")
        return 1

    client = None
    if not args.no_ai:
        if not os.getenv("ANTHROPIC_API_KEY"):
            console.print("[yellow]ANTHROPIC_API_KEY not set — falling back to "
                          "offline mode (--no-ai). AI mode is far more accurate.[/yellow]")
            args.no_ai = True
        else:
            import anthropic
            client = anthropic.Anthropic()

    mode = "offline (regex)" if args.no_ai else "AI (Claude API)"
    console.rule(f"[bold]AI Document Extractor — {len(pdfs)} file(s), mode: {mode}")

    rows: list[tuple[str, DocumentData]] = []
    for pdf in track(pdfs, description="Extracting..."):
        text = read_pdf_text(pdf)
        data = extract_with_regex(text) if args.no_ai else extract_with_ai(text, client)
        rows.append((pdf.name, data))

    print_summary(rows)
    write_excel(rows, args.output)
    console.print(f"\n[bold green]Excel saved:[/bold green] {args.output}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
