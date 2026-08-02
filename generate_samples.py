"""Generates fictional sample PDFs (invoices / contract / receipt) so the
extractor can be demoed without any real client data.

Usage:  python generate_samples.py
"""

from pathlib import Path

from fpdf import FPDF

OUTPUT_DIR = Path(__file__).resolve().parent / "input_pdfs"

SAMPLES = [
    (
        "invoice_orbit_media.pdf",
        [
            "ORBIT MEDIA STUDIO (SAMPLE COMPANY)",
            "123 Fictional Ave, Springfield, USA",
            "",
            "INVOICE No: INV-2026-0142",
            "Issue date: 2026-07-15",
            "Due date: 2026-08-14",
            "",
            "Bill to: Northwind Traders LLC (sample client)",
            "",
            "Description                              Amount",
            "Landing page design and development      $1,450.00",
            "Monthly maintenance (July)               $200.00",
            "",
            "TOTAL DUE: $1,650.00",
            "",
            "Payment terms: Net 30. This is a fictional sample document.",
        ],
    ),
    (
        "invoice_bluepeak.pdf",
        [
            "BLUEPEAK CONSULTING (SAMPLE COMPANY)",
            "45 Example Street, Austin, TX",
            "",
            "INVOICE No: BP-889",
            "Issue date: 2026-07-28",
            "Due date: 2026-08-27",
            "",
            "Bill to: Contoso Ltd (sample client)",
            "",
            "Description                              Amount",
            "Data automation pipeline setup           $2,300.00",
            "Staff training session (2h)              $350.00",
            "",
            "TOTAL DUE: $2,650.00",
            "",
            "This is a fictional sample document for demo purposes.",
        ],
    ),
    (
        "service_contract.pdf",
        [
            "SERVICE CONTRACT (SAMPLE DOCUMENT)",
            "",
            "Contract No: CT-2026-031",
            "Date signed: 2026-06-01",
            "",
            "Between: Acme Web Services Inc (Provider - fictional)",
            "And: Fabrikam Industries (Client - fictional)",
            "",
            "Scope: Development and hosting of corporate website,",
            "including maintenance and security updates.",
            "",
            "Total contract value: $8,900.00",
            "Term: 2026-06-01 to 2027-05-31",
            "",
            "This is a fictional sample used for software demonstration only.",
        ],
    ),
    (
        "receipt_cloudhost.pdf",
        [
            "CLOUDHOST SERVICES (SAMPLE COMPANY)",
            "",
            "RECEIPT No: RC-77120",
            "Date: 2026-08-01",
            "",
            "Received from: Example Corp (fictional)",
            "Payment method: Credit card",
            "",
            "Annual hosting plan                       $340.00",
            "Domain renewal (example.com)              $15.00",
            "",
            "TOTAL PAID: $355.00",
            "",
            "Thank you for your business. Fictional sample document.",
        ],
    ),
]


def build_pdf(filename: str, lines: list[str]) -> None:
    pdf = FPDF()
    pdf.add_page()
    pdf.set_font("Helvetica", size=11)
    for line in lines:
        pdf.cell(0, 8, line, new_x="LMARGIN", new_y="NEXT")
    pdf.output(str(OUTPUT_DIR / filename))


def main() -> None:
    OUTPUT_DIR.mkdir(exist_ok=True)
    for filename, lines in SAMPLES:
        build_pdf(filename, lines)
        print(f"created: input_pdfs/{filename}")


if __name__ == "__main__":
    main()
