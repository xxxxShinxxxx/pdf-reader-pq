"""Generate fictional PDFs for ReadInvoice.bas. Requires reportlab.

All content is synthetic. Files are deterministic for a fixed ReportLab version.
"""
from pathlib import Path

import reportlab
from reportlab.lib.colors import HexColor
from reportlab.lib.pagesizes import A4
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen.canvas import Canvas

font_directory = Path(reportlab.__file__).resolve().parent / "fonts"
pdfmetrics.registerFont(TTFont("InvoiceRegular", str(font_directory / "Vera.ttf")))
pdfmetrics.registerFont(TTFont("InvoiceBold", str(font_directory / "VeraBd.ttf")))


def write_fixture(path: Path, amount_lines: list[str]) -> None:
    canvas = Canvas(str(path), pagesize=A4, invariant=1)
    canvas.setTitle("Fictional invoice example")
    canvas.setAuthor("PDF Reader PQ example")
    canvas.setCreator("make_invoice_fixtures.py")
    canvas.setSubject("Synthetic input for the fixed-template VBA example")
    width, height = A4
    canvas.setFillColor(HexColor("#17365D"))
    canvas.setFont("InvoiceBold", 22)
    canvas.drawString(48, height - 68, "Invoice example")
    canvas.setFillColor(HexColor("#555555"))
    canvas.setFont("InvoiceRegular", 9)
    canvas.drawString(48, height - 90, "FICTIONAL EXAMPLE - NOT A PAYMENT REQUEST")
    canvas.setStrokeColor(HexColor("#D5DFEB"))
    canvas.line(48, height - 106, width - 48, height - 106)
    canvas.setFillColor(HexColor("#111111"))
    canvas.setFont("InvoiceRegular", 12)
    lines = ["Template: INVOICE-DEMO-V1", "Invoice Number: INV-00123", *amount_lines]
    for index, line in enumerate(lines):
        canvas.drawString(48, height - 150 - index * 34, line)
    canvas.setFillColor(HexColor("#555555"))
    canvas.setFont("InvoiceRegular", 9)
    canvas.drawString(48, 64, "Only the labelled fields above are used by ReadInvoice.bas.")
    canvas.drawString(48, 50, "The caller must validate its own production invoice format.")
    canvas.save()


if __name__ == "__main__":
    output = Path(__file__).resolve().parent / "fixtures"
    output.mkdir(parents=True, exist_ok=True)
    cases = {
        "invoice_valid.pdf": ["Total JPY: 12345"],
        "invoice_missing_total.pdf": [],
        "invoice_duplicate_total.pdf": ["Total JPY: 12345", "Total JPY: 12345"],
    }
    for name, amount_lines in cases.items():
        write_fixture(output / name, amount_lines)
        print(name)
