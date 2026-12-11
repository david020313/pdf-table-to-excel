"""Create the sample PDF used by extract_pdf_table.py.

The PDF is a supplier invoice with one table:
date | item | quantity | unit price | amount.
Run once to create invoice_nov2026.pdf.

Note: the sample uses English product names so the PDF renders
with the built-in Helvetica font (no CJK font needed). The
extractor works the same way on Chinese tables — pdfplumber
extracts the text regardless of language; only the font used to
*create* this sample PDF is language-limited.
Requires: reportlab
"""
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
import os

OUTPUT = "invoice_nov2026.pdf"

ROWS = [
    ["Date", "Item", "Qty", "Unit Price (NT$)", "Amount (NT$)"],
    ["2026-11-03", "Laptop", "2", "32,000", "64,000"],
    ["2026-11-05", 'Monitor 27"', "4", "8,500", "34,000"],
    ["2026-11-08", "Mechanical Keyboard", "6", "1,800", "10,800"],
    ["2026-11-12", "Wireless Mouse", "10", "900", "9,000"],
    ["2026-11-15", "Noise-Cancelling Headphones", "3", "2,400", "7,200"],
    ["2026-11-19", "USB-C Charger", "8", "650", "5,200"],
    ["2026-11-22", "External HDD 1TB", "5", "2,200", "11,000"],
    ["2026-11-26", "Monitor Stand", "4", "1,500", "6,000"],
]

styles = getSampleStyleSheet()
doc = SimpleDocTemplate(OUTPUT, pagesize=A4)
elements = [
    Paragraph("Purchase Details &mdash; November 2026", styles["Title"]),
    Paragraph("Supplier: Example Tech Co., Ltd. &nbsp;&nbsp; Invoice No.: AB-202611-0147", styles["Normal"]),
    Spacer(1, 18),
]
table = Table(ROWS, colWidths=[85, 180, 45, 95, 95])
table.setStyle(
    TableStyle(
        [
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#4472C4")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTNAME", (0, 0), (-1, -1), "Helvetica"),
            ("FONTSIZE", (0, 0), (-1, -1), 10),
            ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
            ("ALIGN", (2, 0), (-1, -1), "RIGHT"),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#D9E2F3")]),
        ]
    )
)
elements.append(table)
elements.append(Spacer(1, 12))
elements.append(Paragraph("Total: 8 items, NT$147,200", styles["Normal"]))
doc.build(elements)
print(f"Wrote {OUTPUT}")
print(f"File size: {os.path.getsize(OUTPUT)} bytes")
