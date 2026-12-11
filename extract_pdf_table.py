"""
Extract a table from a PDF invoice and write a clean Excel file.

Steps:
  1. Open invoice_nov2026.pdf with pdfplumber and extract the table
  2. Clean it: strip whitespace, remove commas / "NT$" from numbers,
     convert quantity / unit price / amount to numbers
  3. Verify amount == quantity * unit_price for every row and flag mismatches
  4. Write invoice_clean.xlsx with openpyxl: formatted header, thousands
     separators, and a TOTAL row

Usage:
    python extract_pdf_table.py
    # input : invoice_nov2026.pdf
    # output: invoice_clean.xlsx

Requires: pdfplumber, pandas, openpyxl
"""
import re

import pandas as pd
import pdfplumber
from openpyxl.styles import Font, PatternFill

INPUT_PDF = "invoice_nov2026.pdf"
OUTPUT_FILE = "invoice_clean.xlsx"

HEADER_FILL = PatternFill("solid", fgColor="4472C4")
HEADER_FONT = Font(bold=True, color="FFFFFF")


def to_number(value):
    """'32,000' / 'NT$32,000' / ' 2 ' -> 32000 ; blank -> None."""
    if value is None:
        return None
    cleaned = re.sub(r"[^\d.]", "", str(value))
    if cleaned == "":
        return None
    number = float(cleaned)
    return int(number) if number.is_integer() else number


def main():
    with pdfplumber.open(INPUT_PDF) as pdf:
        tables = []
        for page in pdf.pages:
            tables.extend(page.extract_tables() or [])
    if not tables:
        raise SystemExit(f"No table found in {INPUT_PDF}")

    raw = tables[0]
    header = [str(cell).strip() if cell else "" for cell in raw[0]]
    rows = [[str(cell).strip() if cell is not None else "" for cell in row] for row in raw[1:]]
    df = pd.DataFrame(rows, columns=header)

    # Rename columns to plain English names for the output file
    df.columns = ["date", "item", "quantity", "unit_price", "amount"]
    df["date"] = pd.to_datetime(df["date"], errors="coerce").dt.strftime("%Y-%m-%d")
    for col in ["quantity", "unit_price", "amount"]:
        df[col] = df[col].apply(to_number)

    # Verify each row: amount should equal quantity * unit_price
    df["check"] = df.apply(
        lambda r: "OK"
        if pd.notna(r["amount"])
        and r["amount"] == (r["quantity"] or 0) * (r["unit_price"] or 0)
        else "CHECK",
        axis=1,
    )
    mismatches = int((df["check"] == "CHECK").sum())
    total = int(df["amount"].sum())

    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Invoice", index=False)
        ws = writer.sheets["Invoice"]
        for col in range(1, len(df.columns) + 1):
            cell = ws.cell(row=1, column=col)
            cell.fill = HEADER_FILL
            cell.font = HEADER_FONT
        total_row = len(df) + 2
        ws.cell(row=total_row, column=1, value="TOTAL").font = Font(bold=True)
        ws.cell(row=total_row, column=5, value=total).font = Font(bold=True)
        ws.cell(row=total_row, column=5).number_format = "#,##0"
        for row in ws.iter_rows(min_row=2, max_row=len(df) + 1, min_col=4, max_col=5):
            for cell in row:
                cell.number_format = "#,##0"
        widths = {"A": 12, "B": 18, "C": 10, "D": 14, "E": 14, "F": 8}
        for col, width in widths.items():
            ws.column_dimensions[col].width = width

    print(f"Rows extracted : {len(df)}")
    print(f"Amount checks  : {len(df) - mismatches} OK, {mismatches} mismatched")
    print(f"Total (NT$)    : {total:,}")
    print(f"Excel written  : {OUTPUT_FILE}")
    print(df.to_string(index=False))


if __name__ == "__main__":
    main()
