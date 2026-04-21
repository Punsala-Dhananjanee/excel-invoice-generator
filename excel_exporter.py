"""
Excel Invoice Exporter
Generates professional .xlsx invoices using openpyxl.
"""

import os
from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter

from invoice_generator import Invoice


# ─── Color Palette ────────────────────────────────────────────────────────────

DARK_BLUE   = "1E3A5F"
ACCENT_BLUE = "2E86AB"
LIGHT_BLUE  = "D6EAF8"
WHITE       = "FFFFFF"
LIGHT_GRAY  = "F2F3F4"
MID_GRAY    = "BDC3C7"
DARK_GRAY   = "2C3E50"


def _border(style="thin"):
    s = Side(style=style, color=MID_GRAY)
    return Border(left=s, right=s, top=s, bottom=s)


def _fill(hex_color: str) -> PatternFill:
    return PatternFill("solid", start_color=hex_color, fgColor=hex_color)


def export_excel(invoice: Invoice, output_path: str) -> str:
    wb = Workbook()
    ws = wb.active
    ws.title = "Invoice"

    # Column widths
    col_widths = [2, 6, 32, 14, 16, 16, 2]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # Row heights
    for r in range(1, 60):
        ws.row_dimensions[r].height = 18

    row = 1

    # ── Header Banner ────────────────────────────────────────────────────────
    ws.merge_cells(f"B{row}:G{row}")
    ws.row_dimensions[row].height = 10
    row += 1

    ws.merge_cells(f"B{row}:D{row+2}")
    company_cell = ws[f"B{row}"]
    company_cell.value = invoice.company.name.upper()
    company_cell.font = Font(name="Arial", bold=True, size=20, color=WHITE)
    company_cell.fill = _fill(DARK_BLUE)
    company_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    ws.merge_cells(f"E{row}:G{row+2}")
    inv_cell = ws[f"E{row}"]
    inv_cell.value = "INVOICE"
    inv_cell.font = Font(name="Arial", bold=True, size=24, color=WHITE)
    inv_cell.fill = _fill(ACCENT_BLUE)
    inv_cell.alignment = Alignment(horizontal="right", vertical="center", indent=1)

    for r in range(row, row + 3):
        for c in range(2, 8):
            cell = ws.cell(row=r, column=c)
            if cell.value is None:
                cell.fill = _fill(DARK_BLUE if c <= 4 else ACCENT_BLUE)
    ws.row_dimensions[row].height = 30
    ws.row_dimensions[row+1].height = 30
    ws.row_dimensions[row+2].height = 30
    row += 3

    # Spacer
    ws.row_dimensions[row].height = 8
    row += 1

    # ── Company & Invoice Details ─────────────────────────────────────────────
    details_start = row
    company_lines = [
        invoice.company.address,
        invoice.company.city,
        invoice.company.phone,
        invoice.company.email,
        invoice.company.website,
    ]
    for line in company_lines:
        if line:
            ws.merge_cells(f"B{row}:D{row}")
            c = ws[f"B{row}"]
            c.value = line
            c.font = Font(name="Arial", size=9, color=DARK_GRAY)
            c.alignment = Alignment(horizontal="left")
            row += 1

    inv_details = [
        ("Invoice No:", invoice.invoice_number),
        ("Issue Date:", invoice.issue_date),
        ("Due Date:", invoice.due_date),
        ("Currency:", invoice.currency),
    ]
    detail_row = details_start
    for label, value in inv_details:
        lc = ws.cell(row=detail_row, column=5, value=label)
        lc.font = Font(name="Arial", bold=True, size=9, color=DARK_GRAY)
        lc.alignment = Alignment(horizontal="right")

        vc = ws.cell(row=detail_row, column=6, value=value)
        vc.font = Font(name="Arial", size=9, color=DARK_GRAY)
        ws.merge_cells(f"F{detail_row}:G{detail_row}")
        detail_row += 1

    row = max(row, detail_row) + 1

    # ── Bill To ───────────────────────────────────────────────────────────────
    ws.merge_cells(f"B{row}:D{row}")
    bt_header = ws[f"B{row}"]
    bt_header.value = "BILL TO"
    bt_header.font = Font(name="Arial", bold=True, size=9, color=WHITE)
    bt_header.fill = _fill(DARK_BLUE)
    bt_header.alignment = Alignment(horizontal="left", indent=1)
    row += 1

    bill_lines = [
        invoice.customer.company or invoice.customer.name,
        invoice.customer.address,
        invoice.customer.city,
        invoice.customer.email,
        invoice.customer.phone,
    ]
    for line in bill_lines:
        if line:
            ws.merge_cells(f"B{row}:D{row}")
            c = ws[f"B{row}"]
            c.value = line
            c.font = Font(name="Arial", size=9, color=DARK_GRAY)
            c.alignment = Alignment(horizontal="left", indent=1)
            row += 1

    row += 1

    # ── Items Table Header ────────────────────────────────────────────────────
    headers = ["#", "Description", "Qty", "Unit Price", "Total"]
    cols    = [    3,            4,    5,            6,       7]
    h_fills = [ACCENT_BLUE] * 5

    ws.merge_cells(f"B{row}:C{row}")
    for i, (h, col) in enumerate(zip(headers, cols)):
        if h == "#":
            c = ws[f"B{row}"]
            c.value = h
        else:
            c = ws.cell(row=row, column=col)
            c.value = h
        c.font = Font(name="Arial", bold=True, size=10, color=WHITE)
        c.fill = _fill(ACCENT_BLUE)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = _border()

    ws.row_dimensions[row].height = 22
    row += 1

    # ── Line Items ────────────────────────────────────────────────────────────
    item_start_row = row
    for idx, item in enumerate(invoice.items, 1):
        bg = LIGHT_GRAY if idx % 2 == 0 else WHITE

        ws.merge_cells(f"B{row}:C{row}")
        num_c = ws[f"B{row}"]
        num_c.value = idx
        num_c.font = Font(name="Arial", size=9, color=DARK_GRAY)
        num_c.fill = _fill(bg)
        num_c.alignment = Alignment(horizontal="center", vertical="center")
        num_c.border = _border()

        desc_c = ws.cell(row=row, column=4, value=item.description)
        desc_c.font = Font(name="Arial", size=9, color=DARK_GRAY)
        desc_c.fill = _fill(bg)
        desc_c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        desc_c.border = _border()

        qty_c = ws.cell(row=row, column=5, value=item.quantity)
        qty_c.font = Font(name="Arial", size=9, color=DARK_GRAY)
        qty_c.fill = _fill(bg)
        qty_c.alignment = Alignment(horizontal="center", vertical="center")
        qty_c.border = _border()

        up_c = ws.cell(row=row, column=6, value=item.unit_price)
        up_c.number_format = '#,##0.00'
        up_c.font = Font(name="Arial", size=9, color=DARK_GRAY)
        up_c.fill = _fill(bg)
        up_c.alignment = Alignment(horizontal="right", vertical="center")
        up_c.border = _border()

        total_c = ws.cell(row=row, column=7, value=f"=E{row}*F{row}")
        total_c.number_format = '#,##0.00'
        total_c.font = Font(name="Arial", size=9, color=DARK_GRAY)
        total_c.fill = _fill(bg)
        total_c.alignment = Alignment(horizontal="right", vertical="center")
        total_c.border = _border()

        ws.row_dimensions[row].height = 20
        row += 1

    item_end_row = row - 1

    # ── Totals Block ──────────────────────────────────────────────────────────
    row += 1

    def total_row(label, formula, bold=False, highlight=False):
        nonlocal row
        ws.merge_cells(f"E{row}:F{row}")
        lc = ws[f"E{row}"]
        lc.value = label
        lc.font = Font(name="Arial", bold=bold, size=10, color=WHITE if highlight else DARK_GRAY)
        lc.fill = _fill(DARK_BLUE if highlight else LIGHT_BLUE)
        lc.alignment = Alignment(horizontal="right", vertical="center", indent=1)
        lc.border = _border()

        vc = ws.cell(row=row, column=7, value=formula)
        vc.number_format = '#,##0.00'
        vc.font = Font(name="Arial", bold=bold, size=10, color=WHITE if highlight else DARK_GRAY)
        vc.fill = _fill(DARK_BLUE if highlight else LIGHT_BLUE)
        vc.alignment = Alignment(horizontal="right", vertical="center")
        vc.border = _border()
        ws.row_dimensions[row].height = 20
        row += 1

    subtotal_formula = f"=SUM(G{item_start_row}:G{item_end_row})"
    tax_pct = int(invoice.tax_rate * 100)
    tax_formula = f"=G{row}*{invoice.tax_rate}"
    total_formula = f"=G{row-1}+G{row}"  # will be updated below

    total_row("Subtotal", subtotal_formula)
    tax_formula = f"=G{row-1}*{invoice.tax_rate}"
    total_row(f"Tax ({tax_pct}%)", tax_formula)
    total_row("TOTAL DUE", f"=G{row-2}+G{row-1}", bold=True, highlight=True)

    # ── Notes ─────────────────────────────────────────────────────────────────
    if invoice.notes:
        row += 1
        ws.merge_cells(f"B{row}:D{row}")
        nh = ws[f"B{row}"]
        nh.value = "Notes"
        nh.font = Font(name="Arial", bold=True, size=9, color=WHITE)
        nh.fill = _fill(DARK_BLUE)
        nh.alignment = Alignment(indent=1)
        row += 1

        ws.merge_cells(f"B{row}:D{row+1}")
        nc = ws[f"B{row}"]
        nc.value = invoice.notes
        nc.font = Font(name="Arial", size=9, color=DARK_GRAY)
        nc.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True, indent=1)
        ws.row_dimensions[row].height = 30

    # ── Footer ────────────────────────────────────────────────────────────────
    row += 3
    ws.merge_cells(f"B{row}:G{row}")
    fc = ws[f"B{row}"]
    fc.value = f"Thank you for your business! — {invoice.company.name}"
    fc.font = Font(name="Arial", italic=True, size=9, color=DARK_GRAY)
    fc.alignment = Alignment(horizontal="center")

    # ── Print Setup ───────────────────────────────────────────────────────────
    ws.page_setup.orientation = "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_margins.left = 0.5
    ws.page_margins.right = 0.5
    ws.page_margins.top = 0.5
    ws.page_margins.bottom = 0.5

    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    wb.save(output_path)
    return output_path
