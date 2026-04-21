"""
PDF Invoice Exporter
Generates professional PDF invoices using ReportLab.
"""

import os
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.units import mm
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_RIGHT, TA_LEFT, TA_CENTER
from reportlab.platypus import (
    SimpleDocTemplate, Table, TableStyle, Paragraph,
    Spacer, HRFlowable
)

from invoice_generator import Invoice


# ─── Colors ───────────────────────────────────────────────────────────────────
C_DARK_BLUE   = colors.HexColor("#1E3A5F")
C_ACCENT_BLUE = colors.HexColor("#2E86AB")
C_LIGHT_BLUE  = colors.HexColor("#D6EAF8")
C_WHITE       = colors.white
C_LIGHT_GRAY  = colors.HexColor("#F2F3F4")
C_DARK_GRAY   = colors.HexColor("#2C3E50")
C_MID_GRAY    = colors.HexColor("#BDC3C7")


def _style(name="Normal", **kwargs) -> ParagraphStyle:
    base = getSampleStyleSheet()[name]
    return ParagraphStyle(name + "_custom", parent=base, **kwargs)


def export_pdf(invoice: Invoice, output_path: str) -> str:
    os.makedirs(os.path.dirname(output_path), exist_ok=True)

    doc = SimpleDocTemplate(
        output_path,
        pagesize=A4,
        leftMargin=15*mm, rightMargin=15*mm,
        topMargin=15*mm, bottomMargin=15*mm,
    )

    W = A4[0] - 30*mm   # usable width
    story = []

    # ── Header ────────────────────────────────────────────────────────────────
    header_data = [[
        Paragraph(invoice.company.name.upper(),
                  _style(fontSize=16, textColor=C_WHITE, fontName="Helvetica-Bold",
                         leading=20, spaceAfter=0)),
        Paragraph("INVOICE",
                  _style(fontSize=20, textColor=C_WHITE, fontName="Helvetica-Bold",
                         alignment=TA_RIGHT, leading=24, spaceAfter=0)),
    ]]
    header_table = Table(header_data, colWidths=[W*0.55, W*0.45], rowHeights=[18*mm])
    header_table.setStyle(TableStyle([
        ("BACKGROUND", (0,0), (0,0), C_DARK_BLUE),
        ("BACKGROUND", (1,0), (1,0), C_ACCENT_BLUE),
        ("LEFTPADDING",   (0,0), (-1,-1), 14),
        ("RIGHTPADDING",  (0,0), (-1,-1), 14),
        ("TOPPADDING",    (0,0), (-1,-1), 0),
        ("BOTTOMPADDING", (0,0), (-1,-1), 0),
        ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
    ]))
    story.append(header_table)
    story.append(Spacer(1, 6*mm))

    # ── Company + Invoice Details ─────────────────────────────────────────────
    company_info = [
        [Paragraph(line, _style(fontSize=8, textColor=C_DARK_GRAY, leading=14))]
        for line in filter(None, [
            invoice.company.address,
            invoice.company.city,
            invoice.company.phone,
            invoice.company.email,
            invoice.company.website,
        ])
    ]

    inv_rows = [
        [Paragraph("<b>Invoice No:</b>", _style(fontSize=8, textColor=C_DARK_GRAY)),
         Paragraph(invoice.invoice_number, _style(fontSize=8, textColor=C_DARK_GRAY))],
        [Paragraph("<b>Issue Date:</b>", _style(fontSize=8, textColor=C_DARK_GRAY)),
         Paragraph(invoice.issue_date, _style(fontSize=8, textColor=C_DARK_GRAY))],
        [Paragraph("<b>Due Date:</b>", _style(fontSize=8, textColor=C_DARK_GRAY)),
         Paragraph(invoice.due_date, _style(fontSize=8, textColor=C_DARK_GRAY))],
        [Paragraph("<b>Currency:</b>", _style(fontSize=8, textColor=C_DARK_GRAY)),
         Paragraph(invoice.currency, _style(fontSize=8, textColor=C_DARK_GRAY))],
    ]

    company_table = Table(company_info, colWidths=[W*0.5])
    company_table.setStyle(TableStyle([
        ("VALIGN", (0,0), (-1,-1), "TOP"),
        ("PADDING", (0,0), (-1,-1), 1),
    ]))

    inv_table = Table(inv_rows, colWidths=[W*0.25, W*0.25])
    inv_table.setStyle(TableStyle([
        ("VALIGN", (0,0), (-1,-1), "TOP"),
        ("PADDING", (0,0), (-1,-1), 2),
        ("ALIGN", (0,0), (0,-1), "RIGHT"),
    ]))

    meta_data = [[company_table, inv_table]]
    meta_table = Table(meta_data, colWidths=[W*0.5, W*0.5])
    meta_table.setStyle(TableStyle([
        ("VALIGN", (0,0), (-1,-1), "TOP"),
        ("PADDING", (0,0), (-1,-1), 2),
    ]))
    story.append(meta_table)
    story.append(Spacer(1, 5*mm))

    # ── Bill To ───────────────────────────────────────────────────────────────
    bill_header = Table(
        [[Paragraph("BILL TO", _style(fontSize=8, textColor=C_WHITE, fontName="Helvetica-Bold"))]],
        colWidths=[W * 0.45]
    )
    bill_header.setStyle(TableStyle([
        ("BACKGROUND", (0,0), (-1,-1), C_DARK_BLUE),
        ("PADDING", (0,0), (-1,-1), 5),
    ]))
    story.append(bill_header)

    bill_rows = [
        [Paragraph(line, _style(fontSize=8, textColor=C_DARK_GRAY, leading=14))]
        for line in filter(None, [
            invoice.customer.company or invoice.customer.name,
            invoice.customer.address,
            invoice.customer.city,
            invoice.customer.email,
            invoice.customer.phone,
        ])
    ]
    bill_body = Table(bill_rows, colWidths=[W * 0.45])
    bill_body.setStyle(TableStyle([
        ("VALIGN", (0,0), (-1,-1), "TOP"),
        ("LEFTPADDING", (0,0), (-1,-1), 5),
        ("RIGHTPADDING", (0,0), (-1,-1), 5),
        ("TOPPADDING", (0,0), (-1,-1), 2),
        ("BOTTOMPADDING", (0,0), (-1,-1), 2),
    ]))
    story.append(bill_body)
    story.append(Spacer(1, 6*mm))

    # ── Items Table ───────────────────────────────────────────────────────────
    items_header = ["#", "Description", "Qty", "Unit Price", "Total"]
    rows = [items_header]

    for idx, item in enumerate(invoice.items, 1):
        rows.append([
            str(idx),
            item.description,
            str(item.quantity),
            f"{invoice.currency} {item.unit_price:,.2f}",
            f"{invoice.currency} {item.total:,.2f}",
        ])

    # Totals
    rows.append(["", "", "", "Subtotal", f"{invoice.currency} {invoice.subtotal:,.2f}"])
    rows.append(["", "", "", f"Tax ({int(invoice.tax_rate*100)}%)", f"{invoice.currency} {invoice.tax_amount:,.2f}"])
    rows.append(["", "", "", "TOTAL DUE", f"{invoice.currency} {invoice.total:,.2f}"])

    n_items = len(invoice.items)
    col_widths = [W*0.05, W*0.42, W*0.10, W*0.20, W*0.23]
    items_table = Table(rows, colWidths=col_widths, repeatRows=1)

    style = TableStyle([
        # Header row
        ("BACKGROUND",  (0, 0), (-1, 0), C_ACCENT_BLUE),
        ("TEXTCOLOR",   (0, 0), (-1, 0), C_WHITE),
        ("FONTNAME",    (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE",    (0, 0), (-1, 0), 9),
        ("ALIGN",       (0, 0), (-1, 0), "CENTER"),
        ("PADDING",     (0, 0), (-1, 0), 7),
        # Body rows
        ("FONTSIZE",    (0, 1), (-1, n_items), 8),
        ("PADDING",     (0, 1), (-1, n_items), 5),
        ("ALIGN",       (2, 1), (-1, n_items), "RIGHT"),
        ("GRID",        (0, 0), (-1, n_items), 0.4, C_MID_GRAY),
        # Alternating row fill
        *[("BACKGROUND", (0, r), (-1, r), C_LIGHT_GRAY)
          for r in range(2, n_items + 1, 2)],
        # Totals rows
        ("FONTSIZE",    (0, n_items+1), (-1, -1), 9),
        ("ALIGN",       (3, n_items+1), (-1, -1), "RIGHT"),
        ("PADDING",     (0, n_items+1), (-1, -1), 5),
        ("BACKGROUND",  (0, n_items+1), (-1, -2), C_LIGHT_BLUE),
        # TOTAL DUE row
        ("BACKGROUND",  (0, -1), (-1, -1), C_DARK_BLUE),
        ("TEXTCOLOR",   (0, -1), (-1, -1), C_WHITE),
        ("FONTNAME",    (3, -1), (-1, -1), "Helvetica-Bold"),
        ("LINEABOVE",   (0, -1), (-1, -1), 1, C_DARK_BLUE),
    ])
    items_table.setStyle(style)
    story.append(items_table)

    # ── Notes ─────────────────────────────────────────────────────────────────
    if invoice.notes:
        story.append(Spacer(1, 6*mm))
        story.append(Paragraph("Notes", _style(fontSize=9, fontName="Helvetica-Bold",
                                               textColor=C_WHITE, backColor=C_DARK_BLUE)))
        story.append(Paragraph(invoice.notes, _style(fontSize=8, textColor=C_DARK_GRAY,
                                                     backColor=C_LIGHT_BLUE)))

    # ── Footer ────────────────────────────────────────────────────────────────
    story.append(Spacer(1, 10*mm))
    story.append(HRFlowable(width="100%", thickness=0.5, color=C_MID_GRAY))
    story.append(Spacer(1, 3*mm))
    story.append(Paragraph(
        f"Thank you for your business!  —  {invoice.company.name}",
        _style(fontSize=8, textColor=C_DARK_GRAY, alignment=TA_CENTER, fontName="Helvetica-Oblique")
    ))

    doc.build(story)
    return output_path
