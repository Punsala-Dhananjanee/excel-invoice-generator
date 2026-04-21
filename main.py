"""
CLI Invoice Generator
Run this file to generate invoices interactively or from JSON.

Usage:
    python main.py                   → interactive mode
    python main.py --json data.json  → load from JSON file
    python main.py --demo            → generate a demo invoice
"""

import argparse
import json
import os
import sys

from invoice_generator import Invoice, CustomerInfo, CompanyInfo, LineItem
from excel_exporter import export_excel
from pdf_exporter import export_pdf


OUTPUT_DIR = "outputs"


# ─── Helper ───────────────────────────────────────────────────────────────────

def _prompt(label, default=""):
    val = input(f"  {label}" + (f" [{default}]" if default else "") + ": ").strip()
    return val if val else default


def _save_invoice_json(invoice: Invoice, path: str):
    with open(path, "w") as f:
        json.dump(invoice.to_dict(), f, indent=2)


# ─── Interactive Mode ─────────────────────────────────────────────────────────

def run_interactive() -> Invoice:
    print("\n" + "═"*55)
    print("   📄  INVOICE GENERATOR — Interactive Mode")
    print("═"*55)

    print("\n── Your Company ─────────────────────────────────────")
    company = CompanyInfo(
        name    = _prompt("Company Name"),
        address = _prompt("Address"),
        city    = _prompt("City, Country"),
        phone   = _prompt("Phone"),
        email   = _prompt("Email"),
        website = _prompt("Website (optional)"),
        tax_id  = _prompt("Tax ID (optional)"),
    )

    print("\n── Customer / Bill To ───────────────────────────────")
    customer = CustomerInfo(
        name    = _prompt("Customer Name"),
        company = _prompt("Customer Company (optional)"),
        email   = _prompt("Customer Email"),
        address = _prompt("Customer Address"),
        city    = _prompt("Customer City, Country"),
        phone   = _prompt("Customer Phone (optional)"),
    )

    print("\n── Invoice Details ──────────────────────────────────")
    inv_number = _prompt("Invoice Number (leave blank to auto-generate)")
    issue_date = _prompt("Issue Date (YYYY-MM-DD, blank=today)")
    due_date   = _prompt("Due Date (YYYY-MM-DD, blank=+30 days)")
    currency   = _prompt("Currency", "USD")
    tax_rate   = float(_prompt("Tax Rate % (e.g. 10)", "10")) / 100

    print("\n── Line Items ───────────────────────────────────────")
    items = []
    while True:
        print(f"\n  Item #{len(items)+1}")
        desc = _prompt("Description (or press Enter to finish)")
        if not desc:
            if not items:
                print("  ⚠  Please add at least one item.")
                continue
            break
        qty   = float(_prompt("Quantity", "1"))
        price = float(_prompt("Unit Price"))
        items.append(LineItem(description=desc, quantity=qty, unit_price=price))

    notes = _prompt("\nNotes / Payment Terms (optional)")

    return Invoice(
        customer       = customer,
        company        = company,
        items          = items,
        invoice_number = inv_number,
        issue_date     = issue_date,
        due_date       = due_date,
        tax_rate       = tax_rate,
        currency       = currency,
        notes          = notes,
    )


# ─── Demo Invoice ─────────────────────────────────────────────────────────────

def demo_invoice() -> Invoice:
    company = CompanyInfo(
        name    = "Acme Solutions Ltd.",
        address = "123 Business Park, Suite 4",
        city    = "Colombo, Sri Lanka",
        phone   = "+94 11 234 5678",
        email   = "billing@acmesolutions.lk",
        website = "www.acmesolutions.lk",
        tax_id  = "TAX-2024-LK-001",
    )
    customer = CustomerInfo(
        name    = "Ravi Perera",
        company = "TechStart (Pvt) Ltd",
        email   = "ravi@techstart.lk",
        address = "45 Innovation Drive",
        city    = "Kandy, Sri Lanka",
        phone   = "+94 81 987 6543",
    )
    items = [
        LineItem("Web Application Development (40 hrs)", 40, 75.00),
        LineItem("UI/UX Design Services",               1,  500.00),
        LineItem("Cloud Server Setup & Configuration",  1,  250.00),
        LineItem("Monthly Maintenance (3 months)",      3,  150.00),
        LineItem("Domain & SSL Certificate",            1,   89.99),
    ]
    return Invoice(
        customer  = customer,
        company   = company,
        items     = items,
        tax_rate  = 0.10,
        currency  = "USD",
        notes     = "Payment due within 30 days. Bank transfer details: "
                    "Bank of Ceylon, Acc: 0012345678, Swift: BCEYLKLX",
    )


# ─── Output Summary ───────────────────────────────────────────────────────────

def print_summary(invoice: Invoice):
    print("\n" + "─"*55)
    print(f"  Invoice : {invoice.invoice_number}")
    print(f"  To      : {invoice.customer.name} ({invoice.customer.company or ''})")
    print(f"  Date    : {invoice.issue_date}  →  Due: {invoice.due_date}")
    print("  " + "─"*50)
    for item in invoice.items:
        print(f"  {item.description[:35]:<35}  {invoice.currency} {item.total:>8,.2f}")
    print("  " + "─"*50)
    print(f"  {'Subtotal':<38}  {invoice.currency} {invoice.subtotal:>8,.2f}")
    print(f"  {'Tax':<38}  {invoice.currency} {invoice.tax_amount:>8,.2f}")
    print(f"  {'TOTAL DUE':<38}  {invoice.currency} {invoice.total:>8,.2f}")
    print("─"*55)


# ─── Main ─────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(description="Invoice Generator")
    parser.add_argument("--demo", action="store_true", help="Generate demo invoice")
    parser.add_argument("--json", metavar="FILE",     help="Load invoice from JSON file")
    parser.add_argument("--no-pdf",   action="store_true", help="Skip PDF generation")
    parser.add_argument("--no-excel", action="store_true", help="Skip Excel generation")
    args = parser.parse_args()

    # ── Load or create invoice ────────────────────────────────────────────────
    if args.demo:
        invoice = demo_invoice()
        print("✅  Loaded demo invoice.")
    elif args.json:
        with open(args.json) as f:
            invoice = Invoice.from_dict(json.load(f))
        print(f"✅  Loaded invoice from {args.json}")
    else:
        invoice = run_interactive()

    print_summary(invoice)

    # ── Export files ──────────────────────────────────────────────────────────
    base_name = invoice.invoice_number.replace("/", "-")
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    generated = []
    if not args.no_excel:
        xlsx_path = os.path.join(OUTPUT_DIR, f"{base_name}.xlsx")
        export_excel(invoice, xlsx_path)
        generated.append(f"  📊  Excel : {xlsx_path}")

    if not args.no_pdf:
        pdf_path = os.path.join(OUTPUT_DIR, f"{base_name}.pdf")
        export_pdf(invoice, pdf_path)
        generated.append(f"  📄  PDF   : {pdf_path}")

    json_path = os.path.join(OUTPUT_DIR, f"{base_name}.json")
    _save_invoice_json(invoice, json_path)
    generated.append(f"  🗂  JSON  : {json_path}")

    print("\n✅  Invoice generated successfully!")
    for line in generated:
        print(line)
    print()


if __name__ == "__main__":
    main()
