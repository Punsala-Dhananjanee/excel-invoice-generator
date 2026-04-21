"""
Invoice Generator System
Generates professional invoices as Excel (.xlsx) and PDF files.
"""

import os
import json
from datetime import datetime, timedelta
from dataclasses import dataclass, field, asdict
from typing import List, Optional


# ─── Data Models ─────────────────────────────────────────────────────────────

@dataclass
class LineItem:
    description: str
    quantity: float
    unit_price: float

    @property
    def total(self) -> float:
        return round(self.quantity * self.unit_price, 2)


@dataclass
class CustomerInfo:
    name: str
    email: str
    address: str
    city: str
    phone: str = ""
    company: str = ""


@dataclass
class CompanyInfo:
    name: str
    address: str
    city: str
    email: str
    phone: str
    website: str = ""
    tax_id: str = ""


@dataclass
class Invoice:
    customer: CustomerInfo
    company: CompanyInfo
    items: List[LineItem]
    invoice_number: str = ""
    issue_date: str = ""
    due_date: str = ""
    tax_rate: float = 0.10          # 10% default
    notes: str = ""
    currency: str = "USD"

    def __post_init__(self):
        if not self.invoice_number:
            self.invoice_number = f"INV-{datetime.now().strftime('%Y%m%d%H%M%S')}"
        if not self.issue_date:
            self.issue_date = datetime.now().strftime("%Y-%m-%d")
        if not self.due_date:
            due = datetime.now() + timedelta(days=30)
            self.due_date = due.strftime("%Y-%m-%d")

    @property
    def subtotal(self) -> float:
        return round(sum(item.total for item in self.items), 2)

    @property
    def tax_amount(self) -> float:
        return round(self.subtotal * self.tax_rate, 2)

    @property
    def total(self) -> float:
        return round(self.subtotal + self.tax_amount, 2)

    def to_dict(self) -> dict:
        return {
            "invoice_number": self.invoice_number,
            "issue_date": self.issue_date,
            "due_date": self.due_date,
            "currency": self.currency,
            "tax_rate": self.tax_rate,
            "notes": self.notes,
            "customer": asdict(self.customer),
            "company": asdict(self.company),
            "items": [asdict(i) for i in self.items],
            "subtotal": self.subtotal,
            "tax_amount": self.tax_amount,
            "total": self.total,
        }

    @classmethod
    def from_dict(cls, data: dict) -> "Invoice":
        customer = CustomerInfo(**data["customer"])
        company = CompanyInfo(**data["company"])
        items = [LineItem(**i) for i in data["items"]]
        return cls(
            customer=customer,
            company=company,
            items=items,
            invoice_number=data.get("invoice_number", ""),
            issue_date=data.get("issue_date", ""),
            due_date=data.get("due_date", ""),
            tax_rate=data.get("tax_rate", 0.10),
            notes=data.get("notes", ""),
            currency=data.get("currency", "USD"),
        )
