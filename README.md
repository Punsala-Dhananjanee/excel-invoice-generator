# 📄 Excel Invoice Generator

A Python CLI tool to generate professional invoices as **Excel (.xlsx)** and **PDF** files.

---

## ✨ Features

- 🖥️ Interactive CLI — enter customer & company info step by step
- 📊 Export to **Excel** with formulas, colors, and professional layout
- 📄 Export to **PDF** with a clean, branded design
- 🗂️ Save/load invoices as **JSON** for reuse
- 🔢 Auto-generated invoice numbers and dates
- 💰 Configurable tax rate and currency
- 📝 Notes / payment terms section

---

## 🗂️ Project Structure

```
excel-invoice-generator/
├── main.py               # CLI entry point
├── invoice_generator.py  # Data models (Invoice, Customer, LineItem)
├── excel_exporter.py     # Excel (.xlsx) generation
├── pdf_exporter.py       # PDF generation
├── requirements.txt
├── data/
│   └── sample_invoice.json   # Example JSON invoice
└── outputs/              # Generated files go here (auto-created)
```

---

## ⚙️ Installation

```bash
git clone https://github.com/Punsala-Dhananjanee/excel-invoice-generator.git
cd excel-invoice-generator
pip install -r requirements.txt
```

---

## 🚀 Usage

### Interactive Mode (guided prompts)
```bash
python main.py
```

### Demo Invoice (no input needed)
```bash
python main.py --demo
```

### Load from JSON File
```bash
python main.py --json data/sample_invoice.json
```

### Flags
| Flag | Description |
|------|-------------|
| `--demo` | Generate a pre-filled demo invoice |
| `--json FILE` | Load invoice data from a JSON file |
| `--no-pdf` | Skip PDF generation |
| `--no-excel` | Skip Excel generation |

All generated files are saved to the `outputs/` directory.

---

## 📦 Dependencies

| Library | Purpose |
|---------|---------|
| `openpyxl` | Excel file generation |
| `reportlab` | PDF file generation |

---

## 📄 JSON Invoice Format

```json
{
  "invoice_number": "INV-2026-001",
  "issue_date": "2026-04-21",
  "due_date": "2026-05-21",
  "currency": "USD",
  "tax_rate": 0.10,
  "notes": "Payment due within 30 days.",
  "company": {
    "name": "Your Company",
    "address": "123 Main St",
    "city": "Colombo, LK",
    "phone": "+94 11 000 0000",
    "email": "billing@yourco.com",
    "website": "www.yourco.com",
    "tax_id": "TAX-001"
  },
  "customer": {
    "name": "John Smith",
    "company": "Client Corp",
    "email": "john@client.com",
    "address": "456 Avenue",
    "city": "Kandy, LK",
    "phone": "+94 81 111 1111"
  },
  "items": [
    { "description": "Web Design", "quantity": 1, "unit_price": 1200.00 },
    { "description": "Hosting (monthly)", "quantity": 12, "unit_price": 25.00 }
  ]
}
```

---

## 🛠️ Tech Stack

- **Python 3.8+**
- [openpyxl](https://openpyxl.readthedocs.io/) — Excel generation
- [ReportLab](https://www.reportlab.com/) — PDF generation

---

## 📃 License

MIT License — free to use, modify, and distribute.
