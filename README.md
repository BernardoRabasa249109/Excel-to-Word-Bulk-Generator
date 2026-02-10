# Excel to Word Bulk Generator

A lightweight Python utility that generates **Word (.docx) documents in bulk** using data from an Excel spreadsheet and a Word template.

This tool is ideal for automating the creation of contracts, reports, invoices, letters, certificates, or any document that follows a repeatable structure.

---

## 🚀 Features

- Generate hundreds or thousands of Word documents in one run
- Use Excel as the single source of truth for document data
- Fully customizable Word templates using Jinja-style placeholders
- Simple, dependency-light Python implementation
- Works offline — no external services required

---

## 🧠 How It Works

1. Prepare a **Word template (.docx)** with placeholders (e.g. `{{ name }}`, `{{ date }}`)
2. Create an **Excel file** where each row represents one document
3. Run the script
4. A personalized Word document is generated for each row in Excel

---

## 📦 Requirements

Install dependencies using `pip`:

```bash
pip install -r requirements.txt
