# 🧾 Python Invoice OCR Processor

> Batch-extracts structured data from Excel and PDF invoices into CSV — config-driven, one-click delivery for non-technical users.

![Python](https://img.shields.io/badge/Python-3.8+-3776AB?style=flat&logo=python&logoColor=white)
![openpyxl](https://img.shields.io/badge/openpyxl-Excel-217346?style=flat)
![pdfplumber](https://img.shields.io/badge/pdfplumber-PDF-red?style=flat)
![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)

---

## 📌 The Business Problem

A trading company received dozens of supplier invoices weekly in mixed formats — Excel (.xlsx) and text-based PDF. Finance staff manually re-keyed invoice data into their ERP system, taking 2–3 hours daily with frequent data entry errors.

**Pain points:**
- Manual re-keying from 2 file formats into ERP
- No audit trail of what was processed
- Errors from copy-paste (wrong unit prices, missing PO numbers)
- Staff needed a solution they could run themselves — no technical background

---

## ✅ Solution Overview

A Python batch processor that:

1. Reads all settings from a single `config.xlsx` — **clients only ever touch this file**
2. Scans a source folder for `.xlsx` and `.pdf` invoice files
3. Extracts structured fields: invoice number, date, shipper, buyer, line items, totals
4. Outputs one CSV per invoice + a master summary CSV
5. Logs all errors to a text file for review
6. Runs via a **one-click `.bat` file** — no terminal, no Python knowledge needed

---

## 🏗️ Architecture

```
[run_Processor.bat] — one-click launcher
        |
        +-- Checks Python installed
        +-- Checks config.xlsx exists
        +-- Runs batch_invoice_processor.py
                |
                +-- load_config()
                |     Reads Settings sheet from config.xlsx
                |     Validates required fields
                |
                +-- InvoiceProcessor
                      |
                      |-- process_all_files()
                      |     Scans input folder for .xlsx and .pdf
                      |     Routes each file to correct extractor
                      |
                      |-- extract_from_excel()
                      |     openpyxl: reads header fields by label search
                      |     Maps columns dynamically by header row detection
                      |     Extracts line items (2-row format)
                      |
                      |-- extract_from_pdf()
                      |     pdfplumber: extracts full text
                      |     regex patterns for header fields
                      |     regex patterns for line items
                      |
                      +-- write_to_csv()
                            Outputs HEADER / LINE / TOTAL rows
                            UTF-8 BOM encoding for Excel compatibility
                            Master summary CSV across all files
```

---

## 🔧 What Was Built

| Component | Details |
|---|---|
| **Config interface** | `config.xlsx` — Settings sheet with yellow input cells only |
| **Excel extraction** | `openpyxl` — label-search + dynamic column mapping |
| **PDF extraction** | `pdfplumber` + `regex` — text-based PDFs only |
| **Output format** | CSV per invoice + MASTER summary CSV |
| **Error handling** | Per-file try/catch, error log, processing summary |
| **Client launcher** | `run_Processor.bat` — Windows one-click runner |
| **Encoding** | UTF-8 BOM (`utf-8-sig`) — opens correctly in Excel |

---

## 💡 Key Technical Decisions

### 1. Config-driven architecture
All client-editable settings live in `config.xlsx`. The Python script is locked — clients never open it. This eliminates the most common support issue: clients accidentally breaking scripts by editing them.

### 2. Label-search for Excel extraction
Instead of hardcoding cell addresses (e.g. `ws.cell(3, 2)`), the extractor searches for label text like `"Invoice NO:"` and reads the adjacent cell. This makes the extractor resilient to minor layout changes across supplier invoice formats.

### 3. Dynamic column mapping
The `find_header_row()` method scans for rows containing keywords like `item`, `customer`, `vendor`, `quantity` — then `map_columns()` builds a column index dynamically. This handles invoices where column positions vary by supplier.

### 4. HEADER / LINE / TOTAL row structure
Each CSV output uses three row types. This structure feeds directly into Power Automate Desktop or ERP import templates without post-processing — the client's next step is a direct import, not manual cleanup.

### 5. UTF-8 BOM encoding
`utf-8-sig` ensures CSV files open correctly in Chinese-locale Excel without garbled characters — critical for Taiwan-based clients handling Chinese supplier names and addresses.

---

## 📋 Extracted Fields

### Header Fields
| Field | Source | Notes |
|---|---|---|
| InvoiceNo | Excel label / PDF regex | Primary key for ERP matching |
| InvoiceDate | Excel label / PDF regex | |
| Shipper | Excel cell / PDF company pattern | |
| Buyer | Excel "Bill to" section / PDF regex | |
| Currency | Excel label / PDF regex | |
| PaymentTerm | Excel label / PDF regex | |
| Incoterm | Excel label / PDF regex | FOB, CIF, etc. |
| FromLocation / ToLocation | Excel label / PDF regex | |
| NetWeight / GrossWeight | Excel label | |
| Origin | Excel label / PDF "MADE IN" pattern | |

### Line Item Fields
`ItemNo`, `CustomerPN`, `CustomerPO`, `VendorPN`, `Description`, `Qty`, `Unit`, `UnitPrice`, `Amount`, `Brand`

---

## 🚀 Setup Guide

### Prerequisites
- Windows OS (for `.bat` launcher) — Mac/Linux users see note below
- Python 3.8 or above — [download here](https://www.python.org/downloads/)
- Add Python to PATH during installation

### Step 1: Install dependencies
Open Terminal / Command Prompt and run:
```bash
pip install openpyxl pdfplumber
```

### Step 2: Configure
Open `config.xlsx` and fill in the yellow cells:
- **Client Name** — for output labelling
- **Project Label** — appears in master summary filename
- **Source Folder** — full path to folder containing your invoice files
- **Output Folder** — full path where CSV results should be saved
- **Process Excel / PDF** — set YES or NO for each file type

### Step 3: Run
Double-click `run_Processor.bat`

Results appear in your Output Folder:
- One `*_extracted.csv` per invoice
- One `MASTER_*_SUMMARY.csv` across all files
- `error_log.txt` if any files failed

### Mac / Linux users
Run directly in Terminal:
```bash
python3 batch_invoice_processor.py
```
Ensure `config.xlsx` is in the same folder as the script.

---

## 📁 Repository Structure

```
python-invoice-ocr/
|
|-- README.md                        <- You are here
|-- LICENSE                          <- MIT
|-- CHANGELOG.md                     <- Version history
|-- requirements.txt                 <- Python dependencies
|
|-- src/
|   +-- batch_invoice_processor.py   <- Main processor script
|
|-- config/
|   +-- config.xlsx                  <- Client configuration template
|
|-- run_Processor.bat                <- Windows one-click launcher
|
|-- docs/
|   +-- architecture.md              <- Design notes
|
+-- tests/
    +-- sample_data/
        |-- sample_invoice.xlsx      <- Anonymized Excel invoice sample
        +-- sample_invoice_fields.md <- Field mapping reference
```

---

## 📊 Results

| Metric | Before | After |
|---|---|---|
| Daily data entry time | 2–3 hours | ~5 minutes review |
| Error rate | Manual copy-paste errors | Systematic extraction |
| Audit trail | None | Per-file CSV + master log |
| ERP import | Manual re-key | Direct CSV import |

---

## ⚠️ Limitations

- **PDF extraction requires text-based PDFs** — scanned image PDFs need OCR (pytesseract) as an additional step
- **Excel extraction is tuned for the tested invoice layout** — heavily customised formats may need regex adjustments
- **Windows `.bat` launcher** — Mac/Linux users run via `python3` directly

---

## 👩‍💼 About the Author

**Shelley Lee (Chih Ying Lee)**
Senior Consultant · AI Enablement & Digital Transformation · PMP · UBC MBA

20+ years across IBM, Microsoft, Yahoo, and enterprise operations. I build Python automation packages, M365 Power Platform solutions, and AI-enabled workflows for SMEs — delivered as client-ready, no-code-to-operate packages.

- 🔗 Upwork Profile: *(add your URL)*
- 💼 [LinkedIn](https://www.linkedin.com/in/innovatorshelley/)
- 📧 innovator.shelley@gmail.com

> *Available for freelance automation, AI training, and digital transformation projects.*

---

## 📄 License

MIT — see LICENSE for details.
