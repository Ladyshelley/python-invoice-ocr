# Architecture Notes — Python Invoice OCR Processor

## Design Philosophy

The core principle is **separation of concerns between operator and developer**:
- The client operates via config.xlsx only — yellow cells, no code
- The developer maintains batch_invoice_processor.py
- The .bat file bridges the gap — one double-click, no terminal

This pattern scales to any Python automation package delivered to non-technical clients.

## Why Label-Search Instead of Fixed Cell Addresses

Supplier invoice formats vary across suppliers and months. Hardcoding ws.cell(3, 2) breaks the moment the layout shifts. Label-search (find_cell_value(ws, "Invoice NO:")) is resilient to minor layout drift.

## Why pdfplumber Over PyPDF2

pdfplumber provides table extraction and precise text positioning — critical for structured invoice data. PyPDF2 returns raw text with poor layout preservation. For scanned PDFs, pytesseract + OpenCV is the correct extension path (noted in requirements.txt as optional).

## CSV Row Type Design (HEADER / LINE / TOTAL)

Three row types per invoice allow output to feed directly into:
- Power Automate Desktop import flows
- ERP CSV import templates
- Excel pivot tables for finance review

Without this structure, clients would need to post-process the output — violating the zero-effort-after-delivery principle.

## Error Handling Strategy

Per-file try/catch means one bad invoice never stops the batch. The processor continues, logs the error with timestamp, and reports a clean summary at the end. A finance team processing 50 invoices gets 49 results even if one file is corrupted.

## Known Limitations and Extension Points

1. Scanned PDFs: Add pytesseract + OpenCV as a third extraction path
2. Multi-page Excel: Current extractor reads ws.active only
3. Mac/Linux: .bat is Windows-only — add run_processor.sh for cross-platform
4. Validation layer: Add field validation before CSV write (date format, numeric check)
