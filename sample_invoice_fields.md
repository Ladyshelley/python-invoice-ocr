# Sample Invoice Field Mapping Reference

Use this as a reference when testing the processor against your own invoice files.

## Excel Invoice — Expected Layout

The extractor expects:
- Shipper name/address in rows 2-4, column C
- Label-value pairs searchable by text (e.g. "Invoice NO:", "Date:", "Bill to")
- A header row containing: Item, Customer P/N, Vendor P/N, Quantity, Unit, Unit Price, Amount
- Line items in 2-row format: row 1 = quantities/prices, row 2 = PO/description/brand

## PDF Invoice — Regex Patterns

The extractor uses regex to find:
- Invoice number: Invoice No: ABC-12345 or INV# ABC-12345
- Date: dd/mm/yyyy or dd-mm-yyyy format
- Currency: ISO codes (USD, EUR, GBP, JPY, CNY, TWD)
- Incoterm: FOB, CIF, CFR, EXW, FCA, CPT, CIP, DAP, DDP
- Line items: ItemNo VendorPN Qty Unit UnitPrice Amount

## Adding Test Invoices

Place anonymized test invoice files in this folder:
- Replace real company names with "Sample Supplier Co." / "Sample Buyer Ltd."
- Replace real PO numbers with PO-TEST-001, PO-TEST-002
- Replace real amounts with round numbers (100.00, 250.00)
- Remove any personally identifiable information
