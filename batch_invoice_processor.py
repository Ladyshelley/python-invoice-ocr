"""
Batch Invoice Processor - Production Solution
Config-driven: reads all settings from config.xlsx in the same folder.
Clients should only ever edit config.xlsx — never this script.
"""

import openpyxl, csv, re, os, sys, glob
from typing import Dict, List, Tuple, Optional
from datetime import datetime


def load_config() -> Dict:
    script_dir  = os.path.dirname(os.path.abspath(__file__))
    config_path = os.path.join(script_dir, "config.xlsx")

    if not os.path.exists(config_path):
        print("=" * 60)
        print("  ERROR: config.xlsx not found!")
        print(f"\n  Expected: {config_path}")
        print("  Place config.xlsx in the same folder as this script.")
        print("=" * 60)
        sys.exit(1)

    try:
        wb = openpyxl.load_workbook(config_path, data_only=True)
        ws = wb["Settings"]
    except Exception as e:
        print(f"  ERROR: Could not read config.xlsx\n  {e}")
        print("  Make sure the file is not open in Excel.")
        sys.exit(1)

    def val(row):
        v = ws.cell(row, 3).value
        return str(v).strip() if v is not None else ""

    def yn(row):
        return val(row).upper() == "YES"

    config = {
        "client_name":    val(3)  or "Client",
        "project_label":  val(4)  or "InvoiceProcessor",
        "input_folder":   val(7),
        "output_folder":  val(8),
        "error_log_path": val(9),
        "process_excel":  yn(12),
        "process_pdf":    yn(13),
    }
    wb.close()

    errors = []
    if not config["input_folder"]:  errors.append("  - Source Folder (row 7) is empty")
    if not config["output_folder"]: errors.append("  - Output Folder (row 8) is empty")
    if errors:
        print("  ERROR: config.xlsx is missing required settings:")
        for e in errors: print(e)
        sys.exit(1)

    if not config["process_excel"] and not config["process_pdf"]:
        print("  ERROR: No file types enabled. Set Excel or PDF to YES in config.xlsx.")
        sys.exit(1)

    return config


class InvoiceProcessor:

    def __init__(self, config: Dict):
        self.input_folder   = config["input_folder"]
        self.output_folder  = config["output_folder"]
        self.process_excel  = config["process_excel"]
        self.process_pdf    = config["process_pdf"]
        self.client_name    = config["client_name"]
        self.project_label  = config["project_label"]
        raw_log = config.get("error_log_path", "").strip()
        self.error_log_path = raw_log if raw_log else os.path.join(self.output_folder, "error_log.txt")
        self.processed_files = []
        self.failed_files    = []
        os.makedirs(self.output_folder, exist_ok=True)

    def process_all_files(self):
        print(f"Client  : {self.client_name}")
        print(f"Project : {self.project_label}")
        print(f"Input   : {self.input_folder}")
        print(f"Output  : {self.output_folder}\n")

        if not os.path.exists(self.input_folder):
            print(f"ERROR: Source folder not found: {self.input_folder}")
            print("Check the Source Folder path in config.xlsx.")
            return

        all_files = []
        excel_count = pdf_count = 0
        if self.process_excel:
            ef  = glob.glob(os.path.join(self.input_folder, "*.xlsx"))
            ef += glob.glob(os.path.join(self.input_folder, "*.xls"))
            excel_count = len(ef)
            all_files  += ef
        if self.process_pdf:
            pf = glob.glob(os.path.join(self.input_folder, "*.pdf"))
            pdf_count  = len(pf)
            all_files += pf

        print(f"Found {excel_count} Excel file(s) and {pdf_count} PDF file(s)")
        print(f"Total : {len(all_files)} file(s) to process\n")

        if not all_files:
            print("No files found to process.")
            return

        for idx, file_path in enumerate(all_files, 1):
            filename = os.path.basename(file_path)
            print(f"[{idx}/{len(all_files)}] Processing: {filename}")
            try:
                if file_path.lower().endswith(('.xlsx', '.xls')):
                    data = self.extract_from_excel(file_path)
                elif file_path.lower().endswith('.pdf'):
                    data = self.extract_from_pdf(file_path)
                else:
                    print("  Unsupported file type, skipping"); continue

                base_name   = os.path.splitext(filename)[0]
                output_file = os.path.join(self.output_folder, f"{base_name}_extracted.csv")
                self.write_to_csv(data, output_file)
                self.processed_files.append({
                    'filename': filename, 'invoice_no': data['header'].get('InvoiceNo', 'N/A'),
                    'line_items': len(data['line_items']), 'output_file': output_file
                })
                print(f"  OK  Invoice: {data['header'].get('InvoiceNo','N/A')}, Items: {len(data['line_items'])}")
            except Exception as e:
                print(f"  FAIL  {e}")
                self.failed_files.append({'filename': filename, 'error': str(e)})
                self.log_error(filename, str(e))

        self.print_summary()
        self.create_master_summary()

    def extract_from_excel(self, file_path: str) -> Dict:
        wb = openpyxl.load_workbook(file_path, data_only=True)
        ws = wb.active
        data = {'header': {}, 'line_items': [], 'totals': {},
                'source_file': os.path.basename(file_path), 'file_type': 'EXCEL'}
        h = data['header']
        h['Shipper']        = str(ws.cell(2, 3).value or "").strip()
        h['ShipperAddress'] = str(ws.cell(3, 3).value or "").strip()
        h['ShipperTel'] = h['ShipperFax'] = ""
        for label, key in [("Invoice NO:", 'InvoiceNo'), ("Date:", 'InvoiceDate'),
                            ("Delivery NO:", 'DeliveryNo'), ("Incoterm:", 'Incoterm'),
                            ("Ship By", 'ShipBy'), ("Payment term", 'PaymentTerm'),
                            ("Currency", 'Currency'), ("From :", 'FromLocation'),
                            ("To :", 'ToLocation'), ("Shipping Mark:", 'ShippingMark'),
                            ("Net Weight", 'NetWeight'), ("Gross Weight", 'GrossWeight'),
                            ("Total CTN", 'TotalCTN'), ("Origin", 'Origin')]:
            h[key] = self.get_value_next_to_label(ws, label)

        bill_to = self.find_cell_value(ws, "Bill to")
        if bill_to:
            r, c = bill_to
            h['Buyer'] = str(ws.cell(r+1, c).value or "").strip()
            h['BuyerAddress'] = str(ws.cell(r+2, c).value or "").strip()
            h['BuyerTel'] = ""
            for rr in range(r+1, min(r+6, ws.max_row)):
                cv = ws.cell(rr, c).value
                if cv and "contact" in str(cv).lower():
                    tv = ws.cell(rr, 7).value
                    if tv: h['BuyerTel'] = str(tv).strip()
                    break
        else:
            h['Buyer'] = h['BuyerAddress'] = h['BuyerTel'] = ""

        ship_to = self.find_cell_value(ws, "Ship to")
        h['Destination'] = str(ws.cell(ship_to[0]+1, ship_to[1]).value or "").strip() if ship_to else ""

        if not h['Origin']:
            rem = self.find_cell_value(ws, "REMARKS")
            if rem:
                txt = str(ws.cell(rem[0]+1, rem[1]).value or "")
                m = re.search(r'MADE IN\s+(\w+)', txt, re.IGNORECASE)
                if m: h['Origin'] = m.group(1)

        header_row = self.find_header_row(ws)
        if not header_row:
            wb.close(); return data
        col_map = self.map_columns(ws, header_row)
        row = header_row + 2
        while row < ws.max_row:
            iv = ws.cell(row, col_map.get('item', 1)).value
            if not iv: row += 1; continue
            is_ = str(iv).strip()
            if 'TOTAL' in is_.upper():
                qv = ws.cell(row, col_map.get('qty', 8)).value
                av = ws.cell(row, col_map.get('amount', 12)).value
                data['totals']['TotalQty']    = str(qv) if qv else ""
                data['totals']['TotalAmount'] = str(av) if av else ""
                break
            if not is_.replace('.','').replace(',','').isdigit(): row += 1; continue
            data['line_items'].append({
                'ItemNo':      is_,
                'CustomerPN':  str(ws.cell(row,   col_map.get('customer_pn', 2)).value or "").strip(),
                'VendorPN':    str(ws.cell(row,   col_map.get('vendor_pn',   5)).value or "").strip(),
                'Qty':         str(ws.cell(row,   col_map.get('qty',         8)).value or "").strip(),
                'Unit':        str(ws.cell(row,   col_map.get('unit',        9)).value or "").strip(),
                'UnitPrice':   str(ws.cell(row,   col_map.get('unit_price', 10)).value or "").strip(),
                'Amount':      str(ws.cell(row,   col_map.get('amount',     12)).value or "").strip(),
                'CustomerPO':  str(ws.cell(row+1, col_map.get('customer_pn', 2)).value or "").strip(),
                'Description': str(ws.cell(row+1, col_map.get('vendor_pn',   5)).value or "").strip(),
                'Brand':       str(ws.cell(row+1, col_map.get('unit_price', 10)).value or "").strip(),
            })
            row += 2
        wb.close()
        return data

    def extract_from_pdf(self, file_path: str) -> Dict:
        data = {'header': {}, 'line_items': [], 'totals': {},
                'source_file': os.path.basename(file_path), 'file_type': 'PDF'}
        try:
            import pdfplumber
        except ImportError:
            print("  pdfplumber not installed. Run: pip install pdfplumber"); return data
        try:
            with pdfplumber.open(file_path) as pdf:
                full_text = "".join(p.extract_text() + "\n\n" for p in pdf.pages if p.extract_text())
            if not full_text.strip():
                print("  No text found — may be a scanned PDF"); return data
            data['header']     = self.extract_pdf_header_fields(full_text)
            data['line_items'] = self.extract_pdf_line_items(full_text)
            data['totals']     = self.extract_pdf_totals(full_text)
        except Exception as e:
            print(f"  PDF extraction error: {e}")
        return data

    def extract_pdf_header_fields(self, text: str) -> Dict:
        h = {}
        patterns = {
            'InvoiceNo':   [r'Invoice\s*No\s*[:\.]?\s*([A-Z0-9\-]+)', r'INV[OICE]*\s*[#:]?\s*([A-Z0-9\-]+)'],
            'InvoiceDate': [r'Invoice\s*Date\s*[:\.]?\s*(\d{1,2}[\/\-]\d{1,2}[\/\-]\d{2,4})', r'Date\s*[:\.]?\s*(\d{1,2}[\/\-]\d{1,2}[\/\-]\d{2,4})'],
            'ShippingNo':  [r'Shipping\s*No\s*[:\.]?\s*([A-Z0-9]+)'],
            'Currency':    [r'(?:^|\s)(USD|EUR|GBP|JPY|CNY|TWD)(?:\s|$)', r'Currency\s*[:\.]?\s*([A-Z]{3})'],
            'PaymentTerm': [r'Payment\s*Term\s*[:\.]?\s*([A-Z0-9\/\s]+)', r'Terms?\s*[:\.]?\s*(T\/T|L\/C|D\/P|D\/A)'],
            'Incoterm':    [r'(FOB|CIF|CFR|EXW|FCA|CPT|CIP|DAP|DPU|DDP)\s+[A-Z]+'],
            'ShipBy':      [r'Per\s*S\.S\.\s*[\":]?\s*([^\"]+)[\"]?', r'Vessel\s*[:\.]?\s*(.+?)(?:\n|Sailing)'],
            'FromLocation':[r'From\s*[:\.]?\s*([A-Z\s]+?)(?:\s+To|\n)'],
            'ToLocation':  [r'To\s*[:\.]?\s*([A-Z\s]+?)(?:\s+Via|\n)'],
        }
        for field, plist in patterns.items():
            for p in plist:
                m = re.search(p, text, re.IGNORECASE | re.MULTILINE)
                if m: h[field] = m.group(1).strip(); break
            if field not in h: h[field] = ""

        sm = re.search(r'^([^\n]+(?:CO\.,?\s*LTD|COMPANY|CORP|INC)\.?)', text, re.MULTILINE | re.IGNORECASE)
        h['Shipper'] = sm.group(1).strip() if sm else ""
        h['Buyer'] = ""
        for p in [r'Bill\s+to\s*[:\.]?\s*([^\n]+)', r'Sold\s+to\s*[:\.]?\s*([^\n]+)']:
            m = re.search(p, text, re.IGNORECASE)
            if m: h['Buyer'] = m.group(1).strip(); break
        if h['Buyer']:
            am = re.search(re.escape(h['Buyer']) + r'\s*\n\s*([^\n]+)', text)
            h['BuyerAddress'] = am.group(1).strip() if am else ""
        else:
            h['BuyerAddress'] = ""
        for f in ['ShipperAddress','ShipperTel','ShipperFax','BuyerTel',
                  'Destination','ShippingMark','NetWeight','GrossWeight','TotalCTN','Origin','DeliveryNo']:
            if f not in h: h[f] = ""
        om = re.search(r'MADE\s+IN\s+([A-Z\s]+)', text, re.IGNORECASE)
        if om: h['Origin'] = om.group(1).strip().split()[0]
        return h

    def extract_pdf_line_items(self, text: str) -> List[Dict]:
        items = []
        pat = r'(\d+)\s+([A-Z0-9\-]+)\s+([0-9,]+)\s+(pcs|ea|set|unit|box|kg|kgs)\s+\$?\s*([0-9.,]+)\s+\$?\s*([0-9.,]+)'
        for m in re.finditer(pat, text, re.IGNORECASE):
            pn = m.group(2); qty = m.group(3)
            dm = re.search(rf'{re.escape(pn)}\s+{re.escape(qty)}.*?\n\s*([^\n]+)', text)
            items.append({'ItemNo': m.group(1), 'CustomerPN': '', 'VendorPN': pn, 'Qty': qty,
                          'Unit': m.group(4), 'UnitPrice': m.group(5), 'Amount': m.group(6),
                          'CustomerPO': '', 'Description': dm.group(1).strip() if dm else '', 'Brand': ''})
        return items

    def extract_pdf_totals(self, text: str) -> Dict:
        m = re.search(r'Total\s*[:\.]?\s+.*?([0-9,]+)\s+(pcs|ea|set|unit).*?\$?\s*([0-9.,]+)', text, re.IGNORECASE)
        return {'TotalQty': m.group(1), 'TotalAmount': m.group(3)} if m else {'TotalQty': '', 'TotalAmount': ''}

    def write_to_csv(self, data: Dict, output_path: str):
        COLS = ['SourceFile','FileType','RowType','InvoiceNo','InvoiceDate','DeliveryNo',
                'Incoterm','ShipBy','PaymentTerm','Currency','FromLocation','ToLocation',
                'Buyer','BuyerAddress','BuyerTel','Destination','ShippingMark','Shipper',
                'ShipperAddress','ShipperTel','ShipperFax','NetWeight','GrossWeight',
                'TotalCTN','Origin','ItemNo','CustomerPN','CustomerPO','VendorPN',
                'Description','ItemQty','Unit','ItemUnitPrice','ItemAmount','Brand','TotalAmount']
        with open(output_path, 'w', newline='', encoding='utf-8-sig') as f:
            writer = csv.writer(f)
            writer.writerow(COLS)
            h = data['header']; src = data.get('source_file',''); ft = data.get('file_type','UNKNOWN')
            def base(rt):
                return [src,ft,rt,h.get('InvoiceNo',''),h.get('InvoiceDate',''),h.get('DeliveryNo',''),
                        h.get('Incoterm',''),h.get('ShipBy',''),h.get('PaymentTerm',''),h.get('Currency',''),
                        h.get('FromLocation',''),h.get('ToLocation',''),h.get('Buyer',''),h.get('BuyerAddress',''),
                        h.get('BuyerTel',''),h.get('Destination',''),h.get('ShippingMark',''),h.get('Shipper',''),
                        h.get('ShipperAddress',''),h.get('ShipperTel',''),h.get('ShipperFax',''),
                        h.get('NetWeight',''),h.get('GrossWeight',''),h.get('TotalCTN',''),h.get('Origin','')]
            writer.writerow(base('HEADER') + ['','','','','','','','','','',''])
            for it in data['line_items']:
                writer.writerow(base('LINE') + [it['ItemNo'],it['CustomerPN'],it['CustomerPO'],
                    it['VendorPN'],it['Description'],it['Qty'],it['Unit'],it['UnitPrice'],it['Amount'],it['Brand'],''])
            t = data['totals']
            writer.writerow(base('TOTAL') + ['','','','','',t.get('TotalQty',''),'','',t.get('TotalAmount',''),'',t.get('TotalAmount','')])

    def create_master_summary(self):
        label = self.project_label.replace(' ', '_')
        path  = os.path.join(self.output_folder, f"MASTER_{label}_SUMMARY.csv")
        with open(path, 'w', newline='', encoding='utf-8-sig') as f:
            writer = csv.writer(f)
            writer.writerow(['Client','SourceFile','InvoiceNo','LineItems','Status','OutputFile','ErrorMessage'])
            for it in self.processed_files:
                writer.writerow([self.client_name,it['filename'],it['invoice_no'],it['line_items'],'SUCCESS',it['output_file'],''])
            for it in self.failed_files:
                writer.writerow([self.client_name,it['filename'],'N/A',0,'FAILED','',it['error']])
        print(f"\nMaster summary: {path}")

    def log_error(self, filename: str, error: str):
        with open(self.error_log_path, 'a', encoding='utf-8') as f:
            f.write(f"[{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] {filename}: {error}\n")

    def print_summary(self):
        print("\n" + "="*60 + "\nPROCESSING SUMMARY\n" + "="*60)
        print(f"Successfully processed : {len(self.processed_files)}")
        print(f"Failed                 : {len(self.failed_files)}")
        if self.processed_files:
            print("\nSuccessful:")
            for it in self.processed_files:
                print(f"  - {it['filename']}: Invoice {it['invoice_no']}, {it['line_items']} items")
        if self.failed_files:
            print("\nFailed:")
            for it in self.failed_files:
                print(f"  - {it['filename']}: {it['error']}")
        print("="*60 + "\n")

    def find_cell_value(self, ws, search_text: str) -> Optional[Tuple[int, int]]:
        for row in range(1, ws.max_row + 1):
            for col in range(1, ws.max_column + 1):
                cv = ws.cell(row, col).value
                if cv and search_text.lower() in str(cv).lower():
                    return (row, col)
        return None

    def get_value_next_to_label(self, ws, label: str, offset_col: int = 1) -> str:
        pos = self.find_cell_value(ws, label)
        if pos:
            row, col = pos
            for i in range(offset_col, offset_col + 3):
                if col + i <= ws.max_column:
                    v = ws.cell(row, col + i).value
                    if v and str(v).strip(): return str(v).strip()
        return ""

    def find_header_row(self, ws) -> Optional[int]:
        for row in range(1, min(50, ws.max_row)):
            txt = " ".join(str(ws.cell(row, c).value).lower() for c in range(1, 15) if ws.cell(row, c).value)
            if all(t in txt for t in ['item', 'customer', 'vendor', 'quantity']):
                return row
        return None

    def map_columns(self, ws, header_row: int) -> Dict:
        col_map = {}
        for col in range(1, min(20, ws.max_column + 1)):
            hv = str(ws.cell(header_row, col).value or "").lower()
            if   'item' in hv and 'item' not in col_map:         col_map['item']       = col
            elif 'customer p/n' in hv:                           col_map['customer_pn'] = col
            elif 'vendor p/n'   in hv:                           col_map['vendor_pn']  = col
            elif 'quantity' in hv or 'qty' in hv:                col_map['qty']        = col
            elif 'unit' in hv and 'unit' not in col_map:         col_map['unit']       = col
            elif 'unit price' in hv or ('price' in hv and 'unit_price' not in col_map): col_map['unit_price'] = col
            elif 'total amount' in hv or 'amount' in hv:         col_map['amount']     = col
        return col_map


def main():
    print("=" * 60 + "\n  BATCH INVOICE PROCESSOR\n" + "=" * 60 + "\n")
    config    = load_config()
    processor = InvoiceProcessor(config)
    processor.process_all_files()
    print(f"\nBatch processing complete! Check: {config['output_folder']}")


if __name__ == "__main__":
    main()
