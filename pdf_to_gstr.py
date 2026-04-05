#!/usr/bin/env python3
"""Extract invoice data from CAPREFINDIA PDF invoices and append to GSTR-1 XLSX."""

import argparse
import re
from datetime import datetime
from pathlib import Path

import pdfplumber
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter

SELLER_STATE_CODE = "24"  # Gujarat

# Number formats matching the existing XLSX
MONEY_FMT = '_ * #,##0.00_ ;_ * \\-#,##0.00_ ;_ * "-"??_ ;_ @_ '
QTY_FMT = "0"
DATE_FMT = "mm-dd-yy"
MONTH_FMT = "mmm-yy"
RATE_FMT = "0%"

SALES_HEADERS = {
    "B": "B2B/B2C",
    "C": "Month",
    "D": "Sr No",
    "E": "Sales/CN/DN",
    "F": "Invoice No.",
    "G": "Date",
    "H": "Name",
    "I": "GST Number",
    "J": "HSN Code",
    "K": "Item Description",
    "L": "Concat",
    "M": "State",
    "N": "Qty",
    "O": "UOM",
    "P": "Taxable Value",
    "Q": "Freight",
    "R": "Total Taxable Value",
    "S": "IGST",
    "T": "CGST",
    "U": "SGST",
    "V": "Invoice Value",
    "W": "Tax Rate",
}


def parse_amount(s):
    """Parse '₹ 99,600.00' or '99600.00' to float."""
    if not s:
        return 0.0
    s = s.replace("₹", "").replace(",", "").strip()
    return float(s)


def extract_invoice_data(pdf_path):
    """Extract structured invoice data from a CAPREFINDIA PDF invoice."""
    with pdfplumber.open(pdf_path) as pdf:
        tables = []
        for page in pdf.pages:
            page_tables = page.extract_tables()
            if page_tables:
                tables.extend(page_tables)

    if not tables:
        raise ValueError(f"No tables found in {pdf_path}")

    table = tables[0]  # Main invoice table

    # --- Invoice Details (from the header section) ---
    # The invoice details cell is typically in row index 2, last column
    invoice_details_cell = ""
    bill_to_cell = ""
    for row in table:
        for cell in row:
            if cell and "Invoice No." in cell:
                invoice_details_cell = cell
            if cell and "GSTIN" in cell and "Bill To" not in cell and "CAPREFINDIA" not in cell:
                # This is the Bill To cell with buyer info
                if "State:" in cell and not bill_to_cell:
                    bill_to_cell = cell

    # Invoice number
    inv_match = re.search(r"Invoice No\.\s*:\s*(.+?)(?:\n|$)", invoice_details_cell)
    invoice_no = inv_match.group(1).strip() if inv_match else ""
    # Fix line-break in invoice number (e.g., "AHD/25-\n26/709")
    if "\n" in invoice_details_cell:
        # Get the full invoice number by joining broken lines
        inv_match2 = re.search(r"Invoice No\.\s*:\s*(.+?)\n(\S+)", invoice_details_cell)
        if inv_match2:
            part1 = inv_match2.group(1).strip()
            part2 = inv_match2.group(2).strip()
            if part1.endswith("-"):
                invoice_no = part1 + part2
            # If part2 looks like continuation (e.g. "26/709")
            elif re.match(r"\d+/", part2):
                invoice_no = part1 + part2

    # Invoice date
    date_match = re.search(r"Date\s*:\s*(\d{2}-\d{2}-\d{4})", invoice_details_cell)
    invoice_date = datetime.strptime(date_match.group(1), "%d-%m-%Y") if date_match else None

    # Place of supply (may span two lines like "09-Uttar\nPradesh")
    pos_match = re.search(r"Place of supply\s*:\s*(.+?)(?:\n|$)", invoice_details_cell)
    place_of_supply = pos_match.group(1).strip() if pos_match else ""
    # Check if next line is a continuation (e.g., "Pradesh")
    if pos_match:
        pos_rest = re.search(
            r"Place of supply\s*:\s*.+?\n([A-Za-z]+)\s*(?:\n|$)", invoice_details_cell
        )
        if pos_rest and not re.match(r"(Due|PO|E-way|Date|Invoice)", pos_rest.group(1)):
            place_of_supply += " " + pos_rest.group(1).strip()

    # Document type
    full_text = "\n".join(str(cell) for row in table for cell in row if cell)
    doc_type = "Sales"
    if re.search(r"Credit\s+Note", full_text, re.IGNORECASE):
        doc_type = "Credit Note"
    elif re.search(r"Debit\s+Note", full_text, re.IGNORECASE):
        doc_type = "Debit Note"

    # --- Buyer info from Bill To cell ---
    buyer_name = ""
    buyer_gstin = ""
    buyer_state = ""

    if bill_to_cell:
        lines = bill_to_cell.strip().split("\n")
        buyer_name = lines[0].strip() if lines else ""
        gstin_match = re.search(r"GSTIN\s*:\s*(\w{15})", bill_to_cell)
        buyer_gstin = gstin_match.group(1) if gstin_match else ""
        state_match = re.search(r"State\s*:\s*(.+?)(?:\n|$)", bill_to_cell)
        buyer_state = state_match.group(1).strip() if state_match else ""

    if not place_of_supply:
        place_of_supply = buyer_state

    # --- Tax type from tax summary ---
    is_interstate = "IGST" in full_text and not re.search(r"\bCGST\b", full_text)

    # --- Line items from the items row ---
    # Find header row and items row, then map columns dynamically
    line_items = []
    header_row = None
    header_row_idx = None
    items_row = None

    for idx, row in enumerate(table):
        if not row:
            continue
        # Find the header row with "#", "Item name", etc.
        if row[0] and str(row[0]).strip() == "#":
            header_row = row
            header_row_idx = idx
            continue
        # Items row follows header — has digit(s) in first cell
        if header_row and not row[0]:
            continue
        if header_row and row[0]:
            first_cell = str(row[0]).strip()
            if re.match(r"^\d+(\n\d+)*$", first_cell):
                items_row = row
                break

    if items_row and header_row:
        # Build column index map from header row
        col_map = {}
        for i, cell in enumerate(header_row):
            if cell is None:
                continue
            cell_clean = cell.strip().lower().replace("\n", " ")
            if cell_clean == "#":
                col_map["num"] = i
            elif "item" in cell_clean:
                col_map["name"] = i
            elif "hsn" in cell_clean:
                col_map["hsn"] = i
            elif "quantity" in cell_clean:
                col_map["qty"] = i
            elif cell_clean == "unit":
                col_map["uom"] = i
            elif "price" in cell_clean:
                col_map["price"] = i
            elif "taxable" in cell_clean:
                col_map["taxable"] = i
            elif "gst" in cell_clean:
                col_map["gst"] = i
            elif "amount" in cell_clean and "taxable" not in cell_clean:
                col_map["total"] = i

        def get_col(key):
            idx = col_map.get(key)
            if idx is not None and idx < len(items_row):
                return str(items_row[idx] or "").strip().split("\n")
            return []

        item_nums = get_col("num")
        names_raw = get_col("name")
        hsn_raw = get_col("hsn")
        qty_raw = get_col("qty")
        uom_raw = get_col("uom")
        price_raw = get_col("price")
        taxable_raw = get_col("taxable")
        gst_raw = get_col("gst")
        total_raw = get_col("total")

        n_items = len(item_nums)

        # Merge multi-line item names back to n_items entries
        # Heuristic: we know exactly how many items there are (n_items).
        # Lines with digits likely start a new item; lines without are continuations.
        # If that doesn't produce the right count, fall back to even splitting.
        hsn_codes = [h.strip() for h in hsn_raw if h.strip()]
        names = []
        for line in names_raw:
            line = line.strip()
            if not line:
                continue
            if re.search(r"\d", line) and len(names) < n_items:
                names.append(line)
            elif names:
                names[-1] += " " + line
            else:
                names.append(line)

        # If digit heuristic didn't work (e.g., "CORAL CXL" has no digits), fall back
        if len(names) != n_items:
            raw_lines = [l.strip() for l in names_raw if l.strip()]
            if len(raw_lines) == n_items:
                names = raw_lines
            elif len(raw_lines) > n_items:
                # Evenly split lines into n_items groups
                names = []
                per_item = len(raw_lines) / n_items
                for i in range(n_items):
                    start = int(round(i * per_item))
                    end = int(round((i + 1) * per_item))
                    names.append(" ".join(raw_lines[start:end]))

        # Parse amounts (strip ₹ symbol)
        prices = [parse_amount(p) for p in price_raw if p.strip()]
        taxable_amounts = [parse_amount(t) for t in taxable_raw if t.strip()]
        quantities = [float(q.replace(",", "").strip()) for q in qty_raw if q.strip()]
        uoms = [u.strip() for u in uom_raw if u.strip()]
        totals = [parse_amount(t) for t in total_raw if t.strip()]

        # GST amounts and rates - format is "₹ 17928.00\n(18%)\n₹ 16398.00\n(18%)..."
        gst_amounts = []
        tax_rates = []
        for line in gst_raw:
            line = line.strip()
            if not line:
                continue
            if line.startswith("₹") or line.startswith("-"):
                gst_amounts.append(parse_amount(line))
            rate_match = re.match(r"\((\d+)%\)", line)
            if rate_match:
                tax_rates.append(int(rate_match.group(1)))

        sign = -1 if doc_type in ("Credit Note", "Debit Note") else 1

        for i in range(min(n_items, len(names), len(hsn_codes))):
            gst_amount = gst_amounts[i] if i < len(gst_amounts) else 0
            tax_rate = tax_rates[i] if i < len(tax_rates) else 18

            if is_interstate:
                igst = gst_amount
                cgst = 0.0
                sgst = 0.0
            else:
                igst = 0.0
                cgst = round(gst_amount / 2, 2)
                sgst = round(gst_amount / 2, 2)

            line_items.append(
                {
                    "description": names[i] if i < len(names) else "",
                    "hsn_code": int(hsn_codes[i]) if i < len(hsn_codes) else 0,
                    "quantity": (quantities[i] if i < len(quantities) else 0) * sign,
                    "uom": uoms[i] if i < len(uoms) else "",
                    "taxable_amount": round(
                        (taxable_amounts[i] if i < len(taxable_amounts) else 0) * sign, 2
                    ),
                    "tax_rate": tax_rate / 100,
                    "igst": round(igst * sign, 2),
                    "cgst": round(cgst * sign, 2),
                    "sgst": round(sgst * sign, 2),
                    "total": round(
                        (totals[i] if i < len(totals) else 0) * sign, 2
                    ),
                }
            )

    return {
        "invoice_number": invoice_no,
        "invoice_date": invoice_date,
        "doc_type": doc_type,
        "buyer_name": buyer_name,
        "buyer_gstin": buyer_gstin,
        "place_of_supply": place_of_supply,
        "is_b2b": bool(buyer_gstin),
        "line_items": line_items,
    }


def create_sales_workbook(xlsx_path):
    """Create a new GSTR-1 workbook with the Sales sheet structure."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Sales"

    # Write headers at row 8
    for col_letter, header in SALES_HEADERS.items():
        cell = ws[f"{col_letter}8"]
        cell.value = header

    # Write SUM formulas at row 7 (will cover rows 9 onward)
    sum_cols = ["N", "P", "Q", "R", "S", "T", "U", "V"]
    for col in sum_cols:
        ws[f"{col}7"] = f"=SUM({col}9:{col}9)"

    wb.save(xlsx_path)
    print(f"Created new workbook: {xlsx_path}")


def append_to_sales_sheet(xlsx_path, invoices):
    """Append extracted invoice data to the Sales sheet."""
    if not xlsx_path.exists():
        create_sales_workbook(xlsx_path)

    wb = load_workbook(xlsx_path)
    ws = wb["Sales"]

    # Find the next empty row by scanning column D (Sr No)
    next_row = 9
    last_serial = 0
    for row in range(9, ws.max_row + 2):
        val = ws.cell(row=row, column=4).value  # Column D
        if val is None:
            next_row = row
            break
        if isinstance(val, (int, float)):
            last_serial = int(val)

    # Check if we have a template row to copy formats from
    has_template = ws.cell(row=9, column=2).value is not None

    serial = last_serial
    rows_added = 0

    for inv in invoices:
        for item in inv["line_items"]:
            serial += 1
            row = next_row + rows_added

            # B: B2B/B2C
            ws.cell(row=row, column=2, value="B2B" if inv["is_b2b"] else "B2C")

            # C: Month (1st of invoice month)
            if inv["invoice_date"]:
                month_dt = inv["invoice_date"].replace(day=1)
                cell_c = ws.cell(row=row, column=3, value=month_dt)
                cell_c.number_format = MONTH_FMT

            # D: Sr No
            ws.cell(row=row, column=4, value=serial)

            # E: Sales/CN/DN
            ws.cell(row=row, column=5, value=inv["doc_type"])

            # F: Invoice No.
            ws.cell(row=row, column=6, value=inv["invoice_number"])

            # G: Date
            if inv["invoice_date"]:
                cell_g = ws.cell(row=row, column=7, value=inv["invoice_date"])
                cell_g.number_format = DATE_FMT

            # H: Name
            ws.cell(row=row, column=8, value=inv["buyer_name"])

            # I: GST Number
            ws.cell(row=row, column=9, value=inv["buyer_gstin"])

            # J: HSN Code
            ws.cell(row=row, column=10, value=item["hsn_code"])

            # K: Item Description
            ws.cell(row=row, column=11, value=item["description"])

            # L: Concat formula
            ws.cell(row=row, column=12, value=f"=F{row}&K{row}")

            # M: State / Place of Supply
            ws.cell(row=row, column=13, value=inv["place_of_supply"])

            # N: Qty
            cell_n = ws.cell(row=row, column=14, value=item["quantity"])
            cell_n.number_format = QTY_FMT

            # O: UOM
            ws.cell(row=row, column=15, value=item["uom"])

            # P: Taxable Value
            cell_p = ws.cell(row=row, column=16, value=item["taxable_amount"])
            cell_p.number_format = MONEY_FMT

            # Q: Freight (empty)

            # R: Total Taxable Value (same as P, no freight)
            cell_r = ws.cell(row=row, column=18, value=item["taxable_amount"])
            cell_r.number_format = MONEY_FMT

            # S: IGST
            cell_s = ws.cell(row=row, column=19, value=item["igst"])
            cell_s.number_format = MONEY_FMT

            # T: CGST
            cell_t = ws.cell(row=row, column=20, value=item["cgst"])
            cell_t.number_format = MONEY_FMT

            # U: SGST
            cell_u = ws.cell(row=row, column=21, value=item["sgst"])
            cell_u.number_format = MONEY_FMT

            # V: Invoice Value formula
            ws.cell(row=row, column=22, value=f"=R{row}+S{row}+T{row}+U{row}")

            # W: Tax Rate
            cell_w = ws.cell(row=row, column=23, value=item["tax_rate"])
            cell_w.number_format = RATE_FMT

            # Copy number formats from template row if available
            if has_template:
                for col in range(2, 24):
                    template_fmt = ws.cell(row=9, column=col).number_format
                    if template_fmt and template_fmt != "General":
                        ws.cell(row=row, column=col).number_format = template_fmt

            rows_added += 1

    # Update SUM formulas in row 7
    new_last_row = next_row + rows_added - 1
    sum_columns = [14, 16, 17, 18, 19, 20, 21, 22]  # N, P, Q, R, S, T, U, V
    for col in sum_columns:
        col_letter = get_column_letter(col)
        ws.cell(row=7, column=col, value=f"=SUM({col_letter}9:{col_letter}{new_last_row})")

    try:
        wb.save(xlsx_path)
    except PermissionError:
        print(f"ERROR: Cannot save {xlsx_path} — close it in Excel first.")
        return 0

    return rows_added


def main():
    parser = argparse.ArgumentParser(description="Extract PDF invoices to GSTR-1 XLSX")
    parser.add_argument("pdf_folder", type=Path, help="Folder containing invoice PDFs")
    parser.add_argument(
        "--xlsx",
        type=Path,
        default=Path("GSTR 1_Ahd Workings.xlsx"),
        help="Path to GSTR-1 workings XLSX",
    )
    parser.add_argument("--dry-run", action="store_true", help="Extract and print, don't write")
    args = parser.parse_args()

    pdfs = sorted(args.pdf_folder.glob("*.pdf"))
    if not pdfs:
        print(f"No PDFs found in {args.pdf_folder}")
        return

    print(f"Found {len(pdfs)} PDF(s)")

    invoices = []
    for pdf_path in pdfs:
        print(f"  Extracting: {pdf_path.name}")
        try:
            data = extract_invoice_data(pdf_path)
            invoices.append(data)
            print(
                f"    Invoice {data['invoice_number']} | "
                f"{data['invoice_date'].strftime('%d-%m-%Y') if data['invoice_date'] else 'N/A'} | "
                f"{data['buyer_name']} | {len(data['line_items'])} items"
            )
        except Exception as e:
            print(f"    ERROR: {e}")
            continue

    if args.dry_run:
        print("\n--- DRY RUN ---")
        for inv in invoices:
            print(f"\nInvoice: {inv['invoice_number']} ({inv['doc_type']})")
            print(f"  Date: {inv['invoice_date']}")
            print(f"  Buyer: {inv['buyer_name']} ({inv['buyer_gstin']})")
            print(f"  Place of Supply: {inv['place_of_supply']}")
            print(f"  B2B: {inv['is_b2b']}")
            for i, item in enumerate(inv["line_items"], 1):
                print(
                    f"  {i}. {item['description']} | HSN:{item['hsn_code']} | "
                    f"Qty:{item['quantity']} {item['uom']} | "
                    f"Taxable:{item['taxable_amount']} | "
                    f"IGST:{item['igst']} CGST:{item['cgst']} SGST:{item['sgst']} | "
                    f"Rate:{item['tax_rate']}"
                )
        return

    rows = append_to_sales_sheet(args.xlsx, invoices)
    print(f"\nDone: {len(invoices)} invoice(s), {rows} row(s) added to {args.xlsx}")


if __name__ == "__main__":
    main()
