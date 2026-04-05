#!/usr/bin/env python3
"""GSTReady — Flask web app for PDF invoice to GSTR-1 XLSX conversion."""

import io
import os
import tempfile
from datetime import datetime
from pathlib import Path

from flask import Flask, jsonify, render_template, request, send_file

from pdf_to_gstr import (
    create_sales_workbook,
    extract_invoice_data,
    append_to_sales_sheet,
)

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024  # 50MB max total upload


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/extract", methods=["POST"])
def extract():
    """Extract data from uploaded PDFs and return JSON preview."""
    if "pdfs" not in request.files:
        return jsonify({"error": "No files uploaded"}), 400

    files = request.files.getlist("pdfs")
    if not files or files[0].filename == "":
        return jsonify({"error": "No files selected"}), 400

    invoices = []
    errors = []

    for f in files:
        if not f.filename.lower().endswith(".pdf"):
            errors.append(f"{f.filename}: not a PDF file")
            continue

        # Save to temp file for pdfplumber
        with tempfile.NamedTemporaryFile(suffix=".pdf", delete=False) as tmp:
            f.save(tmp.name)
            tmp_path = tmp.name

        try:
            data = extract_invoice_data(Path(tmp_path))
            # Convert datetime for JSON
            inv = {
                "filename": f.filename,
                "invoice_number": data["invoice_number"],
                "invoice_date": data["invoice_date"].strftime("%d-%m-%Y") if data["invoice_date"] else "",
                "doc_type": data["doc_type"],
                "buyer_name": data["buyer_name"],
                "buyer_gstin": data["buyer_gstin"],
                "place_of_supply": data["place_of_supply"],
                "is_b2b": data["is_b2b"],
                "line_items": data["line_items"],
            }
            invoices.append(inv)
        except Exception as e:
            errors.append(f"{f.filename}: {str(e)}")
        finally:
            os.unlink(tmp_path)

    return jsonify({"invoices": invoices, "errors": errors})


@app.route("/download", methods=["POST"])
def download():
    """Generate XLSX from extracted invoice data and return for download."""
    data = request.get_json()
    if not data or "invoices" not in data:
        return jsonify({"error": "No invoice data"}), 400

    # Convert JSON back to the format append_to_sales_sheet expects
    invoices = []
    for inv in data["invoices"]:
        invoice_date = None
        if inv.get("invoice_date"):
            invoice_date = datetime.strptime(inv["invoice_date"], "%d-%m-%Y")

        invoices.append({
            "invoice_number": inv["invoice_number"],
            "invoice_date": invoice_date,
            "doc_type": inv["doc_type"],
            "buyer_name": inv["buyer_name"],
            "buyer_gstin": inv["buyer_gstin"],
            "place_of_supply": inv["place_of_supply"],
            "is_b2b": inv["is_b2b"],
            "line_items": inv["line_items"],
        })

    # Generate XLSX in memory
    with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp:
        tmp_path = Path(tmp.name)

    try:
        create_sales_workbook(tmp_path)
        rows = append_to_sales_sheet(tmp_path, invoices)

        return send_file(
            tmp_path,
            as_attachment=True,
            download_name=f"GSTR1_Sales_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    finally:
        # Clean up after send
        if tmp_path.exists():
            os.unlink(tmp_path)


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=os.environ.get("FLASK_DEBUG", "0") == "1")
