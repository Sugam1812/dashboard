import os
import sys
import glob
import traceback
from datetime import datetime

from database import get_connection, init_db, get_or_create_client, get_or_create_material
from extractor import extract_text_from_pdf, extract_po_data, file_hash
from standardizer import standardize_material, standardize_client, standardize_unit, standardize_state


def scan_folder(root_path):
    pdf_files = []
    for pattern in ["**/*.pdf", "**/*.PDF"]:
        pdf_files.extend(glob.glob(os.path.join(root_path, pattern), recursive=True))
    return sorted(set(pdf_files))


def is_already_processed(conn, filepath, current_hash):
    c = conn.cursor()
    c.execute("SELECT file_hash, status FROM processing_log WHERE file_path=?", (filepath,))
    row = c.fetchone()
    if row and row["file_hash"] == current_hash and row["status"] == "success":
        return True
    return False


def log_processing(conn, filepath, fhash, status, pages=0, confidence=0, method="", error=""):
    c = conn.cursor()
    c.execute("""
        INSERT INTO processing_log (file_path, file_hash, file_size, status, pages, ocr_confidence, extraction_method, error_message, processed_at, updated_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        ON CONFLICT(file_path) DO UPDATE SET
            file_hash=excluded.file_hash,
            file_size=excluded.file_size,
            status=excluded.status,
            pages=excluded.pages,
            ocr_confidence=excluded.ocr_confidence,
            extraction_method=excluded.extraction_method,
            error_message=excluded.error_message,
            processed_at=excluded.processed_at,
            updated_at=excluded.updated_at
    """, (filepath, fhash, os.path.getsize(filepath), status, pages, confidence, method, error, datetime.now(), datetime.now()))
    conn.commit()


def save_order(conn, data):
    c = conn.cursor()

    c.execute("SELECT id FROM orders WHERE source_file=?", (data["source_file"],))
    existing = c.fetchone()
    if existing:
        c.execute("DELETE FROM order_items WHERE order_id=?", (existing["id"],))
        c.execute("DELETE FROM orders WHERE id=?", (existing["id"],))

    client_name = data.get("supplier_name") or "Unknown"
    client_std = standardize_client(client_name)
    consignee_state_std = standardize_state(data.get("consignee_state"))

    client_id = get_or_create_client(
        conn,
        name=client_std,
        city=data.get("consignee_city"),
        state=consignee_state_std,
        address=data.get("supplier_address"),
        gstin=data.get("supplier_gstin"),
    )

    c.execute("""
        INSERT INTO orders (
            po_number, order_number, document_date, month, year, financial_year,
            client_id, consignee_name, consignee_address, consignee_city, consignee_state, consignee_gstin,
            supplier_name, supplier_address, supplier_gstin,
            freight_terms, payment_terms, delivery_terms, business_type,
            subtotal, gst_amount, total_amount,
            source_file, source_folder
        ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
    """, (
        data["po_number"], data["order_number"], data["document_date"],
        data["month"], data["year"], data["financial_year"],
        client_id, data["consignee_name"], data["consignee_address"],
        data.get("consignee_city"), consignee_state_std, data["consignee_gstin"],
        client_std, data["supplier_address"], data["supplier_gstin"],
        data["freight_terms"], data["payment_terms"], data["delivery_terms"],
        data["business_type"],
        data["subtotal"], data["gst_amount"], data["total_amount"],
        data["source_file"], data["source_folder"],
    ))
    order_id = c.lastrowid

    for item in data.get("items", []):
        mat_name = item.get("description", "Unknown")
        mat_std, mat_cat, mat_type = standardize_material(mat_name)
        unit_std = standardize_unit(item.get("unit", ""))

        material_id = get_or_create_material(conn, mat_name, mat_std, mat_cat, mat_type)

        c.execute("""
            INSERT INTO order_items (order_id, material_id, sr_no, description, quantity, unit, rate, amount)
            VALUES (?,?,?,?,?,?,?,?)
        """, (
            order_id, material_id, item.get("sr_no"),
            mat_std, item.get("quantity", 0), unit_std,
            item.get("rate", 0), item.get("amount", 0),
        ))

    conn.commit()
    return order_id


def process_all(root_path, force=False):
    init_db()
    conn = get_connection()

    pdf_files = scan_folder(root_path)
    total = len(pdf_files)
    processed = 0
    skipped = 0
    errors = 0
    results = []

    print(f"\nFound {total} PDF files in {root_path}")
    print("=" * 60)

    # Skip godown/internal test files
    SKIP_KEYWORDS = ["godown", "gowdown"]

    for i, filepath in enumerate(pdf_files):
        fname = os.path.basename(filepath)
        fhash = file_hash(filepath)

        # Skip internal godown orders (test purchases)
        if any(kw in fname.lower() for kw in SKIP_KEYWORDS):
            skipped += 1
            results.append({"file": fname, "status": "skipped_godown"})
            continue

        if not force and is_already_processed(conn, filepath, fhash):
            skipped += 1
            results.append({"file": fname, "status": "skipped"})
            continue

        try:
            text, pages = extract_text_from_pdf(filepath)
            if not text or len(text.strip()) < 20:
                log_processing(conn, filepath, fhash, "empty", pages, 0, "pdfplumber", "No text extracted")
                results.append({"file": fname, "status": "empty"})
                errors += 1
                continue

            confidence = min(100, len(text) / 5)

            data = extract_po_data(text, filepath)
            order_id = save_order(conn, data)

            log_processing(conn, filepath, fhash, "success", pages, confidence, "pdfplumber")
            processed += 1

            items_count = len(data.get("items", []))
            total_amt = data.get("total_amount", 0)
            print(f"  [{i+1}/{total}] OK: {fname} | PO: {data['po_number']} | Items: {items_count} | Total: {total_amt:,.0f}")
            results.append({"file": fname, "status": "success", "po": data["po_number"], "items": items_count, "total": total_amt})

        except Exception as e:
            log_processing(conn, filepath, fhash, "error", 0, 0, "pdfplumber", str(e))
            print(f"  [{i+1}/{total}] ERROR: {fname} | {str(e)[:80]}")
            results.append({"file": fname, "status": "error", "error": str(e)[:100]})
            errors += 1

    conn.close()

    print("=" * 60)
    print(f"Processing complete: {processed} processed, {skipped} skipped, {errors} errors out of {total} files")
    return {"total": total, "processed": processed, "skipped": skipped, "errors": errors, "results": results}


if __name__ == "__main__":
    root = sys.argv[1] if len(sys.argv) > 1 else os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    force = "--force" in sys.argv
    process_all(root, force=force)
