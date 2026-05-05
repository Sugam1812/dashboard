import sqlite3
import os
from datetime import datetime

DB_PATH = os.path.join(os.path.dirname(__file__), "ms_enterprises.db")


def get_connection():
    conn = sqlite3.connect(DB_PATH)
    conn.execute("PRAGMA journal_mode=WAL")
    conn.execute("PRAGMA foreign_keys=ON")
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    conn = get_connection()
    c = conn.cursor()

    c.executescript("""
    CREATE TABLE IF NOT EXISTS clients (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT NOT NULL,
        name_standardized TEXT,
        address TEXT,
        city TEXT,
        state TEXT,
        state_standardized TEXT,
        gstin TEXT,
        phone TEXT,
        email TEXT,
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        UNIQUE(name, city)
    );

    CREATE TABLE IF NOT EXISTS materials (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT NOT NULL,
        name_standardized TEXT,
        category TEXT,
        refractory_type TEXT,
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        UNIQUE(name_standardized)
    );

    CREATE TABLE IF NOT EXISTS orders (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        po_number TEXT,
        order_number TEXT,
        document_date DATE,
        month INTEGER,
        year INTEGER,
        financial_year TEXT,
        client_id INTEGER REFERENCES clients(id),
        consignee_name TEXT,
        consignee_address TEXT,
        consignee_city TEXT,
        consignee_state TEXT,
        consignee_gstin TEXT,
        supplier_name TEXT,
        supplier_address TEXT,
        supplier_gstin TEXT,
        freight_terms TEXT,
        payment_terms TEXT,
        delivery_terms TEXT,
        business_type TEXT,
        subtotal REAL DEFAULT 0,
        gst_amount REAL DEFAULT 0,
        total_amount REAL DEFAULT 0,
        source_file TEXT,
        source_folder TEXT,
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        UNIQUE(po_number, source_file)
    );

    CREATE TABLE IF NOT EXISTS order_items (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        order_id INTEGER REFERENCES orders(id) ON DELETE CASCADE,
        material_id INTEGER REFERENCES materials(id),
        sr_no INTEGER,
        description TEXT,
        quantity REAL,
        unit TEXT,
        rate REAL,
        amount REAL,
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
    );

    CREATE TABLE IF NOT EXISTS processing_log (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        file_path TEXT NOT NULL UNIQUE,
        file_hash TEXT,
        file_size INTEGER,
        status TEXT DEFAULT 'pending',
        pages INTEGER,
        ocr_confidence REAL,
        extraction_method TEXT,
        error_message TEXT,
        processed_at TIMESTAMP,
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
    );

    CREATE INDEX IF NOT EXISTS idx_orders_fy ON orders(financial_year);
    CREATE INDEX IF NOT EXISTS idx_orders_date ON orders(document_date);
    CREATE INDEX IF NOT EXISTS idx_orders_client ON orders(client_id);
    CREATE INDEX IF NOT EXISTS idx_orders_state ON orders(consignee_state);
    CREATE INDEX IF NOT EXISTS idx_order_items_order ON order_items(order_id);
    CREATE INDEX IF NOT EXISTS idx_order_items_material ON order_items(material_id);
    CREATE INDEX IF NOT EXISTS idx_clients_state ON clients(state_standardized);
    CREATE INDEX IF NOT EXISTS idx_processing_log_status ON processing_log(status);
    """)

    conn.commit()
    conn.close()


def get_or_create_client(conn, name, city=None, state=None, address=None, gstin=None, phone=None, email=None):
    c = conn.cursor()
    c.execute("SELECT id FROM clients WHERE name=? AND (city=? OR city IS NULL)", (name, city))
    row = c.fetchone()
    if row:
        return row["id"]
    c.execute(
        "INSERT OR IGNORE INTO clients (name, city, state, address, gstin, phone, email) VALUES (?,?,?,?,?,?,?)",
        (name, city, state, address, gstin, phone, email)
    )
    conn.commit()
    return c.lastrowid or c.execute("SELECT id FROM clients WHERE name=? AND (city=? OR city IS NULL)", (name, city)).fetchone()["id"]


def get_or_create_material(conn, name, name_std=None, category=None, refr_type=None):
    c = conn.cursor()
    std = name_std or name
    c.execute("SELECT id FROM materials WHERE name_standardized=?", (std,))
    row = c.fetchone()
    if row:
        return row["id"]
    c.execute(
        "INSERT OR IGNORE INTO materials (name, name_standardized, category, refractory_type) VALUES (?,?,?,?)",
        (name, std, category, refr_type)
    )
    conn.commit()
    return c.lastrowid or c.execute("SELECT id FROM materials WHERE name_standardized=?", (std,)).fetchone()["id"]


if __name__ == "__main__":
    init_db()
    print(f"Database initialized at {DB_PATH}")
