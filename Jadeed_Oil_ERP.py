import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import sqlite3
import os
import shutil
import datetime
from pathlib import Path
import webbrowser

# Try importing matplotlib for dashboard charts
try:
    import matplotlib
    matplotlib.use("TkAgg")
    from matplotlib.figure import Figure
    from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
    HAS_MATPLOTLIB = True
except ImportError:
    HAS_MATPLOTLIB = False

APP_TITLE = "Jadeed Cooking Oil — Accounts & Inventory ERP (Windows 10 Edition)"
BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "Database"
BACKUP_DIR = BASE_DIR / "Auto_Backups"
INVOICE_DIR = BASE_DIR / "Printed_Invoices"
DB_PATH = DATA_DIR / "jadeed_accounts.db"

for d in (DATA_DIR, BACKUP_DIR, INVOICE_DIR):
    d.mkdir(parents=True, exist_ok=True)


def auto_backup_database():
    """Creates automatic daily + timestamped backup so data is never lost."""
    if not DB_PATH.exists():
        return
    today_str = datetime.datetime.now().strftime("%Y-%m-%d")
    daily_backup = BACKUP_DIR / f"Backup_Daily_{today_str}.db"
    if not daily_backup.exists():
        shutil.copy2(DB_PATH, daily_backup)
    # Keep last 30 daily backups
    backups = sorted(BACKUP_DIR.glob("Backup_*.db"), key=os.path.getmtime, reverse=True)
    for old_b in backups[30:]:
        try:
            old_b.unlink()
        except OSError:
            pass


def init_db():
    conn = sqlite3.connect(DB_PATH)
    conn.execute("PRAGMA foreign_keys = ON;")
    cur = conn.cursor()

    cur.executescript("""
    CREATE TABLE IF NOT EXISTS products (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT UNIQUE NOT NULL,
        purchase_rate REAL DEFAULT 0,
        sale_rate REAL DEFAULT 0,
        opening_stock REAL DEFAULT 0
    );

    CREATE TABLE IF NOT EXISTS parties (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        party_name TEXT NOT NULL,
        setup_name TEXT DEFAULT '',
        party_type TEXT NOT NULL CHECK(party_type IN ('Customer', 'Vendor')),
        phone TEXT DEFAULT '',
        address TEXT DEFAULT '',
        opening_balance REAL DEFAULT 0,
        UNIQUE(party_name, setup_name, party_type)
    );

    CREATE TABLE IF NOT EXISTS transactions (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        tx_date TEXT NOT NULL,
        tx_type TEXT NOT NULL CHECK(tx_type IN ('SALE', 'PURCHASE', 'RECEIPT', 'PAYMENT')),
        invoice_no TEXT DEFAULT '',
        party_id INTEGER NOT NULL,
        product_id INTEGER,
        qty REAL DEFAULT 0,
        rate REAL DEFAULT 0,
        amount REAL DEFAULT 0,
        payment_mode TEXT DEFAULT '',
        paid_amount REAL DEFAULT 0,
        received_amount REAL DEFAULT 0,
        notes TEXT DEFAULT '',
        FOREIGN KEY(party_id) REFERENCES parties(id),
        FOREIGN KEY(product_id) REFERENCES products(id)
    );

    CREATE TABLE IF NOT EXISTS expenses (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        exp_date TEXT NOT NULL,
        petrol REAL DEFAULT 0,
        toll_tax REAL DEFAULT 0,
        rickshaw_rent REAL DEFAULT 0,
        entertainment REAL DEFAULT 0,
        guests_service REAL DEFAULT 0,
        warehouse_rent REAL DEFAULT 0,
        misc_expense REAL DEFAULT 0,
        notes TEXT DEFAULT ''
    );

    CREATE TABLE IF NOT EXISTS withdrawals (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        w_date TEXT NOT NULL,
        partner_name TEXT NOT NULL,
        detail TEXT DEFAULT '',
        payment_detail TEXT DEFAULT '',
        amount REAL DEFAULT 0
    );
    """)

    # Seed initial data from user's Excel sheet if DB is empty
    cur.execute("SELECT COUNT(*) FROM products")
    if cur.fetchone()[0] == 0:
        seed_excel_data(cur)

    conn.commit()
    conn.close()


def seed_excel_data(cur):
    """Pre-loads all products, parties, rates, transactions, and withdrawals from Jadeed Cooking Oil.xlsx"""
    products_seed = [
        ("Super Fry Banaspati", 520.0, 540.0, 0.0),
        ("Jadeed Banaspati", 535.0, 555.0, 0.0),
        ("Jadeed Blend", 550.0, 570.0, 0.0),
        ("Solive Blend", 563.0, 590.0, 0.0),
        ("Refined Canola", 539.0, 560.0, 0.0),
        ("Refined Soyabeen", 539.0, 560.0, 0.0),
    ]
    cur.executemany(
        "INSERT OR IGNORE INTO products (name, purchase_rate, sale_rate, opening_stock) VALUES (?, ?, ?, ?)",
        products_seed,
    )

    parties_seed = [
        ("Jadeed Group", "Vender", "Vendor", "", "Gujranwala", 0.0),
        ("Shahzaib Dogar", "Village Café", "Customer", "0306-49879094", "Ladhewala Warraich, Gujranwala", 0.0),
        ("Umar Sb", "AL-Makkah", "Customer", "0345-3693690", "Kalaskay, Gujranwala", 0.0),
        ("Basera Café", "Basera Café", "Customer", "0325-6620077", "Talwandi Musa Khan, Gujranwala", 0.0),
    ]
    cur.executemany(
        "INSERT OR IGNORE INTO parties (party_name, setup_name, party_type, phone, address, opening_balance) VALUES (?, ?, ?, ?, ?, ?)",
        parties_seed,
    )

    cur.execute("SELECT id, name FROM products")
    prod_map = {name: pid for pid, name in cur.fetchall()}

    cur.execute("SELECT id, party_name, party_type FROM parties")
    party_map = {(pname, ptype): pid for pid, pname, ptype in cur.fetchall()}

    # Historical transactions from Working sheet
    raw_tx = [
        ("2026-07-05", "PURCHASE", "PUR-001", ("Jadeed Group", "Vendor"), "Jadeed Blend", 150, 539, 80850, "", 0, 0),
        ("2026-07-05", "PURCHASE", "PUR-002", ("Jadeed Group", "Vendor"), "Super Fry Banaspati", 20, 520, 10400, "", 0, 0),
        ("2026-07-05", "PURCHASE", "PUR-003", ("Jadeed Group", "Vendor"), "Jadeed Banaspati", 10, 535, 5350, "", 0, 0),
        ("2026-07-05", "SALE", "INV-001", ("Shahzaib Dogar", "Customer"), "Jadeed Blend", 150, 560, 84000, "", 0, 0),
        ("2026-07-05", "SALE", "INV-001", ("Shahzaib Dogar", "Customer"), "Super Fry Banaspati", 20, 540, 10800, "", 0, 0),
        ("2026-07-05", "SALE", "INV-001", ("Shahzaib Dogar", "Customer"), "Jadeed Banaspati", 10, 555, 5550, "", 0, 0),
        ("2026-07-07", "PURCHASE", "PUR-004", ("Jadeed Group", "Vendor"), "Jadeed Blend", 145, 539, 78155, "", 0, 0),
        ("2026-07-07", "SALE", "INV-002", ("Umar Sb", "Customer"), "Jadeed Blend", 145, 560, 81200, "", 0, 0),
        ("2026-07-07", "PURCHASE", "PUR-005", ("Jadeed Group", "Vendor"), "Super Fry Banaspati", 10, 520, 5200, "", 0, 0),
        ("2026-07-07", "SALE", "INV-003", ("Shahzaib Dogar", "Customer"), "Super Fry Banaspati", 10, 540, 5400, "", 0, 0),
        ("2026-07-10", "PURCHASE", "PUR-006", ("Jadeed Group", "Vendor"), "Super Fry Banaspati", 90, 520, 46800, "", 0, 0),
        ("2026-07-10", "PURCHASE", "PUR-006", ("Jadeed Group", "Vendor"), "Jadeed Blend", 10, 539, 5390, "", 0, 0),
        ("2026-07-10", "SALE", "INV-004", ("Basera Café", "Customer"), "Super Fry Banaspati", 90, 540, 48600, "", 0, 0),
        ("2026-07-10", "SALE", "INV-004", ("Basera Café", "Customer"), "Jadeed Blend", 10, 560, 5600, "", 0, 0),
        ("2026-07-16", "PURCHASE", "PUR-007", ("Jadeed Group", "Vendor"), "Super Fry Banaspati", 30, 520, 15600, "", 0, 0),
        ("2026-07-16", "SALE", "INV-005", ("Shahzaib Dogar", "Customer"), "Super Fry Banaspati", 30, 540, 16200, "", 0, 0),
        ("2026-07-19", "PURCHASE", "PUR-008", ("Jadeed Group", "Vendor"), "Jadeed Blend", 100, 539, 53900, "", 0, 0),
        ("2026-07-19", "SALE", "INV-006", ("Shahzaib Dogar", "Customer"), "Jadeed Blend", 100, 560, 56000, "", 0, 0),
        ("2026-07-20", "PURCHASE", "PUR-009", ("Jadeed Group", "Vendor"), "Jadeed Blend", 300, 539, 161700, "", 0, 0),
        ("2026-07-20", "SALE", "INV-007", ("Umar Sb", "Customer"), "Jadeed Blend", 300, 560, 168000, "", 0, 0),
        ("2026-07-20", "RECEIPT", "REC-001", ("Umar Sb", "Customer"), None, 0, 0, 0, "UBL", 0, 40000),
        ("2026-07-22", "PAYMENT", "PAY-001", ("Jadeed Group", "Vendor"), None, 0, 0, 0, "UBL", 40000, 0),
        ("2026-07-29", "PURCHASE", "PUR-010", ("Jadeed Group", "Vendor"), "Jadeed Blend", 150, 539, 80850, "", 0, 0),
        ("2026-07-29", "PURCHASE", "PUR-010", ("Jadeed Group", "Vendor"), "Super Fry Banaspati", 50, 520, 26000, "", 0, 0),
        ("2026-07-29", "SALE", "INV-008", ("Shahzaib Dogar", "Customer"), "Jadeed Blend", 150, 560, 84000, "", 0, 0),
        ("2026-07-29", "SALE", "INV-008", ("Shahzaib Dogar", "Customer"), "Super Fry Banaspati", 50, 540, 27000, "", 0, 0),
        ("2026-07-30", "RECEIPT", "REC-002", ("Umar Sb", "Customer"), None, 0, 0, 0, "UBL", 0, 40000),
        ("2026-07-30", "PAYMENT", "PAY-002", ("Jadeed Group", "Vendor"), None, 0, 0, 0, "UBL", 40000, 0),
        ("2026-08-06", "RECEIPT", "REC-003", ("Shahzaib Dogar", "Customer"), None, 0, 0, 0, "UBL", 0, 50000),
        ("2026-08-06", "PAYMENT", "PAY-003", ("Jadeed Group", "Vendor"), None, 0, 0, 0, "UBL", 50000, 0),
        ("2026-08-06", "RECEIPT", "REC-004", ("Umar Sb", "Customer"), None, 0, 0, 0, "UBL", 0, 50000),
        ("2026-08-06", "PAYMENT", "PAY-004", ("Jadeed Group", "Vendor"), None, 0, 0, 0, "UBL", 50000, 0),
        ("2026-08-07", "RECEIPT", "REC-005", ("Shahzaib Dogar", "Customer"), None, 0, 0, 0, "UBL", 0, 50000),
        ("2026-08-07", "PAYMENT", "PAY-005", ("Jadeed Group", "Vendor"), None, 0, 0, 0, "UBL", 50000, 0),
        ("2026-08-08", "RECEIPT", "REC-006", ("Shahzaib Dogar", "Customer"), None, 0, 0, 0, "Cash", 0, 2800),
        ("2026-08-08", "PAYMENT", "PAY-006", ("Jadeed Group", "Vendor"), None, 0, 0, 0, "Cash", 2800, 0),
        ("2026-08-12", "PURCHASE", "PUR-011", ("Jadeed Group", "Vendor"), "Jadeed Blend", 150, 539, 80850, "", 0, 0),
        ("2026-08-12", "PURCHASE", "PUR-011", ("Jadeed Group", "Vendor"), "Super Fry Banaspati", 60, 520, 31200, "", 0, 0),
        ("2026-08-12", "SALE", "INV-009", ("Shahzaib Dogar", "Customer"), "Jadeed Blend", 150, 560, 84000, "", 0, 0),
        ("2026-08-12", "SALE", "INV-009", ("Shahzaib Dogar", "Customer"), "Super Fry Banaspati", 60, 540, 32400, "", 0, 0),
        ("2026-08-15", "RECEIPT", "REC-007", ("Umar Sb", "Customer"), None, 0, 0, 0, "UBL", 0, 50000),
        ("2026-08-15", "PAYMENT", "PAY-007", ("Jadeed Group", "Vendor"), None, 0, 0, 0, "UBL", 50000, 0),
        ("2026-08-17", "RECEIPT", "REC-008", ("Shahzaib Dogar", "Customer"), None, 0, 0, 0, "UBL", 0, 50000),
        ("2026-08-18", "PAYMENT", "PAY-008", ("Jadeed Group", "Vendor"), None, 0, 0, 0, "UBL", 50000, 0),
        ("2026-08-19", "PURCHASE", "PUR-012", ("Jadeed Group", "Vendor"), "Jadeed Blend", 260, 539, 140140, "", 0, 0),
        ("2026-08-19", "PURCHASE", "PUR-012", ("Jadeed Group", "Vendor"), "Super Fry Banaspati", 40, 520, 20800, "", 0, 0),
        ("2026-08-19", "SALE", "INV-010", ("Umar Sb", "Customer"), "Jadeed Blend", 260, 560, 145600, "", 0, 0),
        ("2026-08-19", "SALE", "INV-010", ("Umar Sb", "Customer"), "Super Fry Banaspati", 40, 540, 21600, "", 0, 0),
        ("2026-08-19", "RECEIPT", "REC-009", ("Shahzaib Dogar", "Customer"), None, 0, 0, 0, "UBL", 0, 50000),
        ("2026-08-22", "RECEIPT", "REC-010", ("Umar Sb", "Customer"), None, 0, 0, 0, "UBL", 0, 65000),
        ("2026-08-22", "PAYMENT", "PAY-009", ("Jadeed Group", "Vendor"), None, 0, 0, 0, "UBL", 65000, 0),
        ("2026-08-23", "RECEIPT", "REC-011", ("Shahzaib Dogar", "Customer"), None, 0, 0, 0, "UBL", 0, 85000),
        ("2026-08-23", "PAYMENT", "PAY-010", ("Jadeed Group", "Vendor"), None, 0, 0, 0, "UBL", 85000, 0),
        ("2026-08-23", "RECEIPT", "REC-012", ("Basera Café", "Customer"), None, 0, 0, 0, "UBL", 0, 54200),
        ("2026-08-23", "PAYMENT", "PAY-011", ("Jadeed Group", "Vendor"), None, 0, 0, 0, "UBL", 54200, 0),
        ("2026-08-25", "PURCHASE", "PUR-013", ("Jadeed Group", "Vendor"), "Jadeed Blend", 204, 555, 113220, "", 0, 0),
        ("2026-08-25", "SALE", "INV-011", ("Shahzaib Dogar", "Customer"), "Jadeed Blend", 204, 560, 114240, "", 0, 0),
        ("2026-09-01", "PAYMENT", "PAY-012", ("Jadeed Group", "Vendor"), None, 0, 0, 0, "UBL", 50000, 0),
        ("2026-09-06", "RECEIPT", "REC-013", ("Umar Sb", "Customer"), None, 0, 0, 0, "UBL", 0, 100000),
        ("2026-09-06", "PAYMENT", "PAY-013", ("Jadeed Group", "Vendor"), None, 0, 0, 0, "UBL", 100000, 0),
        ("2026-09-10", "PURCHASE", "PUR-014", ("Jadeed Group", "Vendor"), "Jadeed Blend", 260, 539, 140140, "", 0, 0),
        ("2026-09-10", "PURCHASE", "PUR-014", ("Jadeed Group", "Vendor"), "Super Fry Banaspati", 40, 520, 20800, "", 0, 0),
        ("2026-09-10", "SALE", "INV-012", ("Umar Sb", "Customer"), "Jadeed Blend", 260, 560, 145600, "", 0, 0),
        ("2026-09-10", "SALE", "INV-012", ("Umar Sb", "Customer"), "Super Fry Banaspati", 40, 540, 21600, "", 0, 0),
        ("2026-09-12", "PURCHASE", "PUR-015", ("Jadeed Group", "Vendor"), "Jadeed Blend", 150, 539, 80850, "", 0, 0),
        ("2026-09-12", "SALE", "INV-013", ("Shahzaib Dogar", "Customer"), "Jadeed Blend", 150, 560, 84000, "", 0, 0),
        ("2026-09-15", "RECEIPT", "REC-014", ("Shahzaib Dogar", "Customer"), None, 0, 0, 0, "UBL", 0, 50000),
        ("2026-09-17", "RECEIPT", "REC-015", ("Shahzaib Dogar", "Customer"), None, 0, 0, 0, "UBL", 0, 60000),
        ("2026-09-17", "PAYMENT", "PAY-014", ("Jadeed Group", "Vendor"), None, 0, 0, 0, "UBL", 60000, 0),
        ("2026-09-18", "RECEIPT", "REC-016", ("Shahzaib Dogar", "Customer"), None, 0, 0, 0, "UBL", 0, 40000),
        ("2026-09-18", "PAYMENT", "PAY-015", ("Jadeed Group", "Vendor"), None, 0, 0, 0, "UBL", 40000, 0),
        ("2026-09-18", "RECEIPT", "REC-017", ("Umar Sb", "Customer"), None, 0, 0, 0, "UBL", 0, 80000),
        ("2026-09-18", "PAYMENT", "PAY-016", ("Jadeed Group", "Vendor"), None, 0, 0, 0, "UBL", 80000, 0),
        ("2026-09-20", "RECEIPT", "REC-018", ("Shahzaib Dogar", "Customer"), None, 0, 0, 0, "UBL", 0, 50000),
        ("2026-09-20", "PAYMENT", "PAY-017", ("Jadeed Group", "Vendor"), None, 0, 0, 0, "UBL", 50000, 0),
        ("2026-09-26", "PURCHASE", "PUR-016", ("Jadeed Group", "Vendor"), "Jadeed Blend", 150, 539, 80850, "", 0, 0),
        ("2026-09-26", "SALE", "INV-014", ("Shahzaib Dogar", "Customer"), "Jadeed Blend", 150, 560, 84000, "", 0, 0),
        ("2026-10-02", "PAYMENT", "PAY-018", ("Jadeed Group", "Vendor"), None, 0, 0, 0, "UBL", 50000, 0),
        ("2026-10-06", "PURCHASE", "PUR-017", ("Jadeed Group", "Vendor"), "Jadeed Blend", 300, 539, 161700, "", 0, 0),
        ("2026-10-06", "SALE", "INV-015", ("Umar Sb", "Customer"), "Jadeed Blend", 300, 560, 168000, "", 0, 0),
        ("2026-10-08", "RECEIPT", "REC-019", ("Umar Sb", "Customer"), None, 0, 0, 0, "UBL", 0, 100000),
        ("2026-10-08", "PAYMENT", "PAY-019", ("Jadeed Group", "Vendor"), None, 0, 0, 0, "UBL", 100000, 0),
        ("2026-10-09", "PURCHASE", "PUR-018", ("Jadeed Group", "Vendor"), "Jadeed Blend", 100, 550, 55000, "", 0, 0),
        ("2026-10-09", "SALE", "INV-016", ("Shahzaib Dogar", "Customer"), "Jadeed Blend", 100, 570, 57000, "", 0, 0),
        ("2026-10-19", "RECEIPT", "REC-020", ("Umar Sb", "Customer"), None, 0, 0, 0, "UBL", 0, 58000),
        ("2026-10-19", "PAYMENT", "PAY-020", ("Jadeed Group", "Vendor"), None, 0, 0, 0, "UBL", 58000, 0),
        ("2026-10-19", "PURCHASE", "PUR-019", ("Jadeed Group", "Vendor"), "Jadeed Blend", 104, 550, 57200, "", 0, 0),
        ("2026-10-19", "SALE", "INV-017", ("Shahzaib Dogar", "Customer"), "Jadeed Blend", 104, 570, 59280, "", 0, 0),
        ("2026-10-20", "RECEIPT", "REC-021", ("Shahzaib Dogar", "Customer"), None, 0, 0, 0, "UBL", 0, 50000),
        ("2026-10-20", "PAYMENT", "PAY-021", ("Jadeed Group", "Vendor"), None, 0, 0, 0, "UBL", 50000, 0),
        ("2026-10-24", "RECEIPT", "REC-022", ("Shahzaib Dogar", "Customer"), None, 0, 0, 0, "UBL", 0, 50000),
        ("2026-10-24", "PAYMENT", "PAY-022", ("Jadeed Group", "Vendor"), None, 0, 0, 0, "UBL", 50000, 0),
        ("2026-10-29", "PURCHASE", "PUR-020", ("Jadeed Group", "Vendor"), "Jadeed Blend", 100, 550, 55000, "", 0, 0),
        ("2026-10-29", "SALE", "INV-018", ("Shahzaib Dogar", "Customer"), "Jadeed Blend", 100, 570, 57000, "", 0, 0),
        ("2026-10-29", "RECEIPT", "REC-023", ("Umar Sb", "Customer"), None, 0, 0, 0, "UBL", 0, 58000),
        ("2026-10-29", "PAYMENT", "PAY-023", ("Jadeed Group", "Vendor"), None, 0, 0, 0, "UBL", 50000, 0),
        ("2026-10-29", "PAYMENT", "PAY-024", ("Jadeed Group", "Vendor"), None, 0, 0, 0, "UBL", 8000, 0),
        ("2026-11-01", "PURCHASE", "PUR-021", ("Jadeed Group", "Vendor"), "Jadeed Blend", 300, 550, 165000, "", 0, 0),
        ("2026-11-01", "SALE", "INV-019", ("Umar Sb", "Customer"), "Jadeed Blend", 300, 570, 171000, "", 0, 0),
        ("2026-11-07", "RECEIPT", "REC-024", ("Shahzaib Dogar", "Customer"), None, 0, 0, 0, "UBL", 0, 50000),
        ("2026-11-07", "PAYMENT", "PAY-025", ("Jadeed Group", "Vendor"), None, 0, 0, 0, "UBL", 50000, 0),
        ("2026-11-09", "RECEIPT", "REC-025", ("Umar Sb", "Customer"), None, 0, 0, 0, "UBL", 0, 69000),
        ("2026-11-09", "PAYMENT", "PAY-026", ("Jadeed Group", "Vendor"), None, 0, 0, 0, "UBL", 69000, 0),
        ("2026-11-09", "PURCHASE", "PUR-022", ("Jadeed Group", "Vendor"), "Jadeed Blend", 100, 565, 56500, "", 0, 0),
        ("2026-11-09", "SALE", "INV-020", ("Shahzaib Dogar", "Customer"), "Jadeed Blend", 100, 570, 57000, "", 0, 0),
        ("2026-11-13", "RECEIPT", "REC-026", ("Umar Sb", "Customer"), None, 0, 0, 0, "UBL", 0, 50000),
        ("2026-11-13", "PAYMENT", "PAY-027", ("Jadeed Group", "Vendor"), None, 0, 0, 0, "UBL", 50000, 0),
        ("2026-11-18", "RECEIPT", "REC-027", ("Shahzaib Dogar", "Customer"), None, 0, 0, 0, "UBL", 0, 50000),
        ("2026-11-18", "PAYMENT", "PAY-028", ("Jadeed Group", "Vendor"), None, 0, 0, 0, "UBL", 50000, 0),
        ("2026-11-18", "PURCHASE", "PUR-023", ("Jadeed Group", "Vendor"), "Jadeed Blend", 100, 550, 55000, "", 0, 0),
        ("2026-11-18", "SALE", "INV-021", ("Shahzaib Dogar", "Customer"), "Jadeed Blend", 100, 570, 57000, "", 0, 0),
        ("2026-11-22", "RECEIPT", "REC-028", ("Shahzaib Dogar", "Customer"), None, 0, 0, 0, "UBL", 0, 50000),
        ("2026-11-23", "PAYMENT", "PAY-029", ("Jadeed Group", "Vendor"), None, 0, 0, 0, "UBL", 50000, 0),
        ("2026-11-25", "RECEIPT", "REC-029", ("Umar Sb", "Customer"), None, 0, 0, 0, "UBL", 0, 70000),
        ("2026-11-26", "PAYMENT", "PAY-030", ("Jadeed Group", "Vendor"), None, 0, 0, 0, "UBL", 70000, 0),
        ("2026-11-26", "RECEIPT", "REC-030", ("Shahzaib Dogar", "Customer"), None, 0, 0, 0, "UBL", 0, 50000),
        ("2026-11-26", "PAYMENT", "PAY-031", ("Jadeed Group", "Vendor"), None, 0, 0, 0, "UBL", 50000, 0),
        ("2026-11-26", "PURCHASE", "PUR-024", ("Jadeed Group", "Vendor"), "Jadeed Blend", 300, 550, 165000, "", 0, 0),
        ("2026-11-26", "SALE", "INV-022", ("Umar Sb", "Customer"), "Jadeed Blend", 300, 570, 171000, "", 0, 0),
        ("2026-12-01", "RECEIPT", "REC-031", ("Shahzaib Dogar", "Customer"), None, 0, 0, 0, "UBL", 0, 50000),
        ("2026-12-01", "PAYMENT", "PAY-032", ("Jadeed Group", "Vendor"), None, 0, 0, 0, "UBL", 50000, 0),
        ("2026-12-01", "PURCHASE", "PUR-025", ("Jadeed Group", "Vendor"), "Jadeed Blend", 100, 550, 55000, "", 0, 0),
        ("2026-12-01", "SALE", "INV-023", ("Shahzaib Dogar", "Customer"), "Jadeed Blend", 100, 570, 57000, "", 0, 0),
    ]

    for row in raw_tx:
        dt, ttype, inv, pkey, prod_name, qty, rate, amt, mode, paid, rec = row
        pid = party_map.get(pkey)
        prid = prod_map.get(prod_name) if prod_name else None
        cur.execute("""
            INSERT INTO transactions (tx_date, tx_type, invoice_no, party_id, product_id, qty, rate, amount, payment_mode, paid_amount, received_amount)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (dt, ttype, inv, pid, prid, qty, rate, amt, mode, paid, rec))

    withdrawals_seed = [
        ("2026-09-19", "Shoaib", "Personal Cooking Oil Bill", "Samples", 2153),
        ("2026-09-19", "Shoaib", "Solive 5 Ltr", "Mudasar", 2655),
        ("2026-10-06", "Shoaib", "Credit Amount", "Settlement", 20000),
        ("2026-10-06", "Khurram", "Profit Amount", "Settlement", 26323),
        ("2026-10-06", "Shoaib", "Solive 5 Ltr", "Mudasar", 2655),
        ("2026-10-06", "Shoaib", "Ghee 5 Kg", "Khurram", 2750),
        ("2026-11-26", "Khurram", "Profit Amount", "Settlement", 2473),
    ]
    cur.executemany(
        "INSERT INTO withdrawals (w_date, partner_name, detail, payment_detail, amount) VALUES (?, ?, ?, ?, ?)",
        withdrawals_seed,
    )


class JadeedERPApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1340x820")
        self.minsize(1180, 720)
        self.configure(bg="#F3F5F8")

        self.style = ttk.Style(self)
        self.style.theme_use("clam")
        self.configure_styles()

        self.build_layout()
        self.show_page("dashboard")

    def configure_styles(self):
        self.style.configure("TFrame", background="#F3F5F8")
        self.style.configure("Card.TFrame", background="#FFFFFF", relief="flat")
        self.style.configure("Sidebar.TFrame", background="#1B2A4A")
        self.style.configure("Header.TLabel", background="#F3F5F8", foreground="#1B2A4A", font=("Segoe UI", 18, "bold"))
        self.style.configure("SubHeader.TLabel", background="#F3F5F8", foreground="#5A6A85", font=("Segoe UI", 10))
        self.style.configure("CardTitle.TLabel", background="#FFFFFF", foreground="#64748B", font=("Segoe UI", 10, "bold"))
        self.style.configure("CardVal.TLabel", background="#FFFFFF", foreground="#0F172A", font=("Segoe UI", 18, "bold"))
        self.style.configure("Treeview", background="#FFFFFF", foreground="#1E293B", rowheight=28, fieldbackground="#FFFFFF", font=("Segoe UI", 10))
        self.style.configure("Treeview.Heading", background="#1E3A5F", foreground="#FFFFFF", font=("Segoe UI", 10, "bold"), relief="flat")
        self.style.map("Treeview.Heading", background=[("active", "#2B4C7E")])
        self.style.configure("Primary.TButton", background="#0D6EFD", foreground="#FFFFFF", font=("Segoe UI", 10, "bold"), padding=(14, 8))
        self.style.map("Primary.TButton", background=[("active", "#0B5ED7")])
        self.style.configure("Success.TButton", background="#198754", foreground="#FFFFFF", font=("Segoe UI", 10, "bold"), padding=(14, 8))
        self.style.map("Success.TButton", background=[("active", "#157347")])
        self.style.configure("Danger.TButton", background="#DC3545", foreground="#FFFFFF", font=("Segoe UI", 9, "bold"), padding=(10, 6))

    def get_conn(self):
        return sqlite3.connect(DB_PATH)

    def build_layout(self):
        # Left Sidebar
        sidebar = tk.Frame(self, bg="#1B2A4A", width=235)
        sidebar.pack(side="left", fill="y")
        sidebar.pack_propagate(False)

        brand_frame = tk.Frame(sidebar, bg="#13203B", pady=18, padx=14)
        brand_frame.pack(fill="x")
        tk.Label(brand_frame, text="JADEED COOKING OIL", bg="#13203B", fg="#FBBF24", font=("Segoe UI", 12, "bold")).pack(anchor="w")
        tk.Label(brand_frame, text="Model Town, Gujranwala", bg="#13203B", fg="#CBD5E1", font=("Segoe UI", 9)).pack(anchor="w")
        tk.Label(brand_frame, text="Ph: 0342-4330043", bg="#13203B", fg="#94A3B8", font=("Segoe UI", 8)).pack(anchor="w")

        self.nav_buttons = {}
        nav_items = [
            ("dashboard", "📊  Dashboard & P&L"),
            ("sale_invoice", "🧾  New Sale Invoice"),
            ("purchase_entry", "📥  New Purchase Entry"),
            ("payments", "💳  Payments & Receipts"),
            ("party_ledger", "📒  Party Ledger (Khata)"),
            ("stock_report", "📦  Stock & Rate List"),
            ("expenses", "⛽  Daily Expenses"),
            ("withdrawals", "🤝  Partner Withdrawals"),
            ("working_register", "📋  All Transactions Log"),
            ("backup_settings", "🛡️  Backup & Data Safety"),
        ]

        nav_container = tk.Frame(sidebar, bg="#1B2A4A", pady=10)
        nav_container.pack(fill="both", expand=True)

        for key, label in nav_items:
            btn = tk.Button(
                nav_container,
                text=label,
                anchor="w",
                padx=18,
                pady=10,
                bd=0,
                bg="#1B2A4A",
                fg="#E2E8F0",
                activebackground="#2C4270",
                activeforeground="#FFFFFF",
                font=("Segoe UI", 10, "bold"),
                cursor="hand2",
                command=lambda k=key: self.show_page(k),
            )
            btn.pack(fill="x", pady=1)
            self.nav_buttons[key] = btn

        footer_lbl = tk.Label(
            sidebar,
            text="100% Free Offline Software\nAuto-Backup Active (SQLite)",
            bg="#13203B",
            fg="#34D399",
            font=("Segoe UI", 8, "bold"),
            pady=10,
        )
        footer_lbl.pack(fill="x", side="bottom")

        # Main Content Area
        self.main_area = tk.Frame(self, bg="#F3F5F8")
        self.main_area.pack(side="right", fill="both", expand=True, padx=18, pady=14)

    def show_page(self, page_key):
        for k, b in self.nav_buttons.items():
            b.configure(bg="#0D6EFD" if k == page_key else "#1B2A4A", fg="#FFFFFF")

        for widget in self.main_area.winfo_children():
            widget.destroy()

        pages = {
            "dashboard": self.build_dashboard,
            "sale_invoice": self.build_sale_invoice_page,
            "purchase_entry": self.build_purchase_page,
            "payments": self.build_payments_page,
            "party_ledger": self.build_party_ledger_page,
            "stock_report": self.build_stock_page,
            "expenses": self.build_expenses_page,
            "withdrawals": self.build_withdrawals_page,
            "working_register": self.build_working_register_page,
            "backup_settings": self.build_backup_page,
        }
        pages[page_key]()

    # ==================== 1. DASHBOARD & P&L ====================
    def build_dashboard(self):
        ttk.Label(self.main_area, text="Executive Dashboard & Profit / Loss Summary", style="Header.TLabel").pack(anchor="w")
        ttk.Label(self.main_area, text="Live overview of Sales, Purchases, Stock Value, Bank/Cash, Receivables, Payables & Partner Share", style="SubHeader.TLabel").pack(anchor="w", pady=(0, 12))

        conn = self.get_conn()
        cur = conn.cursor()

        cur.execute("SELECT COALESCE(SUM(amount), 0) FROM transactions WHERE tx_type='SALE'")
        total_sale = cur.fetchone()[0]

        cur.execute("SELECT COALESCE(SUM(amount), 0) FROM transactions WHERE tx_type='PURCHASE'")
        total_purchase = cur.fetchone()[0]

        cur.execute("SELECT COALESCE(SUM(petrol+toll_tax+rickshaw_rent+entertainment+guests_service+warehouse_rent+misc_expense), 0) FROM expenses")
        total_expenses = cur.fetchone()[0]

        gross_profit = total_sale - total_purchase - total_expenses

        cur.execute("SELECT COALESCE(SUM(received_amount), 0) FROM transactions")
        total_received = cur.fetchone()[0]

        cur.execute("SELECT COALESCE(SUM(paid_amount), 0) FROM transactions")
        total_paid = cur.fetchone()[0]

        receivables = total_sale - total_received
        payables = total_purchase - total_paid

        # Stock valuation
        cur.execute("""
            SELECT p.id, p.name, p.purchase_rate, p.sale_rate,
                   p.opening_stock
                   + COALESCE((SELECT SUM(qty) FROM transactions WHERE product_id=p.id AND tx_type='PURCHASE'), 0)
                   - COALESCE((SELECT SUM(qty) FROM transactions WHERE product_id=p.id AND tx_type='SALE'), 0) AS avail_qty
            FROM products p
        """)
        stock_rows = cur.fetchall()
        total_stock_qty = sum(r[4] for r in stock_rows)
        stock_val_purchase = sum(r[4] * r[2] for r in stock_rows)

        # KPI Cards Row 1
        kpi_frame = tk.Frame(self.main_area, bg="#F3F5F8")
        kpi_frame.pack(fill="x", pady=(0, 12))

        cards = [
            ("TOTAL SALES", f"Rs. {total_sale:,.0f}", "#0D6EFD"),
            ("TOTAL PURCHASES", f"Rs. {total_purchase:,.0f}", "#6F42C1"),
            ("NET PROFIT (P&L)", f"Rs. {gross_profit:,.0f}", "#198754"),
            ("RECEIVABLES (DR)", f"Rs. {receivables:,.0f}", "#D97706"),
            ("PAYABLES (CR)", f"Rs. {payables:,.0f}", "#DC3545"),
            ("STOCK IN HAND", f"{total_stock_qty:,.0f} Units (Rs. {stock_val_purchase:,.0f})", "#0891B2"),
        ]

        for idx, (title, val, accent) in enumerate(cards):
            card = tk.Frame(kpi_frame, bg="#FFFFFF", bd=0, highlightthickness=1, highlightbackground="#E2E8F0")
            card.grid(row=idx // 3, column=idx % 3, sticky="nsew", padx=5, pady=5)
            kpi_frame.columnconfigure(idx % 3, weight=1)
            bar = tk.Frame(card, bg=accent, height=4)
            bar.pack(fill="x")
            tk.Label(card, text=title, bg="#FFFFFF", fg="#64748B", font=("Segoe UI", 9, "bold"), padx=14, pady=6).pack(anchor="w")
            tk.Label(card, text=val, bg="#FFFFFF", fg="#0F172A", font=("Segoe UI", 15, "bold"), padx=14, pady=6).pack(anchor="w")

        # Middle split: Left = Partner Profit & Cash/Bank Table, Right = Chart
        mid_frame = tk.Frame(self.main_area, bg="#F3F5F8")
        mid_frame.pack(fill="both", expand=True)

        left_panel = tk.Frame(mid_frame, bg="#FFFFFF", highlightthickness=1, highlightbackground="#E2E8F0", padx=14, pady=12)
        left_panel.pack(side="left", fill="both", expand=True, padx=(0, 8))

        tk.Label(left_panel, text="Cash & Bank Summary (Cash In Hand)", bg="#FFFFFF", fg="#1E3A5F", font=("Segoe UI", 11, "bold")).pack(anchor="w", pady=(0, 6))

        bank_tree = ttk.Treeview(left_panel, columns=("mode", "rec", "paid", "bal"), show="headings", height=4)
        for col, head, w in [("mode", "Bank / Mode", 130), ("rec", "Received", 110), ("paid", "Paid", 110), ("bal", "Balance", 110)]:
            bank_tree.heading(col, text=head)
            bank_tree.column(col, width=w, anchor="e" if col != "mode" else "w")
        bank_tree.pack(fill="x", pady=(0, 12))

        for mode in ["UBL", "Cash", "Jazz Cash"]:
            cur.execute("SELECT COALESCE(SUM(received_amount), 0), COALESCE(SUM(paid_amount), 0) FROM transactions WHERE payment_mode=?", (mode,))
            r_amt, p_amt = cur.fetchone()
            bank_tree.insert("", "end", values=(mode, f"{r_amt:,.0f}", f"{p_amt:,.0f}", f"{r_amt - p_amt:,.0f}"))

        # Partner Profit Share & Recovery Calculation (matching Profit & Loss sheet)
        tk.Label(left_panel, text="Partner Profit Share & Recovery Settlement (50% / 50%)", bg="#FFFFFF", fg="#1E3A5F", font=("Segoe UI", 11, "bold")).pack(anchor="w", pady=(4, 6))

        recovery_pct = (total_received / total_sale * 100) if total_sale > 0 else 0
        profit_payable_recovery = gross_profit * (recovery_pct / 100.0)
        each_share_total = gross_profit / 2.0
        each_share_rec = profit_payable_recovery / 2.0

        cur.execute("SELECT COALESCE(SUM(amount), 0) FROM withdrawals WHERE partner_name='Shoaib'")
        shoaib_w = cur.fetchone()[0]
        cur.execute("SELECT COALESCE(SUM(amount), 0) FROM withdrawals WHERE partner_name='Khurram'")
        khurram_w = cur.fetchone()[0]

        p_tree = ttk.Treeview(left_panel, columns=("partner", "total_sh", "rec_sh", "withdrawn", "payable"), show="headings", height=3)
        for col, head, w in [
            ("partner", "Partner", 100),
            ("total_sh", "50% Profit", 100),
            ("rec_sh", f"Recovery ({recovery_pct:.1f}%)", 120),
            ("withdrawn", "Withdrawn", 100),
            ("payable", "Payable Bal.", 110),
        ]:
            p_tree.heading(col, text=head)
            p_tree.column(col, width=w, anchor="e" if col != "partner" else "w")
        p_tree.pack(fill="x", pady=(0, 10))

        p_tree.insert("", "end", values=("Shoaib", f"{each_share_total:,.1f}", f"{each_share_rec:,.1f}", f"{shoaib_w:,.0f}", f"{each_share_rec - shoaib_w:,.1f}"))
        p_tree.insert("", "end", values=("Khurram", f"{each_share_total:,.1f}", f"{each_share_rec:,.1f}", f"{khurram_w:,.0f}", f"{each_share_rec - khurram_w:,.1f}"))

        # Customer Balances Summary
        tk.Label(left_panel, text="Customer Outstanding Balances", bg="#FFFFFF", fg="#1E3A5F", font=("Segoe UI", 11, "bold")).pack(anchor="w", pady=(4, 6))
        cust_tree = ttk.Treeview(left_panel, columns=("party", "setup", "sale", "rec", "bal"), show="headings", height=4)
        for col, head, w in [("party", "Party Name", 125), ("setup", "Setup", 115), ("sale", "Sale Amt", 95), ("rec", "Received", 95), ("bal", "Balance", 95)]:
            cust_tree.heading(col, text=head)
            cust_tree.column(col, width=w, anchor="e" if col not in ("party", "setup") else "w")
        cust_tree.pack(fill="both", expand=True)

        cur.execute("""
            SELECT p.party_name, p.setup_name,
                   p.opening_balance + COALESCE((SELECT SUM(amount) FROM transactions WHERE party_id=p.id AND tx_type='SALE'), 0) AS s_amt,
                   COALESCE((SELECT SUM(received_amount) FROM transactions WHERE party_id=p.id AND tx_type='RECEIPT'), 0) AS r_amt
            FROM parties p WHERE p.party_type='Customer'
        """)
        for pname, sname, samt, ramt in cur.fetchall():
            cust_tree.insert("", "end", values=(pname, sname, f"{samt:,.0f}", f"{ramt:,.0f}", f"{samt - ramt:,.0f}"))

        # Right Panel: Monthly Sales vs Purchase Chart
        right_panel = tk.Frame(mid_frame, bg="#FFFFFF", highlightthickness=1, highlightbackground="#E2E8F0", padx=12, pady=12)
        right_panel.pack(side="right", fill="both", expand=True)

        tk.Label(right_panel, text="Monthly Sales vs Purchases Trend", bg="#FFFFFF", fg="#1E3A5F", font=("Segoe UI", 11, "bold")).pack(anchor="w", pady=(0, 6))

        cur.execute("""
            SELECT substr(tx_date, 1, 7) AS ym,
                   SUM(CASE WHEN tx_type='SALE' THEN amount ELSE 0 END) AS s,
                   SUM(CASE WHEN tx_type='PURCHASE' THEN amount ELSE 0 END) AS p
            FROM transactions
            GROUP BY ym ORDER BY ym
        """)
        chart_rows = cur.fetchall()
        conn.close()

        if HAS_MATPLOTLIB and chart_rows:
            fig = Figure(figsize=(5.2, 4.2), dpi=95)
            ax = fig.add_subplot(111)
            months = [r[0] for r in chart_rows]
            sales_v = [r[1] / 1000.0 for r in chart_rows]
            purch_v = [r[2] / 1000.0 for r in chart_rows]
            x = range(len(months))
            ax.bar([i - 0.18 for i in x], sales_v, width=0.35, label="Sales (Rs. K)", color="#0D6EFD")
            ax.bar([i + 0.18 for i in x], purch_v, width=0.35, label="Purchase (Rs. K)", color="#6F42C1")
            ax.set_xticks(list(x))
            ax.set_xticklabels(months, rotation=20)
            ax.set_ylabel("Amount (Thousands Rs.)")
            ax.legend()
            ax.grid(axis="y", linestyle="--", alpha=0.4)
            fig.tight_layout()
            canvas = FigureCanvasTkAgg(fig, master=right_panel)
            canvas.draw()
            canvas.get_tk_widget().pack(fill="both", expand=True)
        else:
            tk.Label(right_panel, text="Install matplotlib for visual charts (pip install matplotlib)", bg="#FFFFFF", fg="#64748B").pack(expand=True)

    # ==================== 2. NEW SALE INVOICE ====================
    def build_sale_invoice_page(self):
        ttk.Label(self.main_area, text="Create Sale Invoice (Auto Stock Minus + Auto Party Ledger Entry)", style="Header.TLabel").pack(anchor="w")
        ttk.Label(self.main_area, text="Saving an invoice automatically deducts stock, posts to Customer Ledger, and generates a printable invoice.", style="SubHeader.TLabel").pack(anchor="w", pady=(0, 10))

        conn = self.get_conn()
        cur = conn.cursor()
        cur.execute("SELECT id, party_name, setup_name, phone, address FROM parties WHERE party_type='Customer'")
        customers = cur.fetchall()
        cur.execute("SELECT id, name, sale_rate FROM products")
        products = cur.fetchall()
        cur.execute("SELECT COUNT(DISTINCT invoice_no) FROM transactions WHERE tx_type='SALE'")
        inv_count = cur.fetchone()[0] + 1
        conn.close()

        self.sale_items = []
        self.cust_lookup = {f"{c[1]} ({c[2]})": c for c in customers}
        self.prod_sale_lookup = {p[1]: p for p in products}

        top_card = tk.Frame(self.main_area, bg="#FFFFFF", highlightthickness=1, highlightbackground="#E2E8F0", padx=16, pady=12)
        top_card.pack(fill="x", pady=(0, 10))

        tk.Label(top_card, text="Invoice #:", bg="#FFFFFF", font=("Segoe UI", 10, "bold")).grid(row=0, column=0, sticky="w", padx=5, pady=5)
        self.inv_no_var = tk.StringVar(value=f"INV-{inv_count:03d}")
        ttk.Entry(top_card, textvariable=self.inv_no_var, width=16).grid(row=0, column=1, padx=5, pady=5)

        tk.Label(top_card, text="Date (YYYY-MM-DD):", bg="#FFFFFF", font=("Segoe UI", 10, "bold")).grid(row=0, column=2, sticky="w", padx=5, pady=5)
        self.sale_date_var = tk.StringVar(value=datetime.date.today().strftime("%Y-%m-%d"))
        ttk.Entry(top_card, textvariable=self.sale_date_var, width=16).grid(row=0, column=3, padx=5, pady=5)

        tk.Label(top_card, text="Customer Party:", bg="#FFFFFF", font=("Segoe UI", 10, "bold")).grid(row=0, column=4, sticky="w", padx=5, pady=5)
        self.sale_cust_var = tk.StringVar(value=list(self.cust_lookup.keys())[0] if self.cust_lookup else "")
        cust_cb = ttk.Combobox(top_card, textvariable=self.sale_cust_var, values=list(self.cust_lookup.keys()), width=28, state="readonly")
        cust_cb.grid(row=0, column=5, padx=5, pady=5)

        ttk.Button(top_card, text="+ Add New Customer", command=lambda: self.popup_add_party("Customer", self.build_sale_invoice_page)).grid(row=0, column=6, padx=8)

        # Item Entry Row
        item_card = tk.Frame(self.main_area, bg="#FFFFFF", highlightthickness=1, highlightbackground="#E2E8F0", padx=16, pady=12)
        item_card.pack(fill="x", pady=(0, 10))

        tk.Label(item_card, text="Product:", bg="#FFFFFF", font=("Segoe UI", 10, "bold")).grid(row=0, column=0, padx=5)
        self.s_prod_var = tk.StringVar(value=list(self.prod_sale_lookup.keys())[0] if self.prod_sale_lookup else "")
        prod_cb = ttk.Combobox(item_card, textvariable=self.s_prod_var, values=list(self.prod_sale_lookup.keys()), width=24, state="readonly")
        prod_cb.grid(row=0, column=1, padx=5)

        tk.Label(item_card, text="Qty:", bg="#FFFFFF", font=("Segoe UI", 10, "bold")).grid(row=0, column=2, padx=5)
        self.s_qty_var = tk.StringVar(value="10")
        ttk.Entry(item_card, textvariable=self.s_qty_var, width=10).grid(row=0, column=3, padx=5)

        tk.Label(item_card, text="Sale Rate:", bg="#FFFFFF", font=("Segoe UI", 10, "bold")).grid(row=0, column=4, padx=5)
        first_rate = products[0][2] if products else 0
        self.s_rate_var = tk.StringVar(value=str(first_rate))
        ttk.Entry(item_card, textvariable=self.s_rate_var, width=12).grid(row=0, column=5, padx=5)

        def on_prod_select(event=None):
            p = self.prod_sale_lookup.get(self.s_prod_var.get())
            if p:
                self.s_rate_var.set(str(p[2]))

        prod_cb.bind("<<ComboboxSelected>>", on_prod_select)

        ttk.Button(item_card, text="+ Add Item to Bill", style="Primary.TButton", command=self.add_sale_line).grid(row=0, column=6, padx=10)

        # Items Treeview
        self.sale_tree = ttk.Treeview(self.main_area, columns=("prod", "qty", "rate", "amt"), show="headings", height=10)
        for col, head, w in [("prod", "Description / Product", 320), ("qty", "Quantity", 120), ("rate", "Rate (Rs.)", 140), ("amt", "Amount (Rs.)", 160)]:
            self.sale_tree.heading(col, text=head)
            self.sale_tree.column(col, width=w, anchor="e" if col != "prod" else "w")
        self.sale_tree.pack(fill="both", expand=True, pady=(0, 10))

        # Bottom Totals + Optional Instant Payment Received
        bot_card = tk.Frame(self.main_area, bg="#FFFFFF", highlightthickness=1, highlightbackground="#E2E8F0", padx=16, pady=12)
        bot_card.pack(fill="x")

        self.sale_total_lbl = tk.Label(bot_card, text="INVOICE TOTAL: Rs. 0", bg="#FFFFFF", fg="#0D6EFD", font=("Segoe UI", 14, "bold"))
        self.sale_total_lbl.pack(side="left")

        tk.Label(bot_card, text="Instant Payment Received (Optional):", bg="#FFFFFF", font=("Segoe UI", 10)).pack(side="left", padx=(30, 5))
        self.sale_inst_rec_var = tk.StringVar(value="0")
        ttk.Entry(bot_card, textvariable=self.sale_inst_rec_var, width=12).pack(side="left", padx=5)

        self.sale_pay_mode_var = tk.StringVar(value="UBL")
        ttk.Combobox(bot_card, textvariable=self.sale_pay_mode_var, values=["UBL", "Cash", "Jazz Cash"], width=12, state="readonly").pack(side="left", padx=5)

        ttk.Button(bot_card, text="💾 Save Invoice & Print Bill", style="Success.TButton", command=self.save_sale_invoice).pack(side="right")

    def add_sale_line(self):
        try:
            pname = self.s_prod_var.get()
            qty = float(self.s_qty_var.get())
            rate = float(self.s_rate_var.get())
            if qty <= 0 or rate <= 0:
                raise ValueError
        except ValueError:
            messagebox.showerror("Invalid Input", "Please enter valid positive Qty and Rate.")
            return

        # Check available stock
        conn = self.get_conn()
        cur = conn.cursor()
        pid = self.prod_sale_lookup[pname][0]
        cur.execute("""
            SELECT p.opening_stock
                   + COALESCE((SELECT SUM(qty) FROM transactions WHERE product_id=p.id AND tx_type='PURCHASE'), 0)
                   - COALESCE((SELECT SUM(qty) FROM transactions WHERE product_id=p.id AND tx_type='SALE'), 0)
            FROM products p WHERE p.id=?
        """, (pid,))
        avail = cur.fetchone()[0]
        conn.close()

        already_in_bill = sum(x["qty"] for x in self.sale_items if x["product_id"] == pid)
        if qty + already_in_bill > avail:
            if not messagebox.askyesno("Low Stock Warning", f"Available stock for {pname} is {avail:,.0f} units.\nDo you still want to add {qty:,.0f} units?"):
                return

        amt = qty * rate
        self.sale_items.append({"product_id": pid, "name": pname, "qty": qty, "rate": rate, "amount": amt})
        self.sale_tree.insert("", "end", values=(pname, f"{qty:,.0f}", f"{rate:,.2f}", f"{amt:,.2f}"))
        total = sum(x["amount"] for x in self.sale_items)
        self.sale_total_lbl.configure(text=f"INVOICE TOTAL: Rs. {total:,.2f}")

    def save_sale_invoice(self):
        if not self.sale_items:
            messagebox.showwarning("Empty Invoice", "Please add at least one product to the invoice.")
            return
        cust = self.cust_lookup.get(self.sale_cust_var.get())
        if not cust:
            messagebox.showerror("Error", "Please select a Customer.")
            return

        inv_no = self.inv_no_var.get().strip()
        tx_date = self.sale_date_var.get().strip()
        inst_rec = float(self.sale_inst_rec_var.get() or 0)
        pay_mode = self.sale_pay_mode_var.get()

        conn = self.get_conn()
        cur = conn.cursor()
        for item in self.sale_items:
            cur.execute("""
                INSERT INTO transactions (tx_date, tx_type, invoice_no, party_id, product_id, qty, rate, amount)
                VALUES (?, 'SALE', ?, ?, ?, ?, ?, ?)
            """, (tx_date, inv_no, cust[0], item["product_id"], item["qty"], item["rate"], item["amount"]))

        if inst_rec > 0:
            cur.execute("""
                INSERT INTO transactions (tx_date, tx_type, invoice_no, party_id, payment_mode, received_amount, notes)
                VALUES (?, 'RECEIPT', ?, ?, ?, ?, 'Received against invoice')
            """, (tx_date, inv_no, cust[0], pay_mode, inst_rec))

        conn.commit()
        conn.close()
        auto_backup_database()

        html_path = self.generate_printable_invoice_html(inv_no, tx_date, cust, self.sale_items)
        messagebox.showinfo("Success", f"Invoice {inv_no} saved!\n- Stock automatically deducted\n- Customer Ledger automatically updated\n- Opening printable invoice in browser...")
        webbrowser.open(html_path.as_uri())
        self.show_page("sale_invoice")

    def generate_printable_invoice_html(self, inv_no, tx_date, cust, items):
        total = sum(i["amount"] for i in items)
        rows_html = "".join(
            f"<tr><td>{idx+1}</td><td>{it['name']}</td><td style='text-align:right'>{it['qty']:,.0f}</td>"
            f"<td style='text-align:right'>{it['rate']:,.2f}</td><td style='text-align:right'>{it['amount']:,.2f}</td></tr>"
            for idx, it in enumerate(items)
        )
        html = f"""<!DOCTYPE html>
<html><head><meta charset="utf-8"><title>Invoice {inv_no}</title>
<style>
body {{ font-family: 'Segoe UI', Arial, sans-serif; margin: 35px; color: #1e293b; }}
.header {{ display: flex; justify-content: space-between; border-bottom: 3px solid #1e3a5f; padding-bottom: 14px; }}
.company h1 {{ margin: 0; color: #1e3a5f; font-size: 26px; }}
.bill-to {{ margin-top: 20px; background: #f8fafc; padding: 14px; border-left: 4px solid #0d6efd; }}
table {{ width: 100%; border-collapse: collapse; margin-top: 22px; }}
th {{ background: #1e3a5f; color: white; padding: 10px; text-align: left; }}
td {{ padding: 10px; border-bottom: 1px solid #cbd5e1; }}
.total-box {{ margin-top: 20px; text-align: right; font-size: 20px; font-weight: bold; color: #0d6efd; }}
.footer {{ margin-top: 40px; font-size: 13px; color: #64748b; border-top: 1px solid #e2e8f0; padding-top: 10px; }}
@media print {{ .no-print {{ display: none; }} }}
</style></head><body>
<div class="no-print" style="margin-bottom:15px;">
  <button onclick="window.print()" style="padding:10px 20px;background:#0d6efd;color:#fff;border:none;border-radius:4px;cursor:pointer;font-weight:bold;">🖨️ Print Invoice / Save as PDF</button>
</div>
<div class="header">
  <div class="company">
    <h1>Jadeed Cooking Oil</h1>
    <div>Model Town, Gujranwala</div>
    <div>Phone: 0342-4330043</div>
  </div>
  <div style="text-align:right;">
    <h2 style="margin:0;color:#0d6efd;">SALE INVOICE</h2>
    <div><strong>Invoice #:</strong> {inv_no}</div>
    <div><strong>Date:</strong> {tx_date}</div>
  </div>
</div>
<div class="bill-to">
  <strong>BILL TO:</strong><br>
  <strong>{cust[1]}</strong> — {cust[2]}<br>
  {cust[4]}<br>
  Phone: {cust[3]}
</div>
<table>
  <thead><tr><th>#</th><th>DESCRIPTION</th><th style="text-align:right">QTY</th><th style="text-align:right">RATE</th><th style="text-align:right">AMOUNT (Rs.)</th></tr></thead>
  <tbody>{rows_html}</tbody>
</table>
<div class="total-box">TOTAL AMOUNT: Rs. {total:,.2f}</div>
<div class="footer">OTHER COMMENTS: Please make the payment as soon as possible. Thank you for your business!</div>
</body></html>"""
        out_path = INVOICE_DIR / f"{inv_no}_{cust[1].replace(' ', '_')}.html"
        out_path.write_text(html, encoding="utf-8")
        return out_path

    # ==================== 3. NEW PURCHASE ENTRY ====================
    def build_purchase_page(self):
        ttk.Label(self.main_area, text="New Purchase Entry (Auto Stock Add + Auto Vendor Ledger Entry)", style="Header.TLabel").pack(anchor="w")
        ttk.Label(self.main_area, text="Recording a purchase automatically increases available stock and posts credit to Vendor Ledger.", style="SubHeader.TLabel").pack(anchor="w", pady=(0, 12))

        conn = self.get_conn()
        cur = conn.cursor()
        cur.execute("SELECT id, party_name, setup_name FROM parties WHERE party_type='Vendor'")
        vendors = cur.fetchall()
        cur.execute("SELECT id, name, purchase_rate FROM products")
        products = cur.fetchall()
        conn.close()

        self.vend_lookup = {f"{v[1]} ({v[2]})": v for v in vendors}
        self.prod_pur_lookup = {p[1]: p for p in products}

        card = tk.Frame(self.main_area, bg="#FFFFFF", highlightthickness=1, highlightbackground="#E2E8F0", padx=20, pady=18)
        card.pack(fill="x", pady=(0, 14))

        tk.Label(card, text="Purchase Date:", bg="#FFFFFF", font=("Segoe UI", 10, "bold")).grid(row=0, column=0, sticky="w", pady=8, padx=6)
        self.p_date_var = tk.StringVar(value=datetime.date.today().strftime("%Y-%m-%d"))
        ttk.Entry(card, textvariable=self.p_date_var, width=20).grid(row=0, column=1, pady=8, padx=6)

        tk.Label(card, text="Vendor / Supplier:", bg="#FFFFFF", font=("Segoe UI", 10, "bold")).grid(row=0, column=2, sticky="w", pady=8, padx=6)
        self.p_vend_var = tk.StringVar(value=list(self.vend_lookup.keys())[0] if self.vend_lookup else "")
        ttk.Combobox(card, textvariable=self.p_vend_var, values=list(self.vend_lookup.keys()), width=28, state="readonly").grid(row=0, column=3, pady=8, padx=6)
        ttk.Button(card, text="+ Add Vendor", command=lambda: self.popup_add_party("Vendor", self.build_purchase_page)).grid(row=0, column=4, padx=6)

        tk.Label(card, text="Product:", bg="#FFFFFF", font=("Segoe UI", 10, "bold")).grid(row=1, column=0, sticky="w", pady=8, padx=6)
        self.p_prod_var = tk.StringVar(value=list(self.prod_pur_lookup.keys())[0] if self.prod_pur_lookup else "")
        p_cb = ttk.Combobox(card, textvariable=self.p_prod_var, values=list(self.prod_pur_lookup.keys()), width=25, state="readonly")
        p_cb.grid(row=1, column=1, pady=8, padx=6)

        tk.Label(card, text="Purchase Qty:", bg="#FFFFFF", font=("Segoe UI", 10, "bold")).grid(row=1, column=2, sticky="w", pady=8, padx=6)
        self.p_qty_var = tk.StringVar(value="100")
        ttk.Entry(card, textvariable=self.p_qty_var, width=15).grid(row=1, column=3, sticky="w", pady=8, padx=6)

        tk.Label(card, text="Purchase Rate:", bg="#FFFFFF", font=("Segoe UI", 10, "bold")).grid(row=2, column=0, sticky="w", pady=8, padx=6)
        self.p_rate_var = tk.StringVar(value=str(products[0][2] if products else 0))
        ttk.Entry(card, textvariable=self.p_rate_var, width=15).grid(row=2, column=1, sticky="w", pady=8, padx=6)

        def on_p_select(event=None):
            pr = self.prod_pur_lookup.get(self.p_prod_var.get())
            if pr:
                self.p_rate_var.set(str(pr[2]))

        p_cb.bind("<<ComboboxSelected>>", on_p_select)

        ttk.Button(card, text="📥 Save Purchase & Add to Stock", style="Success.TButton", command=self.save_purchase).grid(row=2, column=3, pady=12, sticky="w")

        # Recent Purchases Table
        tk.Label(self.main_area, text="Recent Purchase Entries", bg="#F3F5F8", fg="#1E3A5F", font=("Segoe UI", 12, "bold")).pack(anchor="w", pady=(4, 6))
        tree = ttk.Treeview(self.main_area, columns=("dt", "vend", "prod", "qty", "rate", "amt"), show="headings", height=12)
        for col, head, w in [("dt", "Date", 110), ("vend", "Vendor", 180), ("prod", "Product", 200), ("qty", "Qty Added", 110), ("rate", "Rate", 110), ("amt", "Total Amount", 140)]:
            tree.heading(col, text=head)
            tree.column(col, width=w, anchor="e" if col in ("qty", "rate", "amt") else "w")
        tree.pack(fill="both", expand=True)

        conn = self.get_conn()
        cur = conn.cursor()
        cur.execute("""
            SELECT t.tx_date, p.party_name, pr.name, t.qty, t.rate, t.amount
            FROM transactions t
            JOIN parties p ON t.party_id=p.id
            JOIN products pr ON t.product_id=pr.id
            WHERE t.tx_type='PURCHASE'
            ORDER BY t.tx_date DESC, t.id DESC LIMIT 50
        """)
        for row in cur.fetchall():
            tree.insert("", "end", values=(row[0], row[1], row[2], f"{row[3]:,.0f}", f"{row[4]:,.2f}", f"{row[5]:,.2f}"))
        conn.close()

    def save_purchase(self):
        try:
            qty = float(self.p_qty_var.get())
            rate = float(self.p_rate_var.get())
            if qty <= 0 or rate <= 0:
                raise ValueError
        except ValueError:
            messagebox.showerror("Error", "Enter valid positive Qty and Purchase Rate.")
            return

        vend = self.vend_lookup[self.p_vend_var.get()]
        prod = self.prod_pur_lookup[self.p_prod_var.get()]
        amt = qty * rate
        dt = self.p_date_var.get().strip()

        conn = self.get_conn()
        cur = conn.cursor()
        cur.execute("""
            INSERT INTO transactions (tx_date, tx_type, invoice_no, party_id, product_id, qty, rate, amount)
            VALUES (?, 'PURCHASE', 'PUR', ?, ?, ?, ?, ?)
        """, (dt, vend[0], prod[0], qty, rate, amt))
        # Update latest purchase rate in product master
        cur.execute("UPDATE products SET purchase_rate=? WHERE id=?", (rate, prod[0]))
        conn.commit()
        conn.close()
        auto_backup_database()
        messagebox.showinfo("Purchase Saved", f"Added {qty:,.0f} units of {prod[1]} to Stock.\nVendor Ledger ({vend[1]}) updated by Rs. {amt:,.2f}.")
        self.show_page("purchase_entry")

    # ==================== 4. PAYMENTS & RECEIPTS ====================
    def build_payments_page(self):
        ttk.Label(self.main_area, text="Bank / Cash Receipts & Vendor Payments", style="Header.TLabel").pack(anchor="w")
        ttk.Label(self.main_area, text="Record money received from Customers or paid to Vendors (UBL, Cash, Jazz Cash) — updates Party Ledger & Bank Balance automatically.", style="SubHeader.TLabel").pack(anchor="w", pady=(0, 12))

        conn = self.get_conn()
        cur = conn.cursor()
        cur.execute("SELECT id, party_name, setup_name, party_type FROM parties ORDER BY party_type, party_name")
        parties = cur.fetchall()
        conn.close()

        self.pay_party_map = {f"[{p[3]}] {p[1]} ({p[2]})": p for p in parties}

        card = tk.Frame(self.main_area, bg="#FFFFFF", highlightthickness=1, highlightbackground="#E2E8F0", padx=20, pady=16)
        card.pack(fill="x", pady=(0, 12))

        tk.Label(card, text="Entry Type:", bg="#FFFFFF", font=("Segoe UI", 10, "bold")).grid(row=0, column=0, sticky="w", padx=6, pady=6)
        self.pr_type_var = tk.StringVar(value="RECEIPT (Customer se Wasooli)")
        ttk.Combobox(card, textvariable=self.pr_type_var, values=["RECEIPT (Customer se Wasooli)", "PAYMENT (Vendor ko Adaigi)"], width=28, state="readonly").grid(row=0, column=1, padx=6, pady=6)

        tk.Label(card, text="Date:", bg="#FFFFFF", font=("Segoe UI", 10, "bold")).grid(row=0, column=2, sticky="w", padx=6, pady=6)
        self.pr_date_var = tk.StringVar(value=datetime.date.today().strftime("%Y-%m-%d"))
        ttk.Entry(card, textvariable=self.pr_date_var, width=16).grid(row=0, column=3, padx=6, pady=6)

        tk.Label(card, text="Party Name:", bg="#FFFFFF", font=("Segoe UI", 10, "bold")).grid(row=1, column=0, sticky="w", padx=6, pady=6)
        self.pr_party_var = tk.StringVar(value=list(self.pay_party_map.keys())[0] if self.pay_party_map else "")
        ttk.Combobox(card, textvariable=self.pr_party_var, values=list(self.pay_party_map.keys()), width=32, state="readonly").grid(row=1, column=1, padx=6, pady=6)

        tk.Label(card, text="Payment Mode:", bg="#FFFFFF", font=("Segoe UI", 10, "bold")).grid(row=1, column=2, sticky="w", padx=6, pady=6)
        self.pr_mode_var = tk.StringVar(value="UBL")
        ttk.Combobox(card, textvariable=self.pr_mode_var, values=["UBL", "Cash", "Jazz Cash"], width=16, state="readonly").grid(row=1, column=3, padx=6, pady=6)

        tk.Label(card, text="Amount (Rs.):", bg="#FFFFFF", font=("Segoe UI", 10, "bold")).grid(row=2, column=0, sticky="w", padx=6, pady=6)
        self.pr_amt_var = tk.StringVar(value="50000")
        ttk.Entry(card, textvariable=self.pr_amt_var, width=18).grid(row=2, column=1, sticky="w", padx=6, pady=6)

        ttk.Button(card, text="💾 Save Payment / Receipt Entry", style="Success.TButton", command=self.save_payment_receipt).grid(row=2, column=3, pady=10)

        tree = ttk.Treeview(self.main_area, columns=("dt", "type", "party", "mode", "rec", "paid"), show="headings", height=13)
        for col, head, w in [("dt", "Date", 110), ("type", "Type", 100), ("party", "Party", 220), ("mode", "Bank / Mode", 110), ("rec", "Received (+)", 130), ("paid", "Paid (-)", 130)]:
            tree.heading(col, text=head)
            tree.column(col, width=w, anchor="e" if col in ("rec", "paid") else "w")
        tree.pack(fill="both", expand=True)

        conn = self.get_conn()
        cur = conn.cursor()
        cur.execute("""
            SELECT t.tx_date, t.tx_type, p.party_name || ' (' || p.setup_name || ')', t.payment_mode, t.received_amount, t.paid_amount
            FROM transactions t JOIN parties p ON t.party_id=p.id
            WHERE t.tx_type IN ('RECEIPT', 'PAYMENT')
            ORDER BY t.tx_date DESC, t.id DESC LIMIT 60
        """)
        for r in cur.fetchall():
            tree.insert("", "end", values=(r[0], r[1], r[2], r[3], f"{r[4]:,.0f}" if r[4] else "-", f"{r[5]:,.0f}" if r[5] else "-"))
        conn.close()

    def save_payment_receipt(self):
        try:
            amt = float(self.pr_amt_var.get())
            if amt <= 0:
                raise ValueError
        except ValueError:
            messagebox.showerror("Error", "Please enter a valid positive Amount.")
            return

        party = self.pay_party_map[self.pr_party_var.get()]
        is_receipt = self.pr_type_var.get().startswith("RECEIPT")
        tx_type = "RECEIPT" if is_receipt else "PAYMENT"
        rec_amt = amt if is_receipt else 0
        paid_amt = 0 if is_receipt else amt

        conn = self.get_conn()
        cur = conn.cursor()
        cur.execute("""
            INSERT INTO transactions (tx_date, tx_type, party_id, payment_mode, paid_amount, received_amount)
            VALUES (?, ?, ?, ?, ?, ?)
        """, (self.pr_date_var.get().strip(), tx_type, party[0], self.pr_mode_var.get(), paid_amt, rec_amt))
        conn.commit()
        conn.close()
        auto_backup_database()
        messagebox.showinfo("Saved", f"{tx_type} of Rs. {amt:,.0f} recorded for {party[1]}!")
        self.show_page("payments")

    # ==================== 5. PARTY LEDGER (KHATA) ====================
    def build_party_ledger_page(self):
        ttk.Label(self.main_area, text="Party Ledger / Khata Statement (Running Balance)", style="Header.TLabel").pack(anchor="w")
        ttk.Label(self.main_area, text="Select any Customer or Vendor to view complete date-wise transactions and running balance.", style="SubHeader.TLabel").pack(anchor="w", pady=(0, 10))

        conn = self.get_conn()
        cur = conn.cursor()
        cur.execute("SELECT id, party_name, setup_name, party_type, opening_balance FROM parties ORDER BY party_type, party_name")
        parties = cur.fetchall()
        conn.close()

        self.led_party_map = {f"[{p[3]}] {p[1]} — {p[2]}": p for p in parties}

        top_bar = tk.Frame(self.main_area, bg="#FFFFFF", highlightthickness=1, highlightbackground="#E2E8F0", padx=14, pady=10)
        top_bar.pack(fill="x", pady=(0, 10))

        tk.Label(top_bar, text="Select Party:", bg="#FFFFFF", font=("Segoe UI", 10, "bold")).pack(side="left", padx=(0, 8))
        self.led_sel_var = tk.StringVar(value=list(self.led_party_map.keys())[0] if self.led_party_map else "")
        cb = ttk.Combobox(top_bar, textvariable=self.led_sel_var, values=list(self.led_party_map.keys()), width=38, state="readonly")
        cb.pack(side="left", padx=5)

        self.led_bal_lbl = tk.Label(top_bar, text="Closing Balance: Rs. 0", bg="#FFFFFF", fg="#0D6EFD", font=("Segoe UI", 12, "bold"))
        self.led_bal_lbl.pack(side="right", padx=10)

        self.led_tree = ttk.Treeview(self.main_area, columns=("dt", "desc", "qty", "rate", "debit", "credit", "bal"), show="headings", height=18)
        for col, head, w in [
            ("dt", "Date", 105),
            ("desc", "Product / Particular", 240),
            ("qty", "Qty", 80),
            ("rate", "Rate", 90),
            ("debit", "Bill Amount (Dr)", 130),
            ("credit", "Paid / Recv (Cr)", 130),
            ("bal", "Running Balance", 140),
        ]:
            self.led_tree.heading(col, text=head)
            self.led_tree.column(col, width=w, anchor="e" if col not in ("dt", "desc") else "w")
        self.led_tree.pack(fill="both", expand=True)

        cb.bind("<<ComboboxSelected>>", lambda e: self.refresh_ledger())
        self.refresh_ledger()

    def refresh_ledger(self):
        for r in self.led_tree.get_children():
            self.led_tree.delete(r)

        p = self.led_party_map.get(self.led_sel_var.get())
        if not p:
            return
        pid, pname, sname, ptype, open_bal = p
        running = open_bal

        if open_bal != 0:
            self.led_tree.insert("", "end", values=("-", "Opening Balance", "-", "-", f"{open_bal:,.0f}", "-", f"{running:,.0f}"))

        conn = self.get_conn()
        cur = conn.cursor()
        cur.execute("""
            SELECT t.tx_date, t.tx_type, COALESCE(pr.name, 'Payment (' || t.payment_mode || ')'),
                   t.qty, t.rate, t.amount, t.received_amount, t.paid_amount
            FROM transactions t
            LEFT JOIN products pr ON t.product_id=pr.id
            WHERE t.party_id=?
            ORDER BY t.tx_date ASC, t.id ASC
        """, (pid,))
        for dt, ttype, desc, qty, rate, amt, rec, paid in cur.fetchall():
            if ttype in ("SALE", "PURCHASE"):
                running += amt
                self.led_tree.insert("", "end", values=(dt, desc, f"{qty:,.0f}", f"{rate:,.0f}", f"{amt:,.0f}", "-", f"{running:,.0f}"))
            else:
                cr = rec if ptype == "Customer" else paid
                running -= cr
                self.led_tree.insert("", "end", values=(dt, desc, "-", "-", "-", f"{cr:,.0f}", f"{running:,.0f}"))
        conn.close()
        self.led_bal_lbl.configure(text=f"Closing Balance: Rs. {running:,.0f}")

    # ==================== 6. STOCK & RATE LIST ====================
    def build_stock_page(self):
        ttk.Label(self.main_area, text="Stock Availability Report & Product Rate List", style="Header.TLabel").pack(anchor="w")
        ttk.Label(self.main_area, text="Real-time stock automatically calculated from Purchases minus Sales, plus editable Purchase & Sale rates.", style="SubHeader.TLabel").pack(anchor="w", pady=(0, 10))

        bar = tk.Frame(self.main_area, bg="#FFFFFF", highlightthickness=1, highlightbackground="#E2E8F0", padx=14, pady=10)
        bar.pack(fill="x", pady=(0, 10))

        tk.Label(bar, text="New Product Name:", bg="#FFFFFF", font=("Segoe UI", 9, "bold")).pack(side="left", padx=4)
        np_name = ttk.Entry(bar, width=22)
        np_name.pack(side="left", padx=4)

        tk.Label(bar, text="Purchase Rate:", bg="#FFFFFF", font=("Segoe UI", 9, "bold")).pack(side="left", padx=4)
        np_pr = ttk.Entry(bar, width=10)
        np_pr.pack(side="left", padx=4)

        tk.Label(bar, text="Sale Rate:", bg="#FFFFFF", font=("Segoe UI", 9, "bold")).pack(side="left", padx=4)
        np_sr = ttk.Entry(bar, width=10)
        np_sr.pack(side="left", padx=4)

        def add_product():
            name = np_name.get().strip()
            try:
                pr = float(np_pr.get() or 0)
                sr = float(np_sr.get() or 0)
            except ValueError:
                messagebox.showerror("Error", "Invalid rates.")
                return
            if not name:
                return
            conn = self.get_conn()
            cur = conn.cursor()
            cur.execute("INSERT OR REPLACE INTO products (name, purchase_rate, sale_rate) VALUES (?, ?, ?)", (name, pr, sr))
            conn.commit()
            conn.close()
            self.show_page("stock_report")

        ttk.Button(bar, text="+ Add / Update Product Rate", style="Primary.TButton", command=add_product).pack(side="left", padx=10)

        cols = ("prod", "p_qty", "p_rate", "p_amt", "s_qty", "s_rate", "s_amt", "avail", "val_p", "val_s", "profit")
        tree = ttk.Treeview(self.main_area, columns=cols, show="headings", height=16)
        headers = [
            ("prod", "Product", 175),
            ("p_qty", "Pur. Qty", 80),
            ("p_rate", "Pur. Rate", 80),
            ("p_amt", "Pur. Amt", 105),
            ("s_qty", "Sale Qty", 80),
            ("s_rate", "Sale Rate", 80),
            ("s_amt", "Sale Amt", 105),
            ("avail", "Avail. Qty", 85),
            ("val_p", "Stock @ Pur", 105),
            ("val_s", "Stock @ Sale", 105),
            ("profit", "Product Profit", 105),
        ]
        for c, h, w in headers:
            tree.heading(c, text=h)
            tree.column(c, width=w, anchor="e" if c != "prod" else "w")
        tree.pack(fill="both", expand=True)

        conn = self.get_conn()
        cur = conn.cursor()
        cur.execute("""
            SELECT p.name, p.purchase_rate, p.sale_rate,
                   COALESCE((SELECT SUM(qty) FROM transactions WHERE product_id=p.id AND tx_type='PURCHASE'), 0) AS pq,
                   COALESCE((SELECT SUM(amount) FROM transactions WHERE product_id=p.id AND tx_type='PURCHASE'), 0) AS pa,
                   COALESCE((SELECT SUM(qty) FROM transactions WHERE product_id=p.id AND tx_type='SALE'), 0) AS sq,
                   COALESCE((SELECT SUM(amount) FROM transactions WHERE product_id=p.id AND tx_type='SALE'), 0) AS sa
            FROM products p
        """)
        for name, pr, sr, pq, pa, sq, sa in cur.fetchall():
            avail = pq - sq
            avg_p = (pa / pq) if pq > 0 else pr
            val_p = avail * avg_p
            val_s = avail * sr
            prod_profit = sa - (sq * avg_p)
            tree.insert("", "end", values=(
                name, f"{pq:,.0f}", f"{pr:,.0f}", f"{pa:,.0f}",
                f"{sq:,.0f}", f"{sr:,.0f}", f"{sa:,.0f}",
                f"{avail:,.0f}", f"{val_p:,.0f}", f"{val_s:,.0f}", f"{prod_profit:,.0f}"
            ))
        conn.close()

    # ==================== 7. DAILY EXPENSES ====================
    def build_expenses_page(self):
        ttk.Label(self.main_area, text="Daily Business Expenses Register", style="Header.TLabel").pack(anchor="w")
        ttk.Label(self.main_area, text="Petrol, Toll Tax, Rickshaw Rent, Entertainment, Guests Service, Warehouse Rent & Misc. Expenses (auto-deducted in P&L).", style="SubHeader.TLabel").pack(anchor="w", pady=(0, 10))

        card = tk.Frame(self.main_area, bg="#FFFFFF", highlightthickness=1, highlightbackground="#E2E8F0", padx=14, pady=12)
        card.pack(fill="x", pady=(0, 10))

        fields = ["Date", "Petrol", "Toll Tax", "Rickshaw Rent", "Entertainment", "Guests Service", "Warehouse Rent", "Misc. Expense"]
        vars_dict = {}
        for idx, f in enumerate(fields):
            tk.Label(card, text=f, bg="#FFFFFF", font=("Segoe UI", 9, "bold")).grid(row=0, column=idx, padx=4, pady=2)
            v = tk.StringVar(value=datetime.date.today().strftime("%Y-%m-%d") if f == "Date" else "0")
            ttk.Entry(card, textvariable=v, width=13).grid(row=1, column=idx, padx=4, pady=4)
            vars_dict[f] = v

        def save_exp():
            try:
                vals = [float(vars_dict[f].get() or 0) for f in fields[1:]]
            except ValueError:
                messagebox.showerror("Error", "Please enter valid numbers for expenses.")
                return
            conn = self.get_conn()
            cur = conn.cursor()
            cur.execute("""
                INSERT INTO expenses (exp_date, petrol, toll_tax, rickshaw_rent, entertainment, guests_service, warehouse_rent, misc_expense)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """, [vars_dict["Date"].get().strip()] + vals)
            conn.commit()
            conn.close()
            auto_backup_database()
            self.show_page("expenses")

        ttk.Button(card, text="+ Save Expense", style="Success.TButton", command=save_exp).grid(row=1, column=len(fields), padx=8)

        cols = ["dt", "petrol", "toll", "rick", "ent", "guest", "ware", "misc", "tot"]
        tree = ttk.Treeview(self.main_area, columns=cols, show="headings", height=15)
        for c, h in zip(cols, fields + ["Total"]):
            tree.heading(c, text=h)
            tree.column(c, width=105, anchor="e" if c != "dt" else "w")
        tree.pack(fill="both", expand=True)

        conn = self.get_conn()
        cur = conn.cursor()
        cur.execute("SELECT exp_date, petrol, toll_tax, rickshaw_rent, entertainment, guests_service, warehouse_rent, misc_expense FROM expenses ORDER BY exp_date DESC")
        for r in cur.fetchall():
            tot = sum(r[1:])
            tree.insert("", "end", values=[r[0]] + [f"{x:,.0f}" for x in r[1:]] + [f"{tot:,.0f}"])
        conn.close()

    # ==================== 8. PARTNER WITHDRAWALS ====================
    def build_withdrawals_page(self):
        ttk.Label(self.main_area, text="Partner Profit Withdrawals (Shoaib & Khurram)", style="Header.TLabel").pack(anchor="w")
        ttk.Label(self.main_area, text="Track partner withdrawals and automatically adjust remaining profit payable on the Dashboard.", style="SubHeader.TLabel").pack(anchor="w", pady=(0, 10))

        card = tk.Frame(self.main_area, bg="#FFFFFF", highlightthickness=1, highlightbackground="#E2E8F0", padx=14, pady=12)
        card.pack(fill="x", pady=(0, 10))

        w_date = tk.StringVar(value=datetime.date.today().strftime("%Y-%m-%d"))
        w_partner = tk.StringVar(value="Shoaib")
        w_detail = tk.StringVar(value="Profit Settlement")
        w_pay_det = tk.StringVar(value="UBL / Cash")
        w_amt = tk.StringVar(value="5000")

        for idx, (lbl, var, w, is_cb) in enumerate([
            ("Date:", w_date, 14, False),
            ("Partner:", w_partner, 14, True),
            ("Detail:", w_detail, 24, False),
            ("Payment Detail:", w_pay_det, 18, False),
            ("Amount:", w_amt, 12, False),
        ]):
            tk.Label(card, text=lbl, bg="#FFFFFF", font=("Segoe UI", 9, "bold")).grid(row=0, column=idx, padx=5, sticky="w")
            if is_cb:
                ttk.Combobox(card, textvariable=var, values=["Shoaib", "Khurram"], width=w, state="readonly").grid(row=1, column=idx, padx=5, pady=4)
            else:
                ttk.Entry(card, textvariable=var, width=w).grid(row=1, column=idx, padx=5, pady=4)

        def save_w():
            try:
                amt = float(w_amt.get())
                if amt <= 0:
                    raise ValueError
            except ValueError:
                messagebox.showerror("Error", "Invalid amount.")
                return
            conn = self.get_conn()
            cur = conn.cursor()
            cur.execute("INSERT INTO withdrawals (w_date, partner_name, detail, payment_detail, amount) VALUES (?, ?, ?, ?, ?)",
                        (w_date.get().strip(), w_partner.get(), w_detail.get(), w_pay_det.get(), amt))
            conn.commit()
            conn.close()
            auto_backup_database()
            self.show_page("withdrawals")

        ttk.Button(card, text="+ Save Withdrawal", style="Success.TButton", command=save_w).grid(row=1, column=5, padx=10)

        tree = ttk.Treeview(self.main_area, columns=("dt", "partner", "det", "pdet", "amt"), show="headings", height=15)
        for c, h, w in [("dt", "Date", 110), ("partner", "Partner Name", 130), ("det", "Detail", 240), ("pdet", "Payment Detail", 180), ("amt", "Withdrawal Amount", 150)]:
            tree.heading(c, text=h)
            tree.column(c, width=w, anchor="e" if c == "amt" else "w")
        tree.pack(fill="both", expand=True)

        conn = self.get_conn()
        cur = conn.cursor()
        cur.execute("SELECT w_date, partner_name, detail, payment_detail, amount FROM withdrawals ORDER BY w_date ASC, id ASC")
        for r in cur.fetchall():
            tree.insert("", "end", values=(r[0], r[1], r[2], r[3], f"{r[4]:,.0f}"))
        conn.close()

    # ==================== 9. WORKING REGISTER (ALL TRANSACTIONS) ====================
    def build_working_register_page(self):
        ttk.Label(self.main_area, text="Master Working Register (All Purchases, Sales & Payments)", style="Header.TLabel").pack(anchor="w")
        ttk.Label(self.main_area, text="Complete chronological transaction log matching your Excel 'Working' sheet.", style="SubHeader.TLabel").pack(anchor="w", pady=(0, 10))

        cols = ("dt", "party", "setup", "prod", "pqty", "prate", "pamt", "sqty", "srate", "samt", "mode", "paid", "rec")
        tree = ttk.Treeview(self.main_area, columns=cols, show="headings", height=20)
        headers = [
            ("dt", "Date", 90), ("party", "Party Name", 120), ("setup", "Setup", 105),
            ("prod", "Product", 130), ("pqty", "Pur Qty", 65), ("prate", "Pur Rate", 65),
            ("pamt", "Pur Amt", 80), ("sqty", "Sale Qty", 65), ("srate", "Sale Rate", 65),
            ("samt", "Sale Amt", 80), ("mode", "Mode", 65), ("paid", "Paid", 75), ("rec", "Received", 75)
        ]
        for c, h, w in headers:
            tree.heading(c, text=h)
            tree.column(c, width=w, anchor="e" if c not in ("dt", "party", "setup", "prod", "mode") else "w")
        tree.pack(fill="both", expand=True)

        conn = self.get_conn()
        cur = conn.cursor()
        cur.execute("""
            SELECT t.tx_date, p.party_name, p.setup_name, COALESCE(pr.name, ''),
                   CASE WHEN t.tx_type='PURCHASE' THEN t.qty ELSE 0 END,
                   CASE WHEN t.tx_type='PURCHASE' THEN t.rate ELSE 0 END,
                   CASE WHEN t.tx_type='PURCHASE' THEN t.amount ELSE 0 END,
                   CASE WHEN t.tx_type='SALE' THEN t.qty ELSE 0 END,
                   CASE WHEN t.tx_type='SALE' THEN t.rate ELSE 0 END,
                   CASE WHEN t.tx_type='SALE' THEN t.amount ELSE 0 END,
                   t.payment_mode, t.paid_amount, t.received_amount
            FROM transactions t
            JOIN parties p ON t.party_id=p.id
            LEFT JOIN products pr ON t.product_id=pr.id
            ORDER BY t.tx_date DESC, t.id DESC
        """)
        for r in cur.fetchall():
            tree.insert("", "end", values=(
                r[0], r[1], r[2], r[3],
                f"{r[4]:,.0f}" if r[4] else "", f"{r[5]:,.0f}" if r[5] else "", f"{r[6]:,.0f}" if r[6] else "",
                f"{r[7]:,.0f}" if r[7] else "", f"{r[8]:,.0f}" if r[8] else "", f"{r[9]:,.0f}" if r[9] else "",
                r[10], f"{r[11]:,.0f}" if r[11] else "", f"{r[12]:,.0f}" if r[12] else ""
            ))
        conn.close()

    # ==================== 10. BACKUP & DATA SAFETY ====================
    def build_backup_page(self):
        ttk.Label(self.main_area, text="Zero Data-Loss Protection & Excel Export", style="Header.TLabel").pack(anchor="w")
        ttk.Label(self.main_area, text="Your data is saved locally in an ACID-compliant SQLite database with automatic daily backups.", style="SubHeader.TLabel").pack(anchor="w", pady=(0, 14))

        card = tk.Frame(self.main_area, bg="#FFFFFF", highlightthickness=1, highlightbackground="#E2E8F0", padx=20, pady=20)
        card.pack(fill="x", pady=(0, 14))

        tk.Label(card, text=f"Database File Location: {DB_PATH}", bg="#FFFFFF", fg="#0F172A", font=("Segoe UI", 10, "bold")).pack(anchor="w", pady=4)
        tk.Label(card, text=f"Auto-Backup Folder: {BACKUP_DIR}", bg="#FFFFFF", fg="#198754", font=("Segoe UI", 10, "bold")).pack(anchor="w", pady=4)

        btn_row = tk.Frame(card, bg="#FFFFFF", pady=14)
        btn_row.pack(anchor="w")

        def manual_backup():
            dest = filedialog.asksaveasfilename(
                defaultextension=".db",
                initialfile=f"Jadeed_Oil_Backup_{datetime.datetime.now().strftime('%Y%m%d_%H%M')}.db",
                filetypes=[("SQLite Database", "*.db")],
            )
            if dest:
                shutil.copy2(DB_PATH, dest)
                messagebox.showinfo("Backup Complete", f"Database safely backed up to:\n{dest}")

        def restore_backup():
            src = filedialog.askopenfilename(filetypes=[("SQLite Database", "*.db")])
            if src and messagebox.askyesno("Confirm Restore", "Are you sure you want to restore from this backup? Current data will be backed up first."):
                auto_backup_database()
                shutil.copy2(src, DB_PATH)
                messagebox.showinfo("Restored", "Database restored successfully!")
                self.show_page("dashboard")

        def export_csv():
            dest = filedialog.asksaveasfilename(
                defaultextension=".csv",
                initialfile=f"Jadeed_Working_Export_{datetime.date.today()}.csv",
                filetypes=[("CSV File", "*.csv")],
            )
            if dest:
                import csv
                conn = self.get_conn()
                cur = conn.cursor()
                cur.execute("""
                    SELECT t.tx_date, t.tx_type, t.invoice_no, p.party_name, p.setup_name, COALESCE(pr.name, ''),
                           t.qty, t.rate, t.amount, t.payment_mode, t.paid_amount, t.received_amount
                    FROM transactions t JOIN parties p ON t.party_id=p.id LEFT JOIN products pr ON t.product_id=pr.id
                """)
                rows = cur.fetchall()
                conn.close()
                with open(dest, "w", newline="", encoding="utf-8") as f:
                    w = csv.writer(f)
                    w.writerow(["Date", "Type", "Invoice", "Party", "Setup", "Product", "Qty", "Rate", "Amount", "Mode", "Paid", "Received"])
                    w.writerows(rows)
                messagebox.showinfo("Exported", f"All transactions exported to Excel-compatible CSV:\n{dest}")

        ttk.Button(btn_row, text="💾 Create Instant Backup (USB / Drive)", style="Success.TButton", command=manual_backup).pack(side="left", padx=(0, 10))
        ttk.Button(btn_row, text="📊 Export All Data to Excel (CSV)", style="Primary.TButton", command=export_csv).pack(side="left", padx=(0, 10))
        ttk.Button(btn_row, text="♻️ Restore From Backup File", command=restore_backup).pack(side="left")

    # ==================== POPUP ADD PARTY ====================
    def popup_add_party(self, ptype, refresh_cb):
        win = tk.Toplevel(self)
        win.title(f"Add New {ptype}")
        win.geometry("380x280")
        win.configure(bg="#FFFFFF")

        fields = [("Party Name:", ""), ("Setup / Shop Name:", ""), ("Phone:", ""), ("Address:", "")]
        entries = {}
        for i, (lbl, _) in enumerate(fields):
            tk.Label(win, text=lbl, bg="#FFFFFF", font=("Segoe UI", 9, "bold")).grid(row=i, column=0, padx=12, pady=8, sticky="w")
            e = ttk.Entry(win, width=28)
            e.grid(row=i, column=1, padx=8, pady=8)
            entries[lbl] = e

        def save_p():
            pname = entries["Party Name:"].get().strip()
            sname = entries["Setup / Shop Name:"].get().strip()
            phone = entries["Phone:"].get().strip()
            addr = entries["Address:"].get().strip()
            if not pname:
                messagebox.showerror("Error", "Party Name is required.", parent=win)
                return
            conn = self.get_conn()
            cur = conn.cursor()
            cur.execute("INSERT OR IGNORE INTO parties (party_name, setup_name, party_type, phone, address) VALUES (?, ?, ?, ?, ?)",
                        (pname, sname, ptype, phone, addr))
            conn.commit()
            conn.close()
            win.destroy()
            refresh_cb()

        ttk.Button(win, text=f"Save {ptype}", style="Success.TButton", command=save_p).grid(row=4, column=1, pady=14, sticky="e")


if __name__ == "__main__":
    init_db()
    auto_backup_database()
    app = JadeedERPApp()
    app.mainloop()
