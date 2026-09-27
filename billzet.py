"""
BILLZET v3 - Multi-Vendor + Login + Admin Control
=================================================
SETUP:  pip install flask twilio reportlab openpyxl requests
RUN:    python billzet.py
ADMIN:  http://127.0.0.1:5000/admin
"""

import os, re, json, sqlite3, secrets, hashlib, csv
from datetime import datetime, date
from io import BytesIO
from functools import wraps
from html import escape
from flask import (Flask, request, render_template, render_template_string,
                   send_file, jsonify, redirect, session, has_request_context)
import requests as http_requests
from werkzeug.security import generate_password_hash, check_password_hash

try:
    from reportlab.lib.pagesizes import A4
    from reportlab.lib import colors
    from reportlab.lib.units import mm
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.enums import TA_CENTER, TA_RIGHT
    PDF_OK = True
except ImportError:
    PDF_OK = False

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
    EXCEL_OK = True
except ImportError:
    EXCEL_OK = False

try:
    from twilio.rest import Client as TwilioClient
    from twilio.twiml.messaging_response import MessagingResponse
    TWILIO_OK = True
except ImportError:
    TWILIO_OK = False

# â”€â”€ CONFIG â”€â”€
TWILIO_SID     = os.getenv("BILLZET_TWILIO_SID", os.getenv("BILLFLOW_TWILIO_SID", "YOUR_TWILIO_SID"))
TWILIO_TOKEN   = os.getenv("BILLZET_TWILIO_TOKEN", os.getenv("BILLFLOW_TWILIO_TOKEN", "YOUR_TWILIO_TOKEN"))
TWILIO_NUM     = os.getenv("BILLZET_TWILIO_NUM", os.getenv("BILLFLOW_TWILIO_NUM", "whatsapp:+14155238886"))
ADMIN_PASSWORD = os.getenv("BILLZET_ADMIN_PASSWORD", os.getenv("BILLFLOW_ADMIN_PASSWORD", "billzet@admin2026"))
SECRET_KEY     = os.getenv("BILLZET_SECRET_KEY", os.getenv("BILLFLOW_SECRET_KEY", "billzet-secret-2026"))
OLLAMA_URL     = os.getenv("BILLZET_OLLAMA_URL", os.getenv("BILLFLOW_OLLAMA_URL", "http://127.0.0.1:11434/api/generate"))
MODEL          = os.getenv("BILLZET_MODEL", os.getenv("BILLFLOW_MODEL", "qwen2.5:3b"))
_LEGACY_DB_FILE = os.getenv("BILLFLOW_DB_FILE", "").strip()
DB_FILE        = os.getenv("BILLZET_DB_FILE", "").strip() or _LEGACY_DB_FILE or ("billzet.db" if os.path.exists("billzet.db") else "billflow.db")
PDF_TOKEN_EXPIRY_DAYS = int(os.getenv("BILLZET_PDF_TOKEN_EXPIRY_DAYS", os.getenv("BILLFLOW_PDF_TOKEN_EXPIRY_DAYS", "30")))
PUBLIC_BASE_URL = os.getenv("BILLZET_PUBLIC_BASE_URL", os.getenv("BILLFLOW_PUBLIC_BASE_URL", "")).strip().rstrip("/")

def hash_pw(pw): return generate_password_hash(pw)
def legacy_hash_pw(pw): return hashlib.sha256(pw.encode()).hexdigest()
def make_token(): return secrets.token_urlsafe(32)

def public_app_base_url():
    if PUBLIC_BASE_URL:
        return PUBLIC_BASE_URL
    if has_request_context():
        scheme = request.headers.get("X-Forwarded-Proto", request.scheme).split(",")[0].strip()
        host = request.headers.get("X-Forwarded-Host", request.host).split(",")[0].strip()
        return f"{scheme}://{host}"
    return "http://127.0.0.1:5000"

def verify_password(stored_hash, plain_text):
    if not stored_hash:
        return False
    if stored_hash.startswith("pbkdf2:") or stored_hash.startswith("scrypt:"):
        return check_password_hash(stored_hash, plain_text)
    return stored_hash == legacy_hash_pw(plain_text)

def table_columns(conn, table_name):
    return [row[1] for row in conn.execute(f"PRAGMA table_info({table_name})").fetchall()]

def ensure_column(conn, table_name, column_name, ddl):
    if column_name not in table_columns(conn, table_name):
        conn.execute(f"ALTER TABLE {table_name} ADD COLUMN {ddl}")

def financial_year_for(invoice_date=None):
    if invoice_date:
        try:
            dt = datetime.strptime(invoice_date, "%d.%m.%y").date()
        except ValueError:
            dt = date.today()
    else:
        dt = date.today()
    start_year = dt.year if dt.month >= 4 else dt.year - 1
    return f"{start_year}-{str((start_year + 1) % 100).zfill(2)}"

# â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
# DATABASE
# â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
def init_db():
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute("""CREATE TABLE IF NOT EXISTS hsn_codes(hsn_code TEXT PRIMARY KEY,description TEXT,cgst_rate REAL DEFAULT 9.0,sgst_rate REAL DEFAULT 9.0)""")
    default_hsn=[("39239090","Plastic bags / packaging",9.0,9.0),("39232990","Plastic containers",9.0,9.0),("48192000","Paper cardboard boxes",9.0,9.0),("48191090","Paper cartons",9.0,9.0),("63053300","Polypropylene sacks",2.5,2.5),("63053900","Woven bags",2.5,2.5),("39199090","Plastic sheets",9.0,9.0),("48202000","Notebooks writing pads",6.0,6.0),("99999999","General goods 18%",9.0,9.0)]
    c.executemany("INSERT OR IGNORE INTO hsn_codes VALUES(?,?,?,?)",default_hsn)
    c.execute("""CREATE TABLE IF NOT EXISTS buyers(id INTEGER PRIMARY KEY AUTOINCREMENT,name TEXT,gstin TEXT DEFAULT 'UNREGISTERED',phone TEXT DEFAULT '',vendor_id INTEGER,billing_address TEXT DEFAULT '',shipping_address TEXT DEFAULT '',state TEXT DEFAULT '',state_code TEXT DEFAULT '',UNIQUE(vendor_id,name))""")
    c.execute("""CREATE TABLE IF NOT EXISTS ca_accounts(id INTEGER PRIMARY KEY AUTOINCREMENT,username TEXT UNIQUE,password_hash TEXT,name TEXT,phone TEXT DEFAULT '',is_active INTEGER DEFAULT 1,paid_until TEXT DEFAULT '',created_at TEXT DEFAULT CURRENT_TIMESTAMP)""")
    c.execute("""CREATE TABLE IF NOT EXISTS sessions(token TEXT PRIMARY KEY,ca_id INTEGER,created_at TEXT DEFAULT CURRENT_TIMESTAMP)""")
    c.execute("""CREATE TABLE IF NOT EXISTS bills(id INTEGER PRIMARY KEY AUTOINCREMENT,invoice_no TEXT UNIQUE,date TEXT,vendor_name TEXT,buyer_name TEXT,buyer_gstin TEXT,item TEXT,hsn_code TEXT,qty REAL,rate REAL,amount REAL,cgst_rate REAL,sgst_rate REAL,cgst REAL,sgst REAL,invoice_value REAL,pdf_path TEXT,pdf_token TEXT,ca_id INTEGER DEFAULT NULL,created_at TEXT DEFAULT CURRENT_TIMESTAMP)""")
    c.execute("""CREATE TABLE IF NOT EXISTS pending(id INTEGER PRIMARY KEY AUTOINCREMENT,sender TEXT,raw_msg TEXT,parsed_json TEXT,created_at TEXT DEFAULT CURRENT_TIMESTAMP)""")
    c.execute("""CREATE TABLE IF NOT EXISTS vendors(id INTEGER PRIMARY KEY AUTOINCREMENT,sender TEXT UNIQUE,name TEXT,gstin TEXT DEFAULT 'UNREGISTERED',address TEXT DEFAULT 'Raipur (C.G.)',phone TEXT DEFAULT '',ca_phone TEXT DEFAULT '',ca_id INTEGER DEFAULT NULL,registered_at TEXT DEFAULT CURRENT_TIMESTAMP)""")

    buyer_cols = table_columns(conn, "buyers")
    if "vendor_id" not in buyer_cols:
        c.execute("ALTER TABLE buyers RENAME TO buyers_legacy")
        c.execute("""CREATE TABLE buyers(id INTEGER PRIMARY KEY AUTOINCREMENT,name TEXT,gstin TEXT DEFAULT 'UNREGISTERED',phone TEXT DEFAULT '',vendor_id INTEGER,billing_address TEXT DEFAULT '',shipping_address TEXT DEFAULT '',state TEXT DEFAULT '',state_code TEXT DEFAULT '',UNIQUE(vendor_id,name))""")
        c.execute("""INSERT INTO buyers(id,name,gstin,phone) SELECT id,name,gstin,phone FROM buyers_legacy""")
        c.execute("DROP TABLE buyers_legacy")

    ensure_column(conn, "vendors", "email", "email TEXT DEFAULT ''")
    ensure_column(conn, "vendors", "state", "state TEXT DEFAULT ''")
    ensure_column(conn, "vendors", "state_code", "state_code TEXT DEFAULT ''")
    ensure_column(conn, "vendors", "bank_name", "bank_name TEXT DEFAULT ''")
    ensure_column(conn, "vendors", "bank_account_no", "bank_account_no TEXT DEFAULT ''")
    ensure_column(conn, "vendors", "bank_ifsc", "bank_ifsc TEXT DEFAULT ''")
    ensure_column(conn, "vendors", "terms_text", "terms_text TEXT DEFAULT ''")

    ensure_column(conn, "bills", "vendor_id", "vendor_id INTEGER")
    ensure_column(conn, "bills", "buyer_id", "buyer_id INTEGER")
    ensure_column(conn, "bills", "billing_address", "billing_address TEXT DEFAULT ''")
    ensure_column(conn, "bills", "shipping_address", "shipping_address TEXT DEFAULT ''")
    ensure_column(conn, "bills", "buyer_phone", "buyer_phone TEXT DEFAULT ''")
    ensure_column(conn, "bills", "seller_state", "seller_state TEXT DEFAULT ''")
    ensure_column(conn, "bills", "seller_state_code", "seller_state_code TEXT DEFAULT ''")
    ensure_column(conn, "bills", "buyer_state", "buyer_state TEXT DEFAULT ''")
    ensure_column(conn, "bills", "buyer_state_code", "buyer_state_code TEXT DEFAULT ''")
    ensure_column(conn, "bills", "place_of_supply", "place_of_supply TEXT DEFAULT ''")
    ensure_column(conn, "bills", "place_of_supply_code", "place_of_supply_code TEXT DEFAULT ''")
    ensure_column(conn, "bills", "unit", "unit TEXT DEFAULT 'NOS'")
    ensure_column(conn, "bills", "discount", "discount REAL DEFAULT 0")
    ensure_column(conn, "bills", "taxable_value", "taxable_value REAL DEFAULT 0")
    ensure_column(conn, "bills", "igst_rate", "igst_rate REAL DEFAULT 0")
    ensure_column(conn, "bills", "igst", "igst REAL DEFAULT 0")
    ensure_column(conn, "bills", "subtotal", "subtotal REAL DEFAULT 0")
    ensure_column(conn, "bills", "amount_words", "amount_words TEXT DEFAULT ''")
    ensure_column(conn, "bills", "items_json", "items_json TEXT DEFAULT ''")
    ensure_column(conn, "bills", "item_count", "item_count INTEGER DEFAULT 1")
    ensure_column(conn, "bills", "reverse_charge", "reverse_charge TEXT DEFAULT 'No'")
    ensure_column(conn, "bills", "financial_year", "financial_year TEXT DEFAULT ''")
    ensure_column(conn, "bills", "pdf_token_created_at", "pdf_token_created_at TEXT DEFAULT ''")

    c.execute("""CREATE TABLE IF NOT EXISTS invoice_sequences(vendor_id INTEGER,financial_year TEXT,last_number INTEGER DEFAULT 0,PRIMARY KEY(vendor_id,financial_year))""")
    c.execute("""CREATE TABLE IF NOT EXISTS vendor_products(id INTEGER PRIMARY KEY AUTOINCREMENT,vendor_id INTEGER NOT NULL,name TEXT NOT NULL,aliases TEXT DEFAULT '',unit TEXT DEFAULT 'NOS',hsn_code TEXT NOT NULL,is_active INTEGER DEFAULT 1,created_at TEXT DEFAULT CURRENT_TIMESTAMP,UNIQUE(vendor_id,name))""")
    c.execute("""CREATE TABLE IF NOT EXISTS purchases(id INTEGER PRIMARY KEY AUTOINCREMENT,ca_id INTEGER NOT NULL,vendor_id INTEGER,supplier_name TEXT NOT NULL,supplier_gstin TEXT DEFAULT '',invoice_no TEXT DEFAULT '',invoice_date TEXT DEFAULT '',taxable_value REAL DEFAULT 0,cgst REAL DEFAULT 0,sgst REAL DEFAULT 0,igst REAL DEFAULT 0,invoice_value REAL DEFAULT 0,source_file TEXT DEFAULT '',upload_batch TEXT DEFAULT '',created_at TEXT DEFAULT CURRENT_TIMESTAMP)""")
    conn.commit(); conn.close()

def db_connect(): return sqlite3.connect(DB_FILE)

# â”€â”€ CA helpers â”€â”€
def get_ca_by_username(u):
    with db_connect() as c: return c.execute("SELECT * FROM ca_accounts WHERE username=?",(u,)).fetchone()
def get_ca_by_id(i):
    with db_connect() as c: return c.execute("SELECT * FROM ca_accounts WHERE id=?",(i,)).fetchone()
def get_ca_by_phone(phone):
    clean=re.sub(r"\D","",phone)[-10:]
    with db_connect() as c: rows=c.execute("SELECT * FROM ca_accounts").fetchall()
    for r in rows:
        if re.sub(r"\D","",r[4])[-10:]==clean: return r
    return None
def create_ca(username,password,name,phone):
    with db_connect() as c: c.execute("INSERT INTO ca_accounts(username,password_hash,name,phone) VALUES(?,?,?,?)",(username.strip(),hash_pw(password),name.strip(),phone.strip()))
def update_ca_password_hash(ca_id, new_hash):
    with db_connect() as c: c.execute("UPDATE ca_accounts SET password_hash=? WHERE id=?", (new_hash, ca_id))
def toggle_ca(ca_id,active):
    with db_connect() as c: c.execute("UPDATE ca_accounts SET is_active=? WHERE id=?",(active,ca_id))
def set_paid_until(ca_id,d):
    with db_connect() as c: c.execute("UPDATE ca_accounts SET paid_until=? WHERE id=?",(d,ca_id))
def get_all_cas():
    with db_connect() as c: return c.execute("SELECT * FROM ca_accounts ORDER BY name").fetchall()
def is_ca_active(ca):
    if not ca or ca[5]==0: return False
    if ca[6]:
        try:
            if date.today()>datetime.strptime(ca[6],"%Y-%m-%d").date(): return False
        except: pass
    return True
def get_bill_count_for_ca(ca_id):
    with db_connect() as c: return c.execute("SELECT COUNT(*) FROM bills WHERE ca_id=?",(ca_id,)).fetchone()[0]

# â”€â”€ Session helpers â”€â”€
def create_session(ca_id):
    t=make_token()
    with db_connect() as c: c.execute("INSERT INTO sessions(token,ca_id) VALUES(?,?)",(t,ca_id))
    return t
def get_session_ca(token):
    if not token: return None
    with db_connect() as c: row=c.execute("SELECT ca_id FROM sessions WHERE token=?",(token,)).fetchone()
    return get_ca_by_id(row[0]) if row else None
def delete_session(token):
    with db_connect() as c: c.execute("DELETE FROM sessions WHERE token=?",(token,))

# â”€â”€ Bill helpers â”€â”€
def get_next_invoice_no(vendor_id, invoice_date=None):
    vendor_key = vendor_id or 0
    fy = financial_year_for(invoice_date)
    with db_connect() as c:
        row = c.execute("SELECT last_number FROM invoice_sequences WHERE vendor_id=? AND financial_year=?", (vendor_key, fy)).fetchone()
        next_number = (row[0] if row else 0) + 1
        while c.execute("SELECT 1 FROM bills WHERE UPPER(invoice_no)=?", (f"INV-{fy}-V{str(vendor_key).zfill(4)}-{str(next_number).zfill(4)}",)).fetchone():
            next_number += 1
        c.execute("""INSERT INTO invoice_sequences(vendor_id,financial_year,last_number) VALUES(?,?,?)
                     ON CONFLICT(vendor_id,financial_year) DO UPDATE SET last_number=excluded.last_number""",
                  (vendor_key, fy, next_number))
    return f"INV-{fy}-V{str(vendor_key).zfill(4)}-{str(next_number).zfill(4)}"

def validate_custom_invoice_no(value):
    invoice_no = str(value or "").strip().upper()
    if not invoice_no:
        return ""
    if len(invoice_no) > 16 or not re.fullmatch(r"[A-Z0-9][A-Z0-9/-]*[A-Z0-9]|[A-Z0-9]", invoice_no):
        raise ValueError("Invoice number must be 1-16 characters: letters, numbers, - or /.")
    with db_connect() as c:
        if c.execute("SELECT 1 FROM bills WHERE UPPER(invoice_no)=?", (invoice_no,)).fetchone():
            raise ValueError("This invoice number is already used. Enter another number.")
    return invoice_no
def save_bill(data,pdf_path,pdf_token,ca_id):
    with db_connect() as c:
        c.execute("""INSERT INTO bills(invoice_no,date,vendor_name,buyer_name,buyer_gstin,item,hsn_code,qty,rate,amount,cgst_rate,sgst_rate,cgst,sgst,invoice_value,pdf_path,pdf_token,ca_id,vendor_id,buyer_id,billing_address,shipping_address,buyer_phone,seller_state,seller_state_code,buyer_state,buyer_state_code,place_of_supply,place_of_supply_code,unit,discount,taxable_value,igst_rate,igst,subtotal,amount_words,reverse_charge,financial_year,pdf_token_created_at) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                  (data["invoice_no"],data["date"],data["vendor_name"],data["buyer_name"],data["buyer_gstin"],data["item"],data["hsn_code"],data["qty"],data["rate"],data["amount"],data["cgst_rate"],data["sgst_rate"],data["cgst"],data["sgst"],data["invoice_value"],pdf_path,pdf_token,ca_id,data.get("vendor_id"),data.get("buyer_id"),data.get("billing_address",""),data.get("shipping_address",""),data.get("buyer_phone",""),data.get("seller_state",""),data.get("seller_state_code",""),data.get("buyer_state",""),data.get("buyer_state_code",""),data.get("place_of_supply",""),data.get("place_of_supply_code",""),data.get("unit","NOS"),data.get("discount",0.0),data.get("taxable_value",data.get("amount",0.0)),data.get("igst_rate",0.0),data.get("igst",0.0),data.get("subtotal",data.get("amount",0.0)),data.get("amount_words",""),data.get("reverse_charge","No"),data.get("financial_year",financial_year_for(data.get("date"))),datetime.now().isoformat()))
def get_bills_for_ca(ca_id,name_filter="",month_filter="",vendor_filter=""):
    q="SELECT * FROM bills WHERE ca_id=?"; p=[ca_id]
    if name_filter: q+=" AND LOWER(buyer_name) LIKE LOWER(?)"; p.append(f"%{name_filter}%")
    if month_filter: q+=" AND date LIKE ?"; p.append(f"%.{month_filter}")
    if vendor_filter: q+=" AND LOWER(vendor_name) LIKE LOWER(?)"; p.append(f"%{vendor_filter}%")
    q+=" ORDER BY date DESC,id DESC"
    with db_connect() as c: return c.execute(q,p).fetchall()
def get_bill_by_token(token):
    with db_connect() as c: return c.execute("SELECT * FROM bills WHERE pdf_token=?",(token,)).fetchone()

def pdf_token_is_valid(bill_row):
    created_at = bill_row[40] if len(bill_row) > 40 else ""
    if not created_at:
        return True
    try:
        issued = datetime.fromisoformat(created_at)
    except ValueError:
        try:
            issued = datetime.strptime(created_at, "%Y-%m-%d %H:%M:%S")
        except ValueError:
            return True
    return (datetime.now() - issued).days < PDF_TOKEN_EXPIRY_DAYS

def bill_row_to_record(b):
    amount = float(b[10] or 0)
    taxable_value = float(b[33] or 0) if len(b) > 33 else amount
    if taxable_value == 0 and amount:
        taxable_value = amount
    place_of_supply = b[29] if len(b) > 29 else ""
    buyer_state = b[27] if len(b) > 27 else ""
    seller_state = b[25] if len(b) > 25 else ""
    place_of_supply_code = b[30] if len(b) > 30 else ""
    buyer_state_code = b[28] if len(b) > 28 else ""
    seller_state_code = b[26] if len(b) > 26 else ""
    return {
        "invoice_no": b[1],
        "date": b[2],
        "vendor_name": b[3],
        "buyer_name": b[4],
        "buyer_gstin": b[5],
        "item": b[6],
        "hsn_code": b[7],
        "qty": float(b[8] or 0),
        "rate": float(b[9] or 0),
        "amount": amount,
        "cgst_rate": float(b[11] or 0),
        "sgst_rate": float(b[12] or 0),
        "cgst": float(b[13] or 0),
        "sgst": float(b[14] or 0),
        "invoice_value": float(b[15] or 0),
        "ca_id": b[18] if len(b) > 18 else None,
        "created_at": b[19] if len(b) > 19 else "",
        "vendor_id": b[20] if len(b) > 20 else None,
        "buyer_id": b[21] if len(b) > 21 else None,
        "billing_address": b[22] if len(b) > 22 else "",
        "shipping_address": b[23] if len(b) > 23 else "",
        "buyer_phone": b[24] if len(b) > 24 else "",
        "seller_state": seller_state,
        "seller_state_code": seller_state_code,
        "buyer_state": buyer_state,
        "buyer_state_code": buyer_state_code,
        "place_of_supply": place_of_supply or buyer_state or seller_state,
        "place_of_supply_code": place_of_supply_code or buyer_state_code or seller_state_code,
        "unit": b[31] if len(b) > 31 else "NOS",
        "discount": float(b[32] or 0) if len(b) > 32 else 0.0,
        "taxable_value": taxable_value,
        "igst_rate": float(b[34] or 0) if len(b) > 34 else 0.0,
        "igst": float(b[35] or 0) if len(b) > 35 else 0.0,
        "subtotal": float(b[36] or 0) if len(b) > 36 else float(b[10] or 0),
        "amount_words": b[37] if len(b) > 37 else "",
        "reverse_charge": b[38] if len(b) > 38 else "No",
        "financial_year": b[39] if len(b) > 39 else ""
    }

def sales_register_json(ca, bills, month=""):
    records = [bill_row_to_record(b) for b in bills]
    return {
        "export_type": "sales_register",
        "generated_at": datetime.now().isoformat(),
        "month_filter": month or "all",
        "count": len(records),
        "records": records
    }

def gstr1_like_json(ca, bills, month=""):
    records = [bill_row_to_record(b) for b in bills]
    invoices = []
    for r in records:
        invoices.append({
            "inum": r["invoice_no"],
            "idt": r["date"],
            "val": round(r["invoice_value"], 2),
            "pos": r["place_of_supply_code"] or r["buyer_state_code"] or r["seller_state_code"],
            "rchrg": "Y" if str(r.get("reverse_charge", "No")).lower() == "yes" else "N",
            "etin": "" if r["buyer_gstin"] in ["", "UNREGISTERED"] else r["buyer_gstin"],
            "inv_typ": "R",
            "items": [{
                "num": 1,
                "itm_det": {
                    "txval": round(r["taxable_value"], 2),
                    "rt": round(r["cgst_rate"] + r["sgst_rate"] + r["igst_rate"], 2),
                    "camt": round(r["cgst"], 2),
                    "samt": round(r["sgst"], 2),
                    "iamt": round(r["igst"], 2),
                    "csamt": 0.0
                },
                "desc": r["item"],
                "hsn_sc": r["hsn_code"],
                "qty": r["qty"],
                "unit": r["unit"]
            }]
        })
    return {
        "export_type": "gstr1_like",
        "generated_at": datetime.now().isoformat(),
        "month_filter": month or "all",
        "doc": {"count": len(invoices)},
        "b2b": [inv for inv in invoices if inv["etin"]],
        "b2cs": [inv for inv in invoices if not inv["etin"]]
    }

def compugst_export_date(value):
    text = str(value or "").strip()
    if not text:
        return ""
    for fmt in ("%d.%m.%y", "%d.%m.%Y", "%d-%m-%Y", "%Y-%m-%d", "%d/%m/%Y", "%d/%m/%y"):
        try:
            return datetime.strptime(text, fmt).strftime("%d/%m/%Y")
        except ValueError:
            pass
    return text

def record_is_registered(record):
    gstin = (record.get("buyer_gstin") or "").strip().upper()
    return bool(clean_gstin(gstin) and gstin != "UNREGISTERED")

def compugst_total_rate(record):
    return round(float(record.get("cgst_rate", 0) or 0) + float(record.get("sgst_rate", 0) or 0) + float(record.get("igst_rate", 0) or 0), 2)

def compugst_export_rows(records):
    b2b_rows, b2cs_rows = [], []
    hsn_groups = {}
    skipped = 0
    for record in records:
        invoice_no = (record.get("invoice_no") or "").strip()
        invoice_date = compugst_export_date(record.get("date"))
        taxable_value = round(float(record.get("taxable_value", 0) or 0), 2)
        invoice_value = round(float(record.get("invoice_value", 0) or 0), 2)
        hsn_code = (record.get("hsn_code") or "").strip()
        pos_code = (record.get("place_of_supply_code") or record.get("buyer_state_code") or record.get("seller_state_code") or "").strip()
        pos_name = (record.get("place_of_supply") or record.get("buyer_state") or record.get("seller_state") or "").strip()
        if not invoice_no or not invoice_date or taxable_value <= 0 or invoice_value <= 0 or not hsn_code or not pos_code:
            skipped += 1
            continue
        rate = compugst_total_rate(record)
        if rate <= 0:
            skipped += 1
            continue
        registered = record_is_registered(record)
        common = {
            "GSTIN/UIN": (record.get("buyer_gstin") or "").strip().upper() if registered else "",
            "Receiver Name": record.get("buyer_name") or "",
            "Invoice Number": invoice_no,
            "Invoice Date": invoice_date,
            "Invoice Value": invoice_value,
            "Place Of Supply Code": pos_code,
            "Place Of Supply": pos_name,
            "Reverse Charge": "Y" if str(record.get("reverse_charge", "No")).lower() == "yes" else "N",
            "Rate": rate,
            "Taxable Value": taxable_value,
            "Integrated Tax Amount": round(float(record.get("igst", 0) or 0), 2),
            "Central Tax Amount": round(float(record.get("cgst", 0) or 0), 2),
            "State/UT Tax Amount": round(float(record.get("sgst", 0) or 0), 2),
            "Cess Amount": 0.0,
        }
        if registered:
            b2b_rows.append(common)
        else:
            b2cs_rows.append({
                "Type": "OE",
                "Place Of Supply Code": common["Place Of Supply Code"],
                "Place Of Supply": common["Place Of Supply"],
                "Rate": common["Rate"],
                "Taxable Value": common["Taxable Value"],
                "Integrated Tax Amount": common["Integrated Tax Amount"],
                "Central Tax Amount": common["Central Tax Amount"],
                "State/UT Tax Amount": common["State/UT Tax Amount"],
                "Cess Amount": common["Cess Amount"],
                "Invoice Number": common["Invoice Number"],
                "Invoice Date": common["Invoice Date"],
                "Invoice Value": common["Invoice Value"],
            })
        hsn_key = (
            hsn_code,
            record.get("item") or "",
            (record.get("unit") or "NOS").strip().upper(),
            rate,
            "Registered(B2B)" if registered else "Unregistered(B2C)"
        )
        if hsn_key not in hsn_groups:
            hsn_groups[hsn_key] = {
                "HSN/SAC": hsn_key[0],
                "Description": hsn_key[1],
                "UQC": hsn_key[2],
                "Total Quantity": 0.0,
                "Total Value": 0.0,
                "Taxable Value": 0.0,
                "Integrated Tax Amount": 0.0,
                "Central Tax Amount": 0.0,
                "State/UT Tax Amount": 0.0,
                "Cess Amount": 0.0,
                "Rate": hsn_key[3],
                "HSN Type": hsn_key[4],
            }
        hsn_groups[hsn_key]["Total Quantity"] += round(float(record.get("qty", 0) or 0), 3)
        hsn_groups[hsn_key]["Total Value"] += invoice_value
        hsn_groups[hsn_key]["Taxable Value"] += taxable_value
        hsn_groups[hsn_key]["Integrated Tax Amount"] += round(float(record.get("igst", 0) or 0), 2)
        hsn_groups[hsn_key]["Central Tax Amount"] += round(float(record.get("cgst", 0) or 0), 2)
        hsn_groups[hsn_key]["State/UT Tax Amount"] += round(float(record.get("sgst", 0) or 0), 2)
    hsn_rows = list(hsn_groups.values())
    for row in hsn_rows:
        for key in ["Total Quantity", "Total Value", "Taxable Value", "Integrated Tax Amount", "Central Tax Amount", "State/UT Tax Amount", "Cess Amount"]:
            row[key] = round(row[key], 2)
    return {"b2b": b2b_rows, "b2cs": b2cs_rows, "hsn": hsn_rows, "skipped": skipped}

def write_sheet(ws, headers, rows):
    ws.append(headers)
    hf = PatternFill("solid", fgColor="0F2044")
    for cell in ws[1]:
        cell.font = Font(color="FFFFFF", bold=True, size=10)
        cell.fill = hf
        cell.alignment = Alignment(horizontal="center")
    for row in rows:
        ws.append([row.get(h, "") for h in headers])
    widths = []
    for idx, header in enumerate(headers, 1):
        max_len = len(str(header))
        for row in rows[:200]:
            max_len = max(max_len, len(str(row.get(header, ""))))
        widths.append(min(max(max_len + 2, 12), 28))
        ws.column_dimensions[openpyxl.utils.get_column_letter(idx)].width = widths[-1]

def compugst_workbook(records):
    data = compugst_export_rows(records)
    wb = openpyxl.Workbook()
    ws_b2b = wb.active
    ws_b2b.title = "B2B"
    b2b_headers = ["GSTIN/UIN", "Receiver Name", "Invoice Number", "Invoice Date", "Invoice Value", "Place Of Supply Code", "Place Of Supply", "Reverse Charge", "Rate", "Taxable Value", "Integrated Tax Amount", "Central Tax Amount", "State/UT Tax Amount", "Cess Amount"]
    write_sheet(ws_b2b, b2b_headers, data["b2b"])
    ws_b2cs = wb.create_sheet("B2CS")
    b2cs_headers = ["Type", "Place Of Supply Code", "Place Of Supply", "Rate", "Taxable Value", "Integrated Tax Amount", "Central Tax Amount", "State/UT Tax Amount", "Cess Amount", "Invoice Number", "Invoice Date", "Invoice Value"]
    write_sheet(ws_b2cs, b2cs_headers, data["b2cs"])
    ws_hsn = wb.create_sheet("HSN Summary")
    hsn_headers = ["HSN/SAC", "Description", "UQC", "Total Quantity", "Total Value", "Taxable Value", "Integrated Tax Amount", "Central Tax Amount", "State/UT Tax Amount", "Cess Amount", "Rate", "HSN Type"]
    write_sheet(ws_hsn, hsn_headers, data["hsn"])
    return wb, data

def parse_date_value(value):
    text = str(value or "").strip()
    if not text:
        return ""
    for fmt in ("%d.%m.%y", "%d.%m.%Y", "%d-%m-%Y", "%Y-%m-%d", "%d/%m/%Y", "%d/%m/%y"):
        try:
            return datetime.strptime(text, fmt).strftime("%d.%m.%y")
        except ValueError:
            pass
    return text

def parse_float_value(value):
    text = str(value or "").strip().replace(",", "")
    if not text:
        return 0.0
    try:
        return round(float(text), 2)
    except ValueError:
        return 0.0

def clean_header(value):
    return normalize_product_text(value).replace(" ", "_")

PURCHASE_HEADER_MAP = {
    "supplier_name": {"supplier", "supplier_name", "seller_name", "party_name", "party"},
    "supplier_gstin": {"supplier_gstin", "gstin", "seller_gstin", "party_gstin", "gstin_no"},
    "invoice_no": {"invoice_no", "invoice_number", "bill_no", "bill_number", "voucher_no"},
    "invoice_date": {"invoice_date", "date", "bill_date", "invoice_dt"},
    "taxable_value": {"taxable_value", "taxable_amount", "amount", "net_amount"},
    "cgst": {"cgst", "cgst_amount"},
    "sgst": {"sgst", "sgst_amount"},
    "igst": {"igst", "igst_amount"},
    "invoice_value": {"invoice_value", "total", "gross_total", "bill_amount", "total_amount"},
    "vendor_name": {"vendor", "client_name", "billflow_vendor", "billzet_vendor"}
}

def canonical_purchase_key(header):
    cleaned = clean_header(header)
    for canonical, synonyms in PURCHASE_HEADER_MAP.items():
        if cleaned in synonyms:
            return canonical
    return cleaned

def parse_purchase_file(file_storage):
    filename = (file_storage.filename or "").lower()
    rows = []
    if filename.endswith(".csv"):
        content = file_storage.read().decode("utf-8-sig")
        reader = csv.DictReader(content.splitlines())
        for row in reader:
            rows.append({canonical_purchase_key(k): v for k, v in row.items()})
    else:
        wb = openpyxl.load_workbook(file_storage, data_only=True)
        ws = wb.active
        raw_headers = [str(cell.value or "").strip() for cell in next(ws.iter_rows(min_row=1, max_row=1))]
        headers = [canonical_purchase_key(h) for h in raw_headers]
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not any(v is not None and str(v).strip() for v in row):
                continue
            rows.append({headers[i]: row[i] for i in range(min(len(headers), len(row)))})
    return rows

def vendor_lookup_by_name(ca_id):
    return {normalize_product_text(v[2]): v for v in get_vendors_for_ca(ca_id)}

def save_purchase_records(ca_id, source_file, parsed_rows):
    vendor_map = vendor_lookup_by_name(ca_id)
    batch = datetime.now().strftime("%Y%m%d%H%M%S")
    count = 0
    with db_connect() as c:
        for row in parsed_rows:
            supplier_name = str(row.get("supplier_name", "") or "").strip().title()
            if not supplier_name:
                continue
            vendor_name = normalize_product_text(row.get("vendor_name", ""))
            vendor = vendor_map.get(vendor_name) if vendor_name else None
            supplier_gstin = (clean_gstin(row.get("supplier_gstin", "")) or str(row.get("supplier_gstin", "") or "").strip().upper())
            invoice_no = str(row.get("invoice_no", "") or "").strip()
            invoice_date = parse_date_value(row.get("invoice_date", ""))
            taxable_value = parse_float_value(row.get("taxable_value", 0))
            cgst = parse_float_value(row.get("cgst", 0))
            sgst = parse_float_value(row.get("sgst", 0))
            igst = parse_float_value(row.get("igst", 0))
            invoice_value = parse_float_value(row.get("invoice_value", 0))
            if not invoice_value:
                invoice_value = round(taxable_value + cgst + sgst + igst, 2)
            c.execute("""INSERT INTO purchases(ca_id,vendor_id,supplier_name,supplier_gstin,invoice_no,invoice_date,taxable_value,cgst,sgst,igst,invoice_value,source_file,upload_batch)
                         VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                      (ca_id, vendor[0] if vendor else None, supplier_name, supplier_gstin, invoice_no, invoice_date, taxable_value, cgst, sgst, igst, invoice_value, source_file, batch))
            count += 1
    return batch, count

def get_purchases_for_ca(ca_id):
    with db_connect() as c:
        return c.execute("""SELECT p.*, v.name
                            FROM purchases p
                            LEFT JOIN vendors v ON v.id=p.vendor_id
                            WHERE p.ca_id=?
                            ORDER BY p.id DESC""",(ca_id,)).fetchall()

def purchase_row_to_record(row):
    return {
        "id": row[0],
        "ca_id": row[1],
        "vendor_id": row[2],
        "supplier_name": row[3],
        "supplier_gstin": row[4] or "",
        "invoice_no": row[5] or "",
        "invoice_date": row[6] or "",
        "taxable_value": float(row[7] or 0),
        "cgst": float(row[8] or 0),
        "sgst": float(row[9] or 0),
        "igst": float(row[10] or 0),
        "invoice_value": float(row[11] or 0),
        "source_file": row[12] or "",
        "upload_batch": row[13] or "",
        "created_at": row[14] or "",
        "vendor_name": row[15] or ""
    }

def reconcile_purchases(purchase_rows):
    records = [purchase_row_to_record(r) for r in purchase_rows]
    duplicates = {}
    for r in records:
        key = (r["supplier_gstin"], r["invoice_no"])
        if key[0] or key[1]:
            duplicates[key] = duplicates.get(key, 0) + 1
    for r in records:
        statuses = []
        if not clean_gstin(r["supplier_gstin"]):
            statuses.append("GSTIN missing/invalid")
        if duplicates.get((r["supplier_gstin"], r["invoice_no"]), 0) > 1:
            statuses.append("Duplicate invoice")
        expected_total = round(r["taxable_value"] + r["cgst"] + r["sgst"] + r["igst"], 2)
        if round(r["invoice_value"], 2) != expected_total:
            statuses.append("Tax mismatch")
        if not statuses:
            statuses.append("OK")
        r["recon_status"] = ", ".join(statuses)
    return records

# â”€â”€ Buyer helpers â”€â”€
def get_buyer(name,vendor_id=None):
    with db_connect() as c:
        if vendor_id is not None:
            row=c.execute("SELECT * FROM buyers WHERE vendor_id=? AND LOWER(name)=LOWER(?)",(vendor_id,name.strip())).fetchone()
            if row: return row
        return c.execute("SELECT * FROM buyers WHERE vendor_id IS NULL AND LOWER(name)=LOWER(?)",(name.strip(),)).fetchone()
def save_buyer(name,gstin,vendor_id=None,phone="",billing_address="",shipping_address="",state="",state_code=""):
    clean_name=name.strip().title()
    clean_gstin=gstin.strip().upper()
    with db_connect() as c:
        if vendor_id is not None:
            row=c.execute("SELECT id FROM buyers WHERE vendor_id=? AND LOWER(name)=LOWER(?)",(vendor_id,clean_name)).fetchone()
            if row:
                c.execute("""UPDATE buyers SET gstin=?,phone=?,billing_address=?,shipping_address=?,state=?,state_code=? WHERE id=?""",
                          (clean_gstin,phone.strip(),billing_address.strip(),shipping_address.strip(),state.strip(),state_code.strip(),row[0]))
                return row[0]
            cur=c.execute("""INSERT INTO buyers(name,gstin,phone,vendor_id,billing_address,shipping_address,state,state_code) VALUES(?,?,?,?,?,?,?,?)""",
                          (clean_name,clean_gstin,phone.strip(),vendor_id,billing_address.strip(),shipping_address.strip(),state.strip(),state_code.strip()))
            return cur.lastrowid
        row=c.execute("SELECT id FROM buyers WHERE vendor_id IS NULL AND LOWER(name)=LOWER(?)",(clean_name,)).fetchone()
        if row:
            c.execute("""UPDATE buyers SET gstin=?,phone=?,billing_address=?,shipping_address=?,state=?,state_code=? WHERE id=?""",
                      (clean_gstin,phone.strip(),billing_address.strip(),shipping_address.strip(),state.strip(),state_code.strip(),row[0]))
            return row[0]
        cur=c.execute("""INSERT INTO buyers(name,gstin,phone,vendor_id,billing_address,shipping_address,state,state_code) VALUES(?,?,?,?,?,?,?,?)""",
                      (clean_name,clean_gstin,phone.strip(),None,billing_address.strip(),shipping_address.strip(),state.strip(),state_code.strip()))
        return cur.lastrowid

# â”€â”€ HSN helpers â”€â”€
def clean_hsn_code(value):
    code = re.sub(r"\D", "", value or "")
    return code if 4 <= len(code) <= 8 else ""

def get_hsn(hsn_code):
    with db_connect() as c: row=c.execute("SELECT * FROM hsn_codes WHERE hsn_code=?",(hsn_code,)).fetchone()
    return row or ("99999999","General goods",9.0,9.0)
def get_all_hsn():
    with db_connect() as c: return c.execute("SELECT * FROM hsn_codes ORDER BY hsn_code").fetchall()
def hsn_exists(hsn_code):
    code = clean_hsn_code(hsn_code)
    if not code:
        return False
    with db_connect() as c:
        return bool(c.execute("SELECT 1 FROM hsn_codes WHERE hsn_code=?", (code,)).fetchone())
def save_hsn_code(hsn_code, description, cgst_rate=9.0, sgst_rate=9.0):
    code = clean_hsn_code(hsn_code)
    if not code:
        raise ValueError("HSN code must be 4 to 8 digits.")
    desc = (description or "General goods").strip()
    cgst = round(float(cgst_rate or 0), 2)
    sgst = round(float(sgst_rate or 0), 2)
    if cgst < 0 or sgst < 0:
        raise ValueError("GST rates cannot be negative.")
    with db_connect() as c:
        c.execute("""INSERT INTO hsn_codes(hsn_code,description,cgst_rate,sgst_rate)
                     VALUES(?,?,?,?)
                     ON CONFLICT(hsn_code) DO UPDATE SET description=excluded.description,cgst_rate=excluded.cgst_rate,sgst_rate=excluded.sgst_rate""",
                  (code, desc, cgst, sgst))
    return code

def normalize_product_text(text):
    cleaned = re.sub(r"[^a-z0-9\s]", " ", (text or "").lower())
    return " ".join(cleaned.split())

def get_products_for_vendor(vendor_id):
    with db_connect() as c:
        return c.execute("""SELECT vp.*, hc.description, hc.cgst_rate, hc.sgst_rate
                            FROM vendor_products vp
                            LEFT JOIN hsn_codes hc ON hc.hsn_code=vp.hsn_code
                            WHERE vp.vendor_id=? AND vp.is_active=1
                            ORDER BY vp.name""", (vendor_id,)).fetchall()

def save_vendor_product(vendor_id, name, hsn_code, unit="NOS", aliases=""):
    with db_connect() as c:
        c.execute("""INSERT INTO vendor_products(vendor_id,name,aliases,unit,hsn_code)
                     VALUES(?,?,?,?,?)
                     ON CONFLICT(vendor_id,name) DO UPDATE SET aliases=excluded.aliases, unit=excluded.unit, hsn_code=excluded.hsn_code, is_active=1""",
                  (vendor_id, name.strip().title(), aliases.strip().lower(), (unit or "NOS").strip().upper(), hsn_code.strip()))

def find_product_for_vendor(vendor_id, item_text):
    if not vendor_id:
        return None
    norm_item = normalize_product_text(item_text)
    if not norm_item:
        return None
    best = None
    best_score = 0
    for row in get_products_for_vendor(vendor_id):
        name = row[2]
        aliases = row[3] or ""
        candidates = [normalize_product_text(name)] + [normalize_product_text(alias) for alias in aliases.split(",") if alias.strip()]
        for candidate in candidates:
            if not candidate:
                continue
            score = 0
            if norm_item == candidate:
                score = 100
            elif candidate in norm_item or norm_item in candidate:
                score = len(candidate)
            else:
                item_tokens = set(norm_item.split())
                candidate_tokens = set(candidate.split())
                overlap = item_tokens & candidate_tokens
                if overlap:
                    score = len(" ".join(sorted(overlap)))
            if score > best_score:
                best = row
                best_score = score
    return best if best_score > 0 else None

STATE_CODES = {
    "01":"Jammu and Kashmir","02":"Himachal Pradesh","03":"Punjab","04":"Chandigarh","05":"Uttarakhand",
    "06":"Haryana","07":"Delhi","08":"Rajasthan","09":"Uttar Pradesh","10":"Bihar","11":"Sikkim",
    "12":"Arunachal Pradesh","13":"Nagaland","14":"Manipur","15":"Mizoram","16":"Tripura","17":"Meghalaya",
    "18":"Assam","19":"West Bengal","20":"Jharkhand","21":"Odisha","22":"Chhattisgarh","23":"Madhya Pradesh",
    "24":"Gujarat","26":"Dadra and Nagar Haveli and Daman and Diu","27":"Maharashtra","29":"Karnataka",
    "30":"Goa","31":"Lakshadweep","32":"Kerala","33":"Tamil Nadu","34":"Puducherry","35":"Andaman and Nicobar Islands",
    "36":"Telangana","37":"Andhra Pradesh","38":"Ladakh"
}

def gst_state_code(gstin="", explicit_code=""):
    explicit = re.sub(r"\D", "", explicit_code or "")
    if len(explicit) == 2:
        return explicit
    clean_gstin = (gstin or "").strip().upper()
    return clean_gstin[:2] if re.match(r"^\d{2}[A-Z0-9]{13}$", clean_gstin) else ""

def gst_state_name(code="", explicit_name=""):
    if explicit_name:
        return explicit_name.strip()
    return STATE_CODES.get(code, "")

def amount_in_words(amount):
    units = ["","One","Two","Three","Four","Five","Six","Seven","Eight","Nine","Ten","Eleven","Twelve","Thirteen","Fourteen","Fifteen","Sixteen","Seventeen","Eighteen","Nineteen"]
    tens = ["","","Twenty","Thirty","Forty","Fifty","Sixty","Seventy","Eighty","Ninety"]
    def words_upto_999(n):
        parts = []
        if n >= 100:
            parts.append(units[n // 100])
            parts.append("Hundred")
            n %= 100
        if n >= 20:
            parts.append(tens[n // 10])
            n %= 10
        if 0 < n < 20:
            parts.append(units[n])
        return " ".join(p for p in parts if p)
    def indian_words(n):
        if n == 0:
            return "Zero"
        parts = []
        crore = n // 10000000
        n %= 10000000
        lakh = n // 100000
        n %= 100000
        thousand = n // 1000
        n %= 1000
        hundred_chunk = n
        if crore:
            parts.append(f"{words_upto_999(crore)} Crore")
        if lakh:
            parts.append(f"{words_upto_999(lakh)} Lakh")
        if thousand:
            parts.append(f"{words_upto_999(thousand)} Thousand")
        if hundred_chunk:
            parts.append(words_upto_999(hundred_chunk))
        return " ".join(parts)
    rupees = int(amount)
    paise = int(round((amount - rupees) * 100))
    text = f"{indian_words(rupees)} Rupees"
    if paise:
        text += f" and {indian_words(paise)} Paise"
    return text + " Only"

# â”€â”€ Pending helpers â”€â”€
BUYER_FLOW_FIELDS = ["details"]

def clean_gstin(value):
    upper = (value or "").upper().strip()
    is_gstin = bool(re.match(r"^[0-9]{2}[A-Z]{5}[0-9]{4}[A-Z][1-9A-Z]Z[0-9A-Z]$", upper))
    is_nil = upper in ["NILL", "NIL", "NO", "NAHI", "0", "UNREGISTERED"]
    if is_gstin:
        return upper
    if is_nil:
        return "UNREGISTERED"
    return None

def clean_phone(value):
    digits = re.sub(r"\D", "", value or "")
    return digits[-10:] if len(digits) >= 10 else None

def clean_state_code(value):
    digits = re.sub(r"\D", "", value or "")
    if len(digits) == 2 and digits in STATE_CODES:
        return digits
    return None

def buyer_state_name_from_code(code):
    return STATE_CODES.get(code or "", "")

def buyer_record_to_data(row):
    return {"id": row[0], "name": row[1], "gstin": row[2] or "UNREGISTERED", "phone": row[3] or "", "vendor_id": row[4], "billing_address": row[5] or "", "shipping_address": row[6] or "", "state": row[7] or "", "state_code": row[8] or ""}

def apply_buyer_defaults(buyer_data, vendor=None):
    gstin = (buyer_data.get("gstin") or "").strip().upper()
    if buyer_data.get("billing_address") and not buyer_data.get("shipping_address"):
        buyer_data["shipping_address"] = buyer_data["billing_address"]
    if gstin and gstin != "UNREGISTERED":
        state_code = gst_state_code(gstin)
        if state_code:
            buyer_data["state_code"] = state_code
            buyer_data["state"] = buyer_state_name_from_code(state_code)
    elif vendor:
        vendor_state_code = gst_state_code(vendor[3] if len(vendor) > 3 else "", vendor[11] if len(vendor) > 11 else "")
        if vendor_state_code and not buyer_data.get("state_code"):
            buyer_data["state_code"] = vendor_state_code
            buyer_data["state"] = buyer_state_name_from_code(vendor_state_code) or (vendor[10] if len(vendor) > 10 else "")
    return buyer_data

def buyer_missing_fields(data):
    missing = []
    if not data.get("gstin") or not data.get("billing_address") or not data.get("phone"):
        missing.append("details")
    return missing

def buyer_prompt(field, buyer_name, current):
    if field == "details":
        return (
            f"{buyer_name} is a new buyer.\n\n"
            "Send details in one message:\n"
            "GSTIN, Address, Phone\n\n"
            "Example:\n"
            "22ABCDE1234F1Z5, Shop No. 12 Raipur, 9827151109\n\n"
            "If no GSTIN:\n"
            "NILL, Shop No. 12 Raipur, 9827151109"
        )
    return "Send buyer details: GSTIN, Address, Phone"

def parse_buyer_details_message(message):
    msg = (message or "").strip()
    parts = [p.strip() for p in msg.split(",") if p.strip()]
    if len(parts) >= 3:
        gstin = clean_gstin(parts[0])
        phone = clean_phone(parts[-1])
        address = ", ".join(parts[1:-1]).strip()
        if gstin and len(address) >= 5 and phone:
            return {"gstin": gstin, "billing_address": address, "shipping_address": address, "phone": phone}
    gstin_match = re.search(r"\b(?:\d{2}[A-Z]{5}\d{4}[A-Z][1-9A-Z]Z[0-9A-Z]|NILL|NIL|NO|UNREGISTERED)\b", msg, re.IGNORECASE)
    phone = clean_phone(msg)
    if not gstin_match or not phone:
        return None
    gstin = clean_gstin(gstin_match.group(0))
    address = msg
    address = re.sub(re.escape(gstin_match.group(0)), "", address, flags=re.IGNORECASE)
    address = re.sub(r"\b\d{10}\b", "", address)
    address = re.sub(r"[,|/]+", " ", address).strip()
    if gstin and len(address) >= 5:
        return {"gstin": gstin, "billing_address": address, "shipping_address": address, "phone": phone}
    return None

def save_buyer_flow(sender, raw_msg, parsed, buyer_data, current_field):
    payload = {"mode": "buyer_onboarding", "parsed": parsed, "buyer_data": buyer_data, "current_field": current_field}
    with db_connect() as c:
        existing = c.execute("SELECT id FROM pending WHERE sender=? ORDER BY id DESC LIMIT 1", (sender,)).fetchone()
        if existing:
            c.execute("UPDATE pending SET raw_msg=?, parsed_json=? WHERE id=?", (raw_msg, json.dumps(payload), existing[0]))
        else:
            c.execute("INSERT INTO pending(sender,raw_msg,parsed_json) VALUES(?,?,?)", (sender, raw_msg, json.dumps(payload)))

def start_or_resume_buyer_flow(sender, raw_msg, parsed, vendor, buyer_row=None, buyer_gstin=None):
    buyer_data = buyer_record_to_data(buyer_row) if buyer_row else {"name": parsed["buyer_name"], "gstin": buyer_gstin or "", "phone": "", "vendor_id": vendor[0] if vendor else None, "billing_address": "", "shipping_address": "", "state": "", "state_code": ""}
    if buyer_gstin: buyer_data["gstin"] = buyer_gstin
    apply_buyer_defaults(buyer_data, vendor)
    missing = buyer_missing_fields(buyer_data)
    if not missing:
        save_buyer(buyer_data["name"], buyer_data["gstin"], vendor_id=buyer_data.get("vendor_id"), phone=buyer_data.get("phone", ""), billing_address=buyer_data.get("billing_address", ""), shipping_address=buyer_data.get("shipping_address", ""), state=buyer_data.get("state", ""), state_code=buyer_data.get("state_code", ""))
        pending = get_pending(sender)
        if pending: delete_pending(pending[0])
        return _build_bill(parsed, buyer_data["gstin"], sender, vendor)
    current_field = missing[0]
    save_buyer_flow(sender, raw_msg, parsed, buyer_data, current_field)
    return buyer_prompt(current_field, buyer_data["name"], buyer_data)

def handle_buyer_pending(sender, message, pending, vendor):
    payload = json.loads(pending[3])
    if payload.get("mode") != "buyer_onboarding": return None
    buyer_data = payload.get("buyer_data", {})
    parsed = payload.get("parsed", {})
    current_field = payload.get("current_field", "gstin")
    msg = message.strip()
    legacy_fields = {"gstin", "billing_address", "shipping_address", "phone", "state_code"}
    if current_field in legacy_fields:
        details = parse_buyer_details_message(msg)
        if not details:
            save_buyer_flow(sender, pending[2], parsed, buyer_data, "details")
            return buyer_prompt("details", buyer_data.get("name", "Buyer"), buyer_data)
        buyer_data.update(details)
        apply_buyer_defaults(buyer_data, vendor)
    elif current_field == "details":
        details = parse_buyer_details_message(msg)
        if not details:
            return (
                "Please send buyer details in one message:\n"
                "GSTIN, Address, Phone\n\n"
                "Example:\n"
                "22ABCDE1234F1Z5, Shop No. 12 Raipur, 9827151109\n\n"
                "If no GSTIN:\n"
                "NILL, Shop No. 12 Raipur, 9827151109"
            )
        buyer_data.update(details)
        apply_buyer_defaults(buyer_data, vendor)
    next_missing = buyer_missing_fields(buyer_data)
    if next_missing:
        next_field = next_missing[0]
        save_buyer_flow(sender, pending[2], parsed, buyer_data, next_field)
        return buyer_prompt(next_field, buyer_data["name"], buyer_data)
    save_buyer(buyer_data["name"], buyer_data["gstin"], vendor_id=buyer_data.get("vendor_id"), phone=buyer_data.get("phone", ""), billing_address=buyer_data.get("billing_address", ""), shipping_address=buyer_data.get("shipping_address", ""), state=buyer_data.get("state", ""), state_code=buyer_data.get("state_code", ""))
    delete_pending(pending[0])
    return _build_bill(parsed, buyer_data["gstin"], sender, vendor)

def save_pending(sender,raw_msg,parsed):
    with db_connect() as c: c.execute("INSERT INTO pending(sender,raw_msg,parsed_json) VALUES(?,?,?)",(sender,raw_msg,json.dumps(parsed)))
def get_pending(sender):
    with db_connect() as c: return c.execute("SELECT * FROM pending WHERE sender=? ORDER BY id DESC LIMIT 1",(sender,)).fetchone()
def delete_pending(pid):
    with db_connect() as c: c.execute("DELETE FROM pending WHERE id=?",(pid,))

def delete_pending_for_sender(sender):
    with db_connect() as c: c.execute("DELETE FROM pending WHERE sender=?",(sender,))

# â”€â”€ Vendor helpers â”€â”€
def get_vendor(sender):
    with db_connect() as c: return c.execute("SELECT * FROM vendors WHERE sender=?",(sender,)).fetchone()
def save_vendor(sender,name,gstin,phone,ca_phone,ca_id=None,address="Raipur (C.G.)",email="",state="",state_code="",bank_name="",bank_account_no="",bank_ifsc="",terms_text=""):
    with db_connect() as c:
        existing = c.execute("SELECT id FROM vendors WHERE sender=?", (sender,)).fetchone()
        clean_name = name.strip().title()
        clean_gstin = gstin.strip().upper()
        clean_address = address.strip()
        clean_phone = phone.strip()
        clean_ca_phone = ca_phone.strip()
        clean_email = email.strip()
        clean_state = state.strip()
        clean_state_code = state_code.strip()
        clean_bank_name = bank_name.strip()
        clean_bank_account_no = bank_account_no.strip()
        clean_bank_ifsc = bank_ifsc.strip().upper()
        clean_terms_text = terms_text.strip()
        if existing:
            c.execute("""UPDATE vendors
                         SET name=?,gstin=?,address=?,phone=?,ca_phone=?,ca_id=?,email=?,state=?,state_code=?,bank_name=?,bank_account_no=?,bank_ifsc=?,terms_text=?
                         WHERE sender=?""",
                      (clean_name,clean_gstin,clean_address,clean_phone,clean_ca_phone,ca_id,clean_email,clean_state,clean_state_code,clean_bank_name,clean_bank_account_no,clean_bank_ifsc,clean_terms_text,sender))
        else:
            c.execute("""INSERT INTO vendors(sender,name,gstin,address,phone,ca_phone,ca_id,email,state,state_code,bank_name,bank_account_no,bank_ifsc,terms_text)
                         VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                      (sender,clean_name,clean_gstin,clean_address,clean_phone,clean_ca_phone,ca_id,clean_email,clean_state,clean_state_code,clean_bank_name,clean_bank_account_no,clean_bank_ifsc,clean_terms_text))

def restart_registration(sender):
    REGISTERING.pop(sender, None)
    delete_pending_for_sender(sender)
    REGISTERING[sender] = {"step": 1, "data": {}}
    return "Registration restarted.\n\nStep 1/4: Send your firm name.\nExample: Moolchand Polymers"
def update_vendor(vendor_id, name, gstin, phone, address="", email="", state="", state_code="", bank_name="", bank_account_no="", bank_ifsc="", terms_text=""):
    with db_connect() as c:
        c.execute("""UPDATE vendors
                     SET name=?,gstin=?,phone=?,address=?,email=?,state=?,state_code=?,bank_name=?,bank_account_no=?,bank_ifsc=?,terms_text=?
                     WHERE id=?""",
                  (name.strip().title(),gstin.strip().upper() or "UNREGISTERED",phone.strip(),address.strip(),email.strip(),state.strip(),state_code.strip(),bank_name.strip(),bank_account_no.strip(),bank_ifsc.strip().upper(),terms_text.strip(),vendor_id))
def set_vendor_ca_link(vendor_id, ca_id, ca_phone=None):
    ca_phone_value = ca_phone
    if ca_id and not ca_phone_value:
        ca = get_ca_by_id(ca_id)
        if ca and ca[4]:
            clean = re.sub(r"\D", "", ca[4])[-10:]
            ca_phone_value = f"whatsapp:+91{clean}" if clean else ca[4]
    with db_connect() as c:
        c.execute("UPDATE vendors SET ca_id=?, ca_phone=COALESCE(?,ca_phone) WHERE id=?", (ca_id, ca_phone_value, vendor_id))
def get_vendors_for_ca(ca_id):
    with db_connect() as c: return c.execute("SELECT * FROM vendors WHERE ca_id=? ORDER BY name",(ca_id,)).fetchall()
def get_all_vendors():
    with db_connect() as c: return c.execute("SELECT * FROM vendors ORDER BY name").fetchall()
def get_vendor_by_id(vendor_id):
    with db_connect() as c: return c.execute("SELECT * FROM vendors WHERE id=?", (vendor_id,)).fetchone()
def get_bill_counts_for_vendor(vendor_id):
    with db_connect() as c:
        total = c.execute("SELECT COUNT(*) FROM bills WHERE vendor_id=?", (vendor_id,)).fetchone()[0]
        linked = c.execute("SELECT COUNT(*) FROM bills WHERE vendor_id=? AND ca_id IS NOT NULL", (vendor_id,)).fetchone()[0]
    return total, linked
def get_manageable_vendors_for_ca(ca):
    ca_id = ca[0]
    ca_phone = re.sub(r"\D", "", ca[4] or "")[-10:]
    rows = get_all_vendors()
    manageable = []
    for row in rows:
        row_ca_phone = re.sub(r"\D", "", row[6] or "")[-10:]
        if row[7] == ca_id or (ca_phone and row_ca_phone == ca_phone):
            manageable.append(row)
    manageable.sort(key=lambda r: ((r[2] or "").lower(), r[0]))
    return manageable
def can_manage_vendor(ca, vendor_row):
    if not ca or not vendor_row:
        return False
    if vendor_row[7] == ca[0]:
        return True
    ca_phone = re.sub(r"\D", "", ca[4] or "")[-10:]
    vendor_ca_phone = re.sub(r"\D", "", vendor_row[6] or "")[-10:]
    return bool(ca_phone and vendor_ca_phone == ca_phone)

# â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
# REGISTRATION
# â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
REGISTERING={}
def handle_registration(sender,message):
    msg=message.strip()
    if sender not in REGISTERING:
        REGISTERING[sender]={"step":1,"data":{}}
        return "Welcome to BillZet.\n\nOne-time registration first.\n\nStep 1/4: Send your firm name.\nExample: Moolchand Polymers"
    state=REGISTERING[sender]; step=state["step"]
    if step==1:
        state["data"]["name"]=msg.title(); state["step"]=2
        return f"Firm: {msg.title()}\n\nStep 2/4: Send your GSTIN.\nExample: 22AENPJ5428A1ZX\nIf you do not have GSTIN, send NILL."
    if step==2:
        upper=msg.upper().strip()
        is_gstin=bool(re.match(r"^[0-9]{2}[A-Z]{5}[0-9]{4}[A-Z][1-9A-Z]Z[0-9A-Z]$",upper))
        is_nil=upper in ["NILL","NIL","NO","NAHI"]
        if not is_gstin and not is_nil: return "GSTIN should be 15 characters.\nSend GSTIN again, or send NILL if unregistered."
        state["data"]["gstin"]=upper if is_gstin else "UNREGISTERED"; state["step"]=3
        return "Step 3/4: Send your mobile number.\nExample: 9525413875"
    if step==3:
        phone=re.sub(r"\D","",msg)
        if len(phone)<10: return "Please send a valid 10-digit mobile number."
        state["data"]["phone"]=phone[-10:]; state["step"]=4
        return "Step 4/4: Send your CA mobile number.\nBills will be forwarded to them.\nExample: 9826XXXXXX"
    if step==4:
        ca_phone=re.sub(r"\D","",msg)
        if len(ca_phone)<10: return "Please send a valid 10-digit CA number."
        ca_phone=ca_phone[-10:]; d=state["data"]
        ca=get_ca_by_phone(ca_phone); ca_id=ca[0] if ca else None
        save_vendor(sender=sender,name=d["name"],gstin=d["gstin"],phone=d["phone"],ca_phone=f"whatsapp:+91{ca_phone}",ca_id=ca_id)
        del REGISTERING[sender]
        return f"Registration complete.\n\nFirm: {d['name']}\nGSTIN: {d['gstin']}\nCA: +91{ca_phone}\n\nSend bills in this format:\n\n{MULTI_ITEM_EXAMPLE}\n\nSend 'template' for sample format. Send 'register' to restart registration."
    return "Something went wrong. Send 'register' to start again."

# â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
# PARSER
# â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
def parse_message(message, vendor=None):
    today=datetime.now().strftime("%d.%m.%y"); msg=message.strip().lower()
    numbers=re.findall(r"\d+(?:\.\d+)?",msg)
    if len(numbers)<2: return None
    date_match=re.search(r"\d{1,2}[.\-/]\d{1,2}[.\-/]\d{2,4}",message)
    if date_match:
        raw=date_match.group(0).replace("-",".").replace("/","."); parts=raw.split(".")
        date_str=f"{parts[0].zfill(2)}.{parts[1].zfill(2)}.{parts[2][-2:]}"
    elif "aaj" in msg or "today" in msg: date_str=today
    else: date_str=today
    buyer_match=re.search(r"^(.+?)\s+ko\b",msg,re.IGNORECASE)
    if not buyer_match: return None
    buyer_name=buyer_match.group(1).strip().title()
    date_digits=re.findall(r"\d+",date_match.group(0)) if date_match else []
    clean_numbers=[n for n in numbers if n not in date_digits]
    if len(clean_numbers)<2: return None
    qty=float(clean_numbers[0]); rate=float(clean_numbers[1])
    item_match=re.search(r"\d+\s+([a-zA-Z]+(?:\s+[a-zA-Z]+)?)\s+(?:becha|diya|sell|sold|bech)",msg,re.IGNORECASE)
    if item_match:
        item=item_match.group(1).strip().title()
        if item.lower() in ["ko","rate","ka","ki","ke"]: item="Goods"
    else: item="Goods"
    product = find_product_for_vendor(vendor[0], item) if vendor else None
    hsn_code = product[5] if product else "99999999"
    unit = product[4] if product and product[4] else "NOS"
    item_name = product[2] if product else item
    return {"buyer_name":buyer_name,"item":item_name,"hsn_code":hsn_code,"qty":qty,"rate":rate,"date":date_str,"unit":unit}

# â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
# CALCULATOR
# â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
def calculate(parsed,buyer_gstin,invoice_no,vendor=None,buyer=None):
    hsn_row=get_hsn(parsed["hsn_code"])
    base_cgst_rate=hsn_row[2]
    base_sgst_rate=hsn_row[3]
    total_gst_rate=round(base_cgst_rate + base_sgst_rate, 2)
    qty=float(parsed.get("qty", 0))
    rate=float(parsed.get("rate", 0))
    discount=round(float(parsed.get("discount", 0) or 0), 2)
    subtotal=round(qty * rate, 2)
    taxable_value=max(round(subtotal - discount, 2), 0.0)

    seller_gstin = vendor[3] if vendor else ""
    seller_state_code = gst_state_code(seller_gstin, vendor[11] if vendor and len(vendor) > 11 else "")
    seller_state = gst_state_name(seller_state_code, vendor[10] if vendor and len(vendor) > 10 else "")

    buyer_state_code = gst_state_code(buyer_gstin, buyer[8] if buyer and len(buyer) > 8 else "")
    buyer_state = gst_state_name(buyer_state_code, buyer[7] if buyer and len(buyer) > 7 else "")
    if not buyer_state_code and seller_state_code:
        buyer_state_code = seller_state_code
        buyer_state = buyer_state or seller_state

    same_state = bool(seller_state_code) and seller_state_code == buyer_state_code
    is_interstate = bool(seller_state_code and buyer_state_code and seller_state_code != buyer_state_code)

    cgst_rate = base_cgst_rate if same_state else 0.0
    sgst_rate = base_sgst_rate if same_state else 0.0
    igst_rate = total_gst_rate if is_interstate else 0.0

    cgst = round(taxable_value * cgst_rate / 100, 2)
    sgst = round(taxable_value * sgst_rate / 100, 2)
    igst = round(taxable_value * igst_rate / 100, 2)
    invoice_value = round(taxable_value + cgst + sgst + igst, 2)

    return {
        "invoice_no":invoice_no,
        "date":parsed["date"],
        "buyer_name":parsed["buyer_name"],
        "buyer_gstin":buyer_gstin,
        "item":parsed["item"],
        "hsn_code":parsed["hsn_code"],
        "qty":qty,
        "rate":rate,
        "amount":taxable_value,
        "subtotal":subtotal,
        "discount":discount,
        "taxable_value":taxable_value,
        "cgst_rate":cgst_rate,
        "sgst_rate":sgst_rate,
        "igst_rate":igst_rate,
        "cgst":cgst,
        "sgst":sgst,
        "igst":igst,
        "seller_state":seller_state,
        "seller_state_code":seller_state_code,
        "buyer_state":buyer_state,
        "buyer_state_code":buyer_state_code,
        "place_of_supply":buyer_state or seller_state,
        "place_of_supply_code":buyer_state_code or seller_state_code,
        "invoice_value":invoice_value,
        "amount_words":amount_in_words(invoice_value),
        "reverse_charge":"No"
    }

# â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
# PDF GENERATOR
# â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
def make_pdf(bill,vendor):
    if not PDF_OK: return ""
    v_name=vendor[2] if vendor else "Unknown Vendor"
    v_gstin=vendor[3] if vendor else "UNREGISTERED"
    v_address=vendor[4] if vendor else "Raipur (C.G.)"
    v_phone=vendor[5] if vendor else ""
    v_email=vendor[9] if vendor and len(vendor)>9 else ""
    v_state=vendor[10] if vendor and len(vendor)>10 else ""
    v_bank_name=vendor[12] if vendor and len(vendor)>12 else ""
    v_bank_account=vendor[13] if vendor and len(vendor)>13 else ""
    v_bank_ifsc=vendor[14] if vendor and len(vendor)>14 else ""
    v_terms=vendor[15] if vendor and len(vendor)>15 else ""
    buyer_address=bill.get("billing_address","")
    ship_address=bill.get("shipping_address","") or buyer_address
    buyer_phone=bill.get("buyer_phone","")
    buyer_state=bill.get("buyer_state","")
    place_of_supply=bill.get("place_of_supply","")
    amount_words_text=bill.get("amount_words") or amount_in_words(bill["invoice_value"])
    is_igst=bool(bill.get("igst",0))
    os.makedirs("bills",exist_ok=True)
    path=f"bills/{bill['invoice_no']}.pdf"
    doc=SimpleDocTemplate(path,pagesize=A4,leftMargin=15*mm,rightMargin=15*mm,topMargin=10*mm,bottomMargin=10*mm)
    story=[]
    def s(name,**kw): return ParagraphStyle(name,**kw)
    nav=colors.HexColor("#0f2044")
    light=colors.HexColor("#f5f1e8")
    ls=s("ls",fontSize=9,fontName="Helvetica",leading=11)
    rs=s("rs",fontSize=9,fontName="Helvetica",alignment=TA_RIGHT,leading=11)
    rb=s("rb",fontSize=10,fontName="Helvetica-Bold",alignment=TA_RIGHT,leading=12)
    header=Table([
        [Paragraph(f"<b>{escape(v_name)}</b>", s("hn",fontSize=17,fontName="Helvetica-Bold",alignment=TA_CENTER,textColor=nav,leading=20))],
        [Paragraph(escape(v_address or "-"), s("ha",fontSize=9,fontName="Helvetica",alignment=TA_CENTER,leading=11))],
        [Paragraph(f"Phone: {escape(v_phone or '-')}  |  Email: {escape(v_email or '-')}", s("hb",fontSize=9,fontName="Helvetica",alignment=TA_CENTER,leading=11))],
        [Paragraph(f"GSTIN: {escape(v_gstin or '-')}  |  State: {escape(v_state or '-')}", s("hc",fontSize=9,fontName="Helvetica",alignment=TA_CENTER,leading=11))],
    ], colWidths=[180*mm])
    header.setStyle(TableStyle([
        ("VALIGN",(0,0),(-1,-1),"TOP"),
        ("TOPPADDING",(0,0),(-1,-1),0),
        ("BOTTOMPADDING",(0,0),(-1,-1),0),
        ("LEFTPADDING",(0,0),(-1,-1),4),
        ("RIGHTPADDING",(0,0),(-1,-1),4),
    ]))
    story+=[
        header,
        Spacer(1,2*mm),
        Paragraph("<b>TAX INVOICE</b>",s("ti",fontSize=12,fontName="Helvetica-Bold",alignment=TA_CENTER,textColor=nav)),
        Spacer(1,3*mm)
    ]
    meta_rows=[
        [Paragraph("<b>Invoice No.</b>",ls), Paragraph(bill["invoice_no"],ls), Paragraph("<b>Date</b>",ls), Paragraph(bill["date"],ls)],
        [Paragraph("<b>Buyer GSTIN</b>",ls), Paragraph(bill["buyer_gstin"] or "-",ls), Paragraph("<b>Place of Supply</b>",ls), Paragraph(place_of_supply or "-",ls)],
        [Paragraph("<b>Reverse Charge</b>",ls), Paragraph(bill.get("reverse_charge","No"),ls), Paragraph("<b>State Code</b>",ls), Paragraph(bill.get("place_of_supply_code","-") or "-",ls)]
    ]
    meta=Table(meta_rows,colWidths=[33*mm,57*mm,33*mm,57*mm])
    meta.setStyle(TableStyle([("BOX",(0,0),(-1,-1),0.6,colors.black),("INNERGRID",(0,0),(-1,-1),0.4,colors.black),("BACKGROUND",(0,0),(-1,-1),light),("VALIGN",(0,0),(-1,-1),"TOP"),("TOPPADDING",(0,0),(-1,-1),5),("BOTTOMPADDING",(0,0),(-1,-1),5),("LEFTPADDING",(0,0),(-1,-1),6)]))
    story+=[meta,Spacer(1,3*mm)]
    party_rows=[[
        Paragraph(f"<b>Bill To</b><br/>{bill['buyer_name']}<br/>{buyer_address or '-'}<br/>Contact: {buyer_phone or '-'}<br/>State: {buyer_state or '-'}",ls),
        Paragraph(f"<b>Ship To</b><br/>{bill['buyer_name']}<br/>{ship_address or '-'}<br/>Contact: {buyer_phone or '-'}<br/>State: {buyer_state or '-'}",ls)
    ]]
    party=Table(party_rows,colWidths=[90*mm,90*mm])
    party.setStyle(TableStyle([("BOX",(0,0),(-1,-1),0.6,colors.black),("INNERGRID",(0,0),(-1,-1),0.4,colors.black),("VALIGN",(0,0),(-1,-1),"TOP"),("TOPPADDING",(0,0),(-1,-1),6),("BOTTOMPADDING",(0,0),(-1,-1),6),("LEFTPADDING",(0,0),(-1,-1),6)]))
    story+=[party,Spacer(1,3*mm)]
    if is_igst:
        rows=[["#","Description","HSN/SAC","Qty","Unit","Rate","Taxable Value",f"IGST {bill['igst_rate']:.0f}%","Total"]]
        rows.append(["1",bill["item"],bill["hsn_code"],str(bill["qty"]),bill.get("unit","NOS"),f"{bill['rate']:,.2f}",f"{bill.get('taxable_value', bill['amount']):,.2f}",f"{bill.get('igst',0):,.2f}",f"{bill['invoice_value']:,.2f}"])
        item_widths=[10*mm,46*mm,22*mm,14*mm,16*mm,20*mm,26*mm,22*mm,24*mm]
    else:
        rows=[["#","Description","HSN/SAC","Qty","Unit","Rate","Taxable Value",f"CGST {bill['cgst_rate']:.0f}%",f"SGST {bill['sgst_rate']:.0f}%","Total"]]
        rows.append(["1",bill["item"],bill["hsn_code"],str(bill["qty"]),bill.get("unit","NOS"),f"{bill['rate']:,.2f}",f"{bill.get('taxable_value', bill['amount']):,.2f}",f"{bill['cgst']:,.2f}",f"{bill['sgst']:,.2f}",f"{bill['invoice_value']:,.2f}"])
        item_widths=[10*mm,40*mm,20*mm,12*mm,14*mm,18*mm,22*mm,16*mm,16*mm,20*mm]
    items=Table(rows,colWidths=item_widths,repeatRows=1)
    items.setStyle(TableStyle([("BOX",(0,0),(-1,-1),0.6,colors.black),("INNERGRID",(0,0),(-1,-1),0.35,colors.black),("BACKGROUND",(0,0),(-1,0),nav),("TEXTCOLOR",(0,0),(-1,0),colors.white),("FONTNAME",(0,0),(-1,0),"Helvetica-Bold"),("FONTSIZE",(0,0),(-1,-1),8),("VALIGN",(0,0),(-1,-1),"MIDDLE"),("ALIGN",(0,0),(0,-1),"CENTER"),("ALIGN",(2,1),(-1,-1),"RIGHT"),("TOPPADDING",(0,0),(-1,-1),4),("BOTTOMPADDING",(0,0),(-1,-1),4),("LEFTPADDING",(0,0),(-1,-1),4),("RIGHTPADDING",(0,0),(-1,-1),4)]))
    story+=[items,Spacer(1,3*mm)]
    total_rows=[[Paragraph("Subtotal:",rs),Paragraph(f"Rs {bill.get('subtotal', bill['amount']):,.2f}",rs)]]
    if bill.get("discount",0):
        total_rows.append([Paragraph("Discount:",rs),Paragraph(f"Rs {bill['discount']:,.2f}",rs)])
    total_rows.append([Paragraph("Taxable Amount:",rs),Paragraph(f"Rs {bill.get('taxable_value', bill['amount']):,.2f}",rs)])
    if bill.get("igst",0):
        total_rows.append([Paragraph(f"IGST @ {bill['igst_rate']}%:",rs),Paragraph(f"Rs {bill['igst']:,.2f}",rs)])
    else:
        total_rows.append([Paragraph(f"CGST @ {bill['cgst_rate']}%:",rs),Paragraph(f"Rs {bill['cgst']:,.2f}",rs)])
        total_rows.append([Paragraph(f"SGST @ {bill['sgst_rate']}%:",rs),Paragraph(f"Rs {bill['sgst']:,.2f}",rs)])
    total_rows.append([Paragraph("<b>Total Invoice Value:</b>",rb),Paragraph(f"<b>Rs {bill['invoice_value']:,.2f}</b>",rb)])
    totals=Table(total_rows,colWidths=[32*mm,24*mm], hAlign="LEFT")
    total_last_row=len(total_rows)-1
    totals.setStyle(TableStyle([("BOX",(0,0),(-1,-1),0.5,colors.black),("INNERGRID",(0,0),(-1,-1),0.3,colors.grey),("LINEABOVE",(0,total_last_row),(-1,total_last_row),1,colors.black),("TOPPADDING",(0,0),(-1,-1),4),("BOTTOMPADDING",(0,0),(-1,-1),4),("LEFTPADDING",(0,0),(-1,-1),5),("RIGHTPADDING",(0,0),(-1,-1),5)]))
    bank_text = "<br/>".join(filter(None, [f"Bank: {v_bank_name}" if v_bank_name else "", f"A/C No: {v_bank_account}" if v_bank_account else "", f"IFSC: {v_bank_ifsc}" if v_bank_ifsc else ""])) or "-"
    terms_text = v_terms or "Goods once sold will not be taken back."
    summary=Table([[Paragraph(f"<b>Amount in Words</b><br/>{escape(amount_words_text)}",ls), totals]], colWidths=[110*mm,70*mm])
    summary.setStyle(TableStyle([("BOX",(0,0),(-1,-1),0.6,colors.black),("INNERGRID",(0,0),(-1,-1),0.4,colors.black),("VALIGN",(0,0),(-1,-1),"TOP"),("TOPPADDING",(0,0),(-1,-1),6),("BOTTOMPADDING",(0,0),(-1,-1),6),("LEFTPADDING",(0,0),(-1,-1),6),("RIGHTPADDING",(0,0),(-1,-1),2)]))
    info=Table([
        [Paragraph(f"<b>Bank Details</b><br/>{bank_text}",ls), Paragraph(f"<b>Terms &amp; Conditions</b><br/>{terms_text}",ls)],
        [Paragraph("Computer generated invoice. Subject to jurisdiction.",s("ft",fontSize=8,fontName="Helvetica",textColor=colors.grey)), Paragraph(f"<b>For {v_name}</b><br/><br/><br/>Authorised Signatory",s("sg",fontSize=9,fontName='Helvetica',alignment=TA_RIGHT,leading=12))]
    ], colWidths=[90*mm,90*mm])
    info.setStyle(TableStyle([("BOX",(0,0),(-1,-1),0.6,colors.black),("INNERGRID",(0,0),(-1,-1),0.4,colors.black),("VALIGN",(0,0),(-1,-1),"TOP"),("TOPPADDING",(0,0),(-1,-1),6),("BOTTOMPADDING",(0,0),(-1,-1),6),("LEFTPADDING",(0,0),(-1,-1),6),("RIGHTPADDING",(0,0),(-1,-1),6)]))
    story+=[summary, Spacer(1,3*mm), info]
    doc.build(story)
    return path

# â”€â”€ WhatsApp sender â”€â”€
def send_wa(to,body):
    if not TWILIO_OK or TWILIO_SID=="YOUR_TWILIO_SID":
        print(f"[WA -> {to}]\n{body}\n"); return
    TwilioClient(TWILIO_SID,TWILIO_TOKEN).messages.create(body=body,from_=TWILIO_NUM,to=to)

# â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
# BILLING LOGIC
# â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
def process(sender,message):
    message=message.strip()
    lower_message = message.lower()
    if lower_message in {"register", "registration", "start registration", "restart registration", "register me"}:
        return restart_registration(sender)
    if lower_message in {"cancel", "cancel flow", "stop", "start over"}:
        return cancel_current_flow(sender)
    if lower_message in {"help", "menu", "commands"}:
        return help_message(sender)
    if lower_message in {"template", "format", "example", "bill format"}:
        return template_message()
    if lower_message in {"status", "where am i", "current status"}:
        return status_message(sender)
    vendor=get_vendor(sender)
    if not vendor and sender not in REGISTERING: return handle_registration(sender,message)
    if sender in REGISTERING: return handle_registration(sender,message)
    pending=get_pending(sender)
    if pending:
        pending_result = handle_buyer_pending(sender,message,pending,vendor)
        if pending_result is not None:
            return pending_result
    parsed=parse_message(message, vendor=vendor)
    if parsed and parsed.get("_error"):
        return parsed["_error"]
    if not parsed:
        return "I could not understand this bill. Please use this format:\n\n" + MULTI_ITEM_EXAMPLE + "\n\nCommands: register | status | cancel | help | template"
    vendor_id=vendor[0] if vendor else None
    buyer=get_buyer(parsed["buyer_name"],vendor_id=vendor_id)
    if buyer:
        missing = buyer_missing_fields(buyer_record_to_data(buyer))
        if not missing:
            return _build_bill(parsed,buyer[2],sender,vendor)
        return start_or_resume_buyer_flow(sender,message,parsed,vendor,buyer_row=buyer)
    return start_or_resume_buyer_flow(sender,message,parsed,vendor)

def _build_bill(parsed,gstin,sender,vendor):
    vendor_id=vendor[0] if vendor else None
    buyer=get_buyer(parsed["buyer_name"],vendor_id=vendor_id)
    inv=get_next_invoice_no(vendor_id, parsed.get("date")); bill=calculate(parsed,gstin,inv,vendor=vendor,buyer=buyer)
    bill["vendor_name"]=vendor[2] if vendor else "Unknown"
    bill["vendor_id"]=vendor_id
    bill["buyer_id"]=buyer[0] if buyer else None
    bill["billing_address"]=buyer[5] if buyer and len(buyer)>5 else ""
    bill["shipping_address"]=buyer[6] if buyer and len(buyer)>6 else ""
    bill["buyer_phone"]=buyer[3] if buyer and len(buyer)>3 else ""
    bill["seller_state"]=bill.get("seller_state") or (vendor[10] if vendor and len(vendor)>10 else "")
    bill["seller_state_code"]=bill.get("seller_state_code") or (vendor[11] if vendor and len(vendor)>11 else "")
    bill["buyer_state"]=bill.get("buyer_state") or (buyer[7] if buyer and len(buyer)>7 else "")
    bill["buyer_state_code"]=bill.get("buyer_state_code") or (buyer[8] if buyer and len(buyer)>8 else "")
    bill["place_of_supply"]=bill.get("place_of_supply") or bill["buyer_state"] or bill["seller_state"]
    bill["place_of_supply_code"]=bill.get("place_of_supply_code") or bill["buyer_state_code"] or bill["seller_state_code"]
    bill["unit"]=parsed.get("unit","NOS")
    bill["discount"]=round(float(parsed.get("discount", bill.get("discount", 0.0)) or 0.0), 2)
    bill["taxable_value"]=bill.get("taxable_value", bill["amount"])
    bill["subtotal"]=bill.get("subtotal", bill["amount"])
    bill["amount_words"]=bill.get("amount_words", "")
    bill["reverse_charge"]=bill.get("reverse_charge", "No")
    bill["financial_year"]=financial_year_for(bill["date"])
    ca_id=vendor[7] if vendor and len(vendor)>7 else None
    ca_phone=vendor[6] if vendor else None
    if not ca_id and ca_phone:
        linked_ca = get_ca_by_phone(ca_phone)
        if linked_ca:
            ca_id = linked_ca[0]
            set_vendor_ca_link(vendor_id, ca_id)
    pdf_token=make_token()
    path=make_pdf(bill,vendor)
    save_bill(bill,path,pdf_token,ca_id)
    gst_total=bill["cgst"]+bill["sgst"]+bill.get("igst",0.0)
    gst_label=(f"IGST ({bill['igst_rate']:.0f}%)" if bill.get("igst",0.0) else f"GST ({bill['cgst_rate']+bill['sgst_rate']:.0f}%)")
    ca_forwarded = bool(ca_id and ca_phone)
    if ca_forwarded:
        send_wa(ca_phone,f"New Bill from {bill['vendor_name']}\nInvoice: {bill['invoice_no']} | {bill['date']}\nBuyer: {bill['buyer_name']} ({bill['buyer_gstin']})\nItem: {bill['item']} (HSN: {bill['hsn_code']})\nQty: {bill['qty']} x Rs{bill['rate']} = Rs{bill['taxable_value']:,.2f}\n{gst_label}: Rs{gst_total:,.2f}\nTotal: Rs{bill['invoice_value']:,.2f}")
    pdf_url=f"{public_app_base_url()}/bill/{pdf_token}"
    ca_note = "Bill forwarded to CA." if ca_forwarded else "CA account is not linked, so this bill may not appear on the CA dashboard.\nUpdate the correct CA mobile number in vendor registration or vendor master."
    return (f"Bill ready!\nInvoice: {bill['invoice_no']}\nBuyer: {bill['buyer_name']}\nItem: {bill['item']} | HSN: {bill['hsn_code']}\nAmount: Rs{bill['taxable_value']:,.2f}\n{gst_label}: Rs{gst_total:,.2f}\nTotal: Rs{bill['invoice_value']:,.2f}\n\n{ca_note}\n\nPDF Download - send to client:\n{pdf_url}")

# â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
# FLASK
# â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•

# --- MULTI ITEM OVERRIDES START ---
BILL_COLUMN_INDEX = None


def refresh_bill_column_index():
    global BILL_COLUMN_INDEX
    conn = sqlite3.connect(DB_FILE)
    try:
        cols = table_columns(conn, "bills")
        BILL_COLUMN_INDEX = {name: idx for idx, name in enumerate(cols)}
    finally:
        conn.close()


def bill_cell(row, name, default=None):
    global BILL_COLUMN_INDEX
    if BILL_COLUMN_INDEX is None:
        refresh_bill_column_index()
    idx = BILL_COLUMN_INDEX.get(name)
    if idx is None or idx >= len(row):
        return default
    value = row[idx]
    return default if value is None else value


def parse_flexible_date(text):
    raw = (text or "").strip()
    if not raw:
        return datetime.now().strftime("%d.%m.%y")
    if raw.lower() in {"aaj", "today"}:
        return datetime.now().strftime("%d.%m.%y")
    for fmt in ("%d.%m.%y", "%d.%m.%Y", "%d-%m-%Y", "%Y-%m-%d", "%d/%m/%Y", "%d/%m/%y"):
        try:
            return datetime.strptime(raw, fmt).strftime("%d.%m.%y")
        except ValueError:
            pass
    match = re.search(r"\d{1,2}[.\-/]\d{1,2}[.\-/]\d{2,4}", raw)
    if match:
        cleaned = match.group(0).replace("-", ".").replace("/", ".")
        d, m, y = cleaned.split(".")
        return f"{d.zfill(2)}.{m.zfill(2)}.{y[-2:]}"
    return datetime.now().strftime("%d.%m.%y")


MULTI_ITEM_EXAMPLE = (
    "Buyer: Vijay Traders\n"
    "Date: today\n\n"
    "Laptop, 2 pcs, 45000\n"
    "Mobile, 5 pcs, 18000\n"
    "Bags, 4 pcs, 1200"
)


def template_message():
    return (
        "Best bill format:\n\n"
        f"{MULTI_ITEM_EXAMPLE}\n\n"
        "Date is optional. If you skip it, today will be used.\n\n"
        "For one item:\n"
        "Buyer: Keshar Packs\n\nBags, 30 nos, 1141"
    )


def help_message(sender):
    vendor = get_vendor(sender)
    status = f"Registered vendor: {vendor[2]}" if vendor else "Registration is not complete yet."
    return (
        "BillZet Help\n\n"
        "Commands:\n"
        "register - restart registration\n"
        "status - check current status\n"
        "cancel - clear current flow\n"
        "template - see bill format\n"
        "help - show this message\n\n"
        f"{status}\n\n"
        f"Recommended format:\n\n{MULTI_ITEM_EXAMPLE}"
    )


def status_message(sender):
    if sender in REGISTERING:
        step = REGISTERING[sender].get("step", 1)
        mapping = {1: "firm name", 2: "GSTIN", 3: "vendor mobile", 4: "CA mobile"}
        return f"Registration in progress. Waiting for {mapping.get(step, 'details')}. Send 'register' to restart."
    pending = get_pending(sender)
    if pending:
        try:
            payload = json.loads(pending[3])
        except Exception:
            payload = {}
        if payload.get("mode") == "buyer_onboarding":
            field = payload.get("current_field", "gstin")
            buyer = (payload.get("buyer_data") or {}).get("name", "buyer")
            return f"Buyer setup pending for {buyer}. Waiting for {field.replace('_', ' ')}."
    vendor = get_vendor(sender)
    if vendor:
        return f"You are registered as {vendor[2]}. Send 'template' to see the bill format."
    return "Registration has not started. Send 'register'."


def cancel_current_flow(sender):
    REGISTERING.pop(sender, None)
    delete_pending_for_sender(sender)
    return "Current flow cleared. Send 'register' or 'template' to start again."


def parse_line_item(raw_line, vendor=None):
    line = re.sub(r"^\s*\d+\s*[\.)-]?\s*", "", (raw_line or "").strip())
    if not line:
        return None
    parts = None
    if "," in line:
        parts = [p.strip() for p in line.split(",", 2) if p.strip()]
    elif "/" in line:
        parts = [p.strip() for p in line.split("/", 2) if p.strip()]
    elif "|" in line:
        parts = [p.strip() for p in line.split("|", 2) if p.strip()]
    if not parts or len(parts) < 3:
        return None
    item_name = parts[0].strip().title()
    qty_unit = parts[1].strip()
    rate_text = parts[2].strip()
    qty_match = re.match(r"^(\d+(?:\.\d+)?)\s*(.*)$", qty_unit)
    if not qty_match:
        return None
    qty = float(qty_match.group(1))
    unit = (qty_match.group(2) or "NOS").strip().upper() or "NOS"
    rate_match = re.search(r"\d+(?:\.\d+)?", rate_text)
    if not rate_match:
        return None
    rate = float(rate_match.group(0))
    product = find_product_for_vendor(vendor[0], item_name) if vendor else None
    resolved_name = product[2] if product else item_name
    resolved_unit = unit or (product[4] if product and product[4] else "NOS")
    hsn_code = product[5] if product else "99999999"
    return {
        "item": resolved_name,
        "hsn_code": hsn_code,
        "qty": qty,
        "unit": resolved_unit,
        "rate": rate,
        "discount": 0.0,
    }


def parse_structured_message(message, vendor=None):
    buyer_match = re.search(r"(?:^|\n)\s*Buyer(?:\s+Name)?\s*[:=]\s*([^\n|]+)", message, re.IGNORECASE)
    if not buyer_match:
        return None
    buyer_name = buyer_match.group(1).strip().title()
    date_match = re.search(r"(?:^|\n)\s*Date\s*[:=]\s*([^\n|]+)", message, re.IGNORECASE)
    date_str = parse_flexible_date(date_match.group(1).strip()) if date_match else datetime.now().strftime("%d.%m.%y")
    item_lines = []
    bad_lines = []
    for raw_line in message.splitlines():
        line = raw_line.strip()
        if not line:
            continue
        if re.match(r"^(buyer(?:\s+name)?|date)\s*[:=]", line, re.IGNORECASE):
            continue
        if re.match(r"^product\s*[,/|]\s*qty\s+unit\s*[,/|]\s*rate$", line, re.IGNORECASE):
            continue
        parsed_line = parse_line_item(line, vendor=vendor)
        if parsed_line:
            item_lines.append(parsed_line)
        else:
            bad_lines.append(line)
    if bad_lines:
        return {
            "_error": "I could not read this line:\n- " + "\n- ".join(bad_lines[:3]) + "\n\nPlease resend like:\nProduct, Qty Unit, Rate\nLaptop, 2 pcs, 45000"
        }
    if not item_lines:
        return None
    first = item_lines[0]
    return {
        "buyer_name": buyer_name,
        "date": date_str,
        "item": first["item"],
        "hsn_code": first["hsn_code"],
        "qty": first["qty"],
        "rate": first["rate"],
        "unit": first["unit"],
        "items": item_lines,
    }


def parse_message(message, vendor=None):
    structured = parse_structured_message(message, vendor=vendor)
    if structured:
        return structured
    today = datetime.now().strftime("%d.%m.%y")
    msg = message.strip().lower()
    numbers = re.findall(r"\d+(?:\.\d+)?", msg)
    if len(numbers) < 2:
        return None
    date_match = re.search(r"\d{1,2}[.\-/]\d{1,2}[.\-/]\d{2,4}", message)
    if date_match:
        raw = date_match.group(0).replace("-", ".").replace("/", ".")
        parts = raw.split(".")
        date_str = f"{parts[0].zfill(2)}.{parts[1].zfill(2)}.{parts[2][-2:]}"
    elif "aaj" in msg or "today" in msg:
        date_str = today
    else:
        date_str = today
    buyer_match = re.search(r"^(.+?)\s+ko\b", msg, re.IGNORECASE)
    if not buyer_match:
        return None
    buyer_name = buyer_match.group(1).strip().title()
    date_digits = re.findall(r"\d+", date_match.group(0)) if date_match else []
    clean_numbers = [n for n in numbers if n not in date_digits]
    if len(clean_numbers) < 2:
        return None
    qty = float(clean_numbers[0])
    rate = float(clean_numbers[1])
    item_match = re.search(r"\d+\s+([a-zA-Z]+(?:\s+[a-zA-Z]+)?)\s+(?:becha|diya|sell|sold|bech)", msg, re.IGNORECASE)
    item = item_match.group(1).strip().title() if item_match else "Goods"
    if item.lower() in ["ko", "rate", "ka", "ki", "ke"]:
        item = "Goods"
    product = find_product_for_vendor(vendor[0], item) if vendor else None
    hsn_code = product[5] if product else "99999999"
    unit = product[4] if product and product[4] else "NOS"
    item_name = product[2] if product else item
    return {
        "buyer_name": buyer_name,
        "item": item_name,
        "hsn_code": hsn_code,
        "qty": qty,
        "rate": rate,
        "date": date_str,
        "unit": unit,
        "items": [{"item": item_name, "hsn_code": hsn_code, "qty": qty, "unit": unit, "rate": rate, "discount": 0.0}],
    }


def calculate(parsed, buyer_gstin, invoice_no, vendor=None, buyer=None):
    seller_gstin = vendor[3] if vendor else ""
    seller_state_code = gst_state_code(seller_gstin, vendor[11] if vendor and len(vendor) > 11 else "")
    seller_state = gst_state_name(seller_state_code, vendor[10] if vendor and len(vendor) > 10 else "")
    buyer_state_code = gst_state_code(buyer_gstin, buyer[8] if buyer and len(buyer) > 8 else "")
    buyer_state = gst_state_name(buyer_state_code, buyer[7] if buyer and len(buyer) > 7 else "")
    if not buyer_state_code and seller_state_code:
        buyer_state_code = seller_state_code
        buyer_state = buyer_state or seller_state
    place_of_supply_code = clean_state_code(parsed.get("place_of_supply_code", "")) or buyer_state_code
    place_of_supply = gst_state_name(place_of_supply_code) or buyer_state or seller_state
    same_state = bool(seller_state_code) and seller_state_code == place_of_supply_code
    is_interstate = bool(seller_state_code and place_of_supply_code and seller_state_code != place_of_supply_code)

    line_items = []
    subtotal = discount_total = taxable_value_total = cgst_total = sgst_total = igst_total = 0.0
    for idx, item in enumerate(parsed.get("items") or [], 1):
        hsn_row = get_hsn(item.get("hsn_code", "99999999"))
        base_cgst_rate = float(hsn_row[2] or 0)
        base_sgst_rate = float(hsn_row[3] or 0)
        total_gst_rate = round(base_cgst_rate + base_sgst_rate, 2)
        qty = float(item.get("qty", 0) or 0)
        rate = float(item.get("rate", 0) or 0)
        discount = round(float(item.get("discount", 0) or 0), 2)
        line_subtotal = round(qty * rate, 2)
        taxable_value = max(round(line_subtotal - discount, 2), 0.0)
        cgst_rate = base_cgst_rate if same_state else 0.0
        sgst_rate = base_sgst_rate if same_state else 0.0
        igst_rate = total_gst_rate if is_interstate else 0.0
        cgst = round(taxable_value * cgst_rate / 100, 2)
        sgst = round(taxable_value * sgst_rate / 100, 2)
        igst = round(taxable_value * igst_rate / 100, 2)
        line_total = round(taxable_value + cgst + sgst + igst, 2)
        line_items.append({
            "line_no": idx,
            "item": item.get("item", "Goods"),
            "hsn_code": item.get("hsn_code", "99999999"),
            "qty": qty,
            "unit": (item.get("unit") or "NOS").strip().upper(),
            "rate": rate,
            "discount": discount,
            "subtotal": line_subtotal,
            "taxable_value": taxable_value,
            "cgst_rate": cgst_rate,
            "sgst_rate": sgst_rate,
            "igst_rate": igst_rate,
            "cgst": cgst,
            "sgst": sgst,
            "igst": igst,
            "line_total": line_total,
        })
        subtotal += line_subtotal
        discount_total += discount
        taxable_value_total += taxable_value
        cgst_total += cgst
        sgst_total += sgst
        igst_total += igst

    invoice_value = round(taxable_value_total + cgst_total + sgst_total + igst_total, 2)
    item_names = [line["item"] for line in line_items]
    unique_hsn = sorted({line["hsn_code"] for line in line_items if line.get("hsn_code")})
    summary_name = item_names[0] if len(item_names) == 1 else f"{len(item_names)} items: " + ", ".join(item_names[:3]) + (" ..." if len(item_names) > 3 else "")
    return {
        "invoice_no": invoice_no,
        "date": parsed["date"],
        "buyer_name": parsed["buyer_name"],
        "buyer_gstin": buyer_gstin,
        "item": summary_name,
        "hsn_code": unique_hsn[0] if len(unique_hsn) == 1 else "MULTI",
        "qty": float(len(line_items)) if len(line_items) > 1 else (line_items[0]["qty"] if line_items else 0.0),
        "rate": round(subtotal / len(line_items), 2) if len(line_items) > 1 and line_items else (line_items[0]["rate"] if line_items else 0.0),
        "amount": round(taxable_value_total, 2),
        "subtotal": round(subtotal, 2),
        "discount": round(discount_total, 2),
        "taxable_value": round(taxable_value_total, 2),
        "cgst_rate": line_items[0]["cgst_rate"] if line_items else 0.0,
        "sgst_rate": line_items[0]["sgst_rate"] if line_items else 0.0,
        "igst_rate": line_items[0]["igst_rate"] if line_items else 0.0,
        "cgst": round(cgst_total, 2),
        "sgst": round(sgst_total, 2),
        "igst": round(igst_total, 2),
        "seller_state": seller_state,
        "seller_state_code": seller_state_code,
        "buyer_state": buyer_state,
        "buyer_state_code": buyer_state_code,
        "place_of_supply": place_of_supply,
        "place_of_supply_code": place_of_supply_code or seller_state_code,
        "invoice_value": invoice_value,
        "amount_words": amount_in_words(invoice_value),
        "reverse_charge": parsed.get("reverse_charge", "No"),
        "unit": "LINES" if len(line_items) > 1 else (line_items[0]["unit"] if line_items else "NOS"),
        "items": line_items,
        "item_count": len(line_items),
    }


def save_bill(data, pdf_path, pdf_token, ca_id):
    items_json = json.dumps(data.get("items", []), ensure_ascii=False)
    item_count = int(data.get("item_count") or len(data.get("items", [])) or 1)
    with db_connect() as c:
        c.execute(
            """INSERT INTO bills(invoice_no,date,vendor_name,buyer_name,buyer_gstin,item,hsn_code,qty,rate,amount,cgst_rate,sgst_rate,cgst,sgst,invoice_value,pdf_path,pdf_token,ca_id,vendor_id,buyer_id,billing_address,shipping_address,buyer_phone,seller_state,seller_state_code,buyer_state,buyer_state_code,place_of_supply,place_of_supply_code,unit,discount,taxable_value,igst_rate,igst,subtotal,amount_words,reverse_charge,financial_year,pdf_token_created_at,items_json,item_count)
            VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
            (
                data["invoice_no"], data["date"], data["vendor_name"], data["buyer_name"], data["buyer_gstin"], data["item"], data["hsn_code"],
                data["qty"], data["rate"], data["amount"], data["cgst_rate"], data["sgst_rate"], data["cgst"], data["sgst"], data["invoice_value"],
                pdf_path, pdf_token, ca_id, data.get("vendor_id"), data.get("buyer_id"), data.get("billing_address", ""), data.get("shipping_address", ""),
                data.get("buyer_phone", ""), data.get("seller_state", ""), data.get("seller_state_code", ""), data.get("buyer_state", ""),
                data.get("buyer_state_code", ""), data.get("place_of_supply", ""), data.get("place_of_supply_code", ""), data.get("unit", "NOS"),
                data.get("discount", 0.0), data.get("taxable_value", data.get("amount", 0.0)), data.get("igst_rate", 0.0), data.get("igst", 0.0),
                data.get("subtotal", data.get("amount", 0.0)), data.get("amount_words", ""), data.get("reverse_charge", "No"),
                data.get("financial_year", financial_year_for(data.get("date"))), datetime.now().isoformat(), items_json, item_count,
            ),
        )


def bill_row_to_record(b):
    items_raw = bill_cell(b, "items_json", "") or ""
    try:
        items = json.loads(items_raw) if items_raw else []
    except Exception:
        items = []
    base = {
        "invoice_no": bill_cell(b, "invoice_no", ""),
        "date": bill_cell(b, "date", ""),
        "vendor_name": bill_cell(b, "vendor_name", ""),
        "buyer_name": bill_cell(b, "buyer_name", ""),
        "buyer_gstin": bill_cell(b, "buyer_gstin", ""),
        "item": bill_cell(b, "item", ""),
        "hsn_code": bill_cell(b, "hsn_code", ""),
        "qty": float(bill_cell(b, "qty", 0) or 0),
        "rate": float(bill_cell(b, "rate", 0) or 0),
        "amount": float(bill_cell(b, "amount", 0) or 0),
        "cgst_rate": float(bill_cell(b, "cgst_rate", 0) or 0),
        "sgst_rate": float(bill_cell(b, "sgst_rate", 0) or 0),
        "cgst": float(bill_cell(b, "cgst", 0) or 0),
        "sgst": float(bill_cell(b, "sgst", 0) or 0),
        "invoice_value": float(bill_cell(b, "invoice_value", 0) or 0),
        "ca_id": bill_cell(b, "ca_id"),
        "created_at": bill_cell(b, "created_at", ""),
        "vendor_id": bill_cell(b, "vendor_id"),
        "buyer_id": bill_cell(b, "buyer_id"),
        "billing_address": bill_cell(b, "billing_address", ""),
        "shipping_address": bill_cell(b, "shipping_address", ""),
        "buyer_phone": bill_cell(b, "buyer_phone", ""),
        "seller_state": bill_cell(b, "seller_state", ""),
        "seller_state_code": bill_cell(b, "seller_state_code", ""),
        "buyer_state": bill_cell(b, "buyer_state", ""),
        "buyer_state_code": bill_cell(b, "buyer_state_code", ""),
        "place_of_supply": bill_cell(b, "place_of_supply", "") or bill_cell(b, "buyer_state", "") or bill_cell(b, "seller_state", ""),
        "place_of_supply_code": bill_cell(b, "place_of_supply_code", "") or bill_cell(b, "buyer_state_code", "") or bill_cell(b, "seller_state_code", ""),
        "unit": bill_cell(b, "unit", "NOS"),
        "discount": float(bill_cell(b, "discount", 0) or 0),
        "taxable_value": float(bill_cell(b, "taxable_value", 0) or 0),
        "igst_rate": float(bill_cell(b, "igst_rate", 0) or 0),
        "igst": float(bill_cell(b, "igst", 0) or 0),
        "subtotal": float(bill_cell(b, "subtotal", 0) or 0),
        "amount_words": bill_cell(b, "amount_words", ""),
        "reverse_charge": bill_cell(b, "reverse_charge", "No"),
        "financial_year": bill_cell(b, "financial_year", ""),
        "item_count": int(bill_cell(b, "item_count", 1) or 1),
    }
    if not items:
        items = [{
            "line_no": 1,
            "item": base["item"],
            "hsn_code": base["hsn_code"],
            "qty": base["qty"],
            "unit": base["unit"],
            "rate": base["rate"],
            "discount": base["discount"],
            "subtotal": base["subtotal"] or base["amount"],
            "taxable_value": base["taxable_value"] or base["amount"],
            "cgst_rate": base["cgst_rate"],
            "sgst_rate": base["sgst_rate"],
            "igst_rate": base["igst_rate"],
            "cgst": base["cgst"],
            "sgst": base["sgst"],
            "igst": base["igst"],
            "line_total": base["invoice_value"],
        }]
    base["items"] = items
    if not base["taxable_value"] and base["amount"]:
        base["taxable_value"] = base["amount"]
    return base


def make_pdf(bill, vendor):
    if not PDF_OK:
        return ""
    v_name = vendor[2] if vendor else "Unknown Vendor"
    v_gstin = vendor[3] if vendor else "UNREGISTERED"
    v_address = vendor[4] if vendor else "Raipur (C.G.)"
    v_phone = vendor[5] if vendor else ""
    v_email = vendor[9] if vendor and len(vendor) > 9 else ""
    v_state = vendor[10] if vendor and len(vendor) > 10 else ""
    v_bank_name = vendor[12] if vendor and len(vendor) > 12 else ""
    v_bank_account = vendor[13] if vendor and len(vendor) > 13 else ""
    v_bank_ifsc = vendor[14] if vendor and len(vendor) > 14 else ""
    v_terms = vendor[15] if vendor and len(vendor) > 15 else ""
    line_items = bill.get("items") or []
    buyer_address = bill.get("billing_address", "")
    ship_address = bill.get("shipping_address", "") or buyer_address
    buyer_phone = bill.get("buyer_phone", "")
    buyer_state = bill.get("buyer_state", "")
    place_of_supply = bill.get("place_of_supply", "")
    amount_words_text = bill.get("amount_words") or amount_in_words(bill["invoice_value"])
    is_igst = bool(bill.get("igst", 0))
    os.makedirs("bills", exist_ok=True)
    path = f"bills/{bill.get('pdf_file_id') or bill['invoice_no'].replace('/', '_')}.pdf"
    doc = SimpleDocTemplate(path, pagesize=A4, leftMargin=15*mm, rightMargin=15*mm, topMargin=10*mm, bottomMargin=10*mm)
    story = []
    def s(name, **kw):
        return ParagraphStyle(name, **kw)
    nav = colors.HexColor("#0f2044")
    light = colors.HexColor("#f5f1e8")
    ls = s("ls2", fontSize=9, fontName="Helvetica", leading=11)
    rs = s("rs2", fontSize=9, fontName="Helvetica", alignment=TA_RIGHT, leading=11)
    header = Table([
        [Paragraph(f"<b>{escape(v_name)}</b>", s("hn2", fontSize=17, fontName="Helvetica-Bold", alignment=TA_CENTER, textColor=nav, leading=20))],
        [Paragraph(escape(v_address or "-"), s("ha2", fontSize=9, fontName="Helvetica", alignment=TA_CENTER, leading=11))],
        [Paragraph(f"Phone: {escape(v_phone or '-')}  |  Email: {escape(v_email or '-')}", s("hb2", fontSize=9, fontName="Helvetica", alignment=TA_CENTER, leading=11))],
        [Paragraph(f"GSTIN: {escape(v_gstin or '-')}  |  State: {escape(v_state or '-')}", s("hc2", fontSize=9, fontName="Helvetica", alignment=TA_CENTER, leading=11))],
    ], colWidths=[180*mm])
    header.setStyle(TableStyle([("VALIGN",(0,0),(-1,-1),"TOP"),("TOPPADDING",(0,0),(-1,-1),0),("BOTTOMPADDING",(0,0),(-1,-1),0)]))
    story += [header, Spacer(1,2*mm), Paragraph("<b>TAX INVOICE</b>", s("ti2", fontSize=12, fontName="Helvetica-Bold", alignment=TA_CENTER, textColor=nav)), Spacer(1,3*mm)]
    meta = Table([
        [Paragraph("<b>Invoice No.</b>", ls), Paragraph(bill["invoice_no"], ls), Paragraph("<b>Date</b>", ls), Paragraph(bill["date"], ls)],
        [Paragraph("<b>Buyer GSTIN</b>", ls), Paragraph(bill["buyer_gstin"] or "-", ls), Paragraph("<b>Place of Supply</b>", ls), Paragraph(place_of_supply or "-", ls)],
        [Paragraph("<b>Reverse Charge</b>", ls), Paragraph(bill.get("reverse_charge", "No"), ls), Paragraph("<b>State Code</b>", ls), Paragraph(bill.get("place_of_supply_code", "-") or "-", ls)],
    ], colWidths=[33*mm,57*mm,33*mm,57*mm])
    meta.setStyle(TableStyle([("BOX",(0,0),(-1,-1),0.6,colors.black),("INNERGRID",(0,0),(-1,-1),0.4,colors.black),("BACKGROUND",(0,0),(-1,-1),light),("VALIGN",(0,0),(-1,-1),"TOP"),("TOPPADDING",(0,0),(-1,-1),5),("BOTTOMPADDING",(0,0),(-1,-1),5),("LEFTPADDING",(0,0),(-1,-1),6)]))
    story += [meta, Spacer(1,3*mm)]
    party = Table([[
        Paragraph(f"<b>Bill To</b><br/>{bill['buyer_name']}<br/>{buyer_address or '-'}<br/>Contact: {buyer_phone or '-'}<br/>State: {buyer_state or '-'}", ls),
        Paragraph(f"<b>Ship To</b><br/>{bill['buyer_name']}<br/>{ship_address or '-'}<br/>Contact: {buyer_phone or '-'}<br/>State: {buyer_state or '-'}", ls)
    ]], colWidths=[90*mm,90*mm])
    party.setStyle(TableStyle([("BOX",(0,0),(-1,-1),0.6,colors.black),("INNERGRID",(0,0),(-1,-1),0.4,colors.black),("VALIGN",(0,0),(-1,-1),"TOP"),("TOPPADDING",(0,0),(-1,-1),6),("BOTTOMPADDING",(0,0),(-1,-1),6),("LEFTPADDING",(0,0),(-1,-1),6)]))
    story += [party, Spacer(1,3*mm)]

    if is_igst:
        rows = [["#","Description","HSN/SAC","Qty","Unit","Rate","Taxable Value",f"IGST {bill['igst_rate']:.0f}%","Total"]]
        for line in line_items:
            qty_display = f"{int(line['qty'])}" if float(line["qty"]).is_integer() else f"{line['qty']:g}"
            rows.append([str(line.get("line_no", 1)), line["item"], line["hsn_code"], qty_display, line.get("unit", "NOS"), f"{line['rate']:,.2f}", f"{line['taxable_value']:,.2f}", f"{line.get('igst',0):,.2f}", f"{line['line_total']:,.2f}"])
        widths = [8*mm,42*mm,18*mm,12*mm,12*mm,18*mm,22*mm,22*mm,26*mm]
    else:
        rows = [["#","Description","HSN/SAC","Qty","Unit","Rate","Taxable Value",f"CGST {bill['cgst_rate']:.0f}%",f"SGST {bill['sgst_rate']:.0f}%","Total"]]
        for line in line_items:
            qty_display = f"{int(line['qty'])}" if float(line["qty"]).is_integer() else f"{line['qty']:g}"
            rows.append([str(line.get("line_no", 1)), line["item"], line["hsn_code"], qty_display, line.get("unit", "NOS"), f"{line['rate']:,.2f}", f"{line['taxable_value']:,.2f}", f"{line.get('cgst',0):,.2f}", f"{line.get('sgst',0):,.2f}", f"{line['line_total']:,.2f}"])
        widths = [8*mm,38*mm,18*mm,12*mm,12*mm,18*mm,22*mm,16*mm,16*mm,20*mm]
    items = Table(rows, colWidths=widths, repeatRows=1)
    items.setStyle(TableStyle([("BOX",(0,0),(-1,-1),0.6,colors.black),("INNERGRID",(0,0),(-1,-1),0.35,colors.black),("BACKGROUND",(0,0),(-1,0),nav),("TEXTCOLOR",(0,0),(-1,0),colors.white),("FONTNAME",(0,0),(-1,0),"Helvetica-Bold"),("FONTSIZE",(0,0),(-1,-1),8),("VALIGN",(0,0),(-1,-1),"MIDDLE"),("ALIGN",(0,0),(0,-1),"CENTER"),("ALIGN",(2,1),(-1,-1),"RIGHT"),("TOPPADDING",(0,0),(-1,-1),4),("BOTTOMPADDING",(0,0),(-1,-1),4),("LEFTPADDING",(0,0),(-1,-1),4),("RIGHTPADDING",(0,0),(-1,-1),4)]))
    story += [items, Spacer(1,3*mm)]

    total_rows = [[Paragraph("Subtotal:", rs), Paragraph(f"Rs {bill.get('subtotal', bill['amount']):,.2f}", rs)]]
    if bill.get("discount", 0):
        total_rows.append([Paragraph("Discount:", rs), Paragraph(f"Rs {bill.get('discount',0):,.2f}", rs)])
    total_rows.append([Paragraph("Taxable Amount:", rs), Paragraph(f"Rs {bill.get('taxable_value', bill['amount']):,.2f}", rs)])
    if bill.get("igst", 0):
        total_rows.append([Paragraph(f"IGST @ {bill.get('igst_rate',0):.1f}%:", rs), Paragraph(f"Rs {bill.get('igst',0):,.2f}", rs)])
    else:
        total_rows.append([Paragraph(f"CGST @ {bill.get('cgst_rate',0):.1f}%:", rs), Paragraph(f"Rs {bill.get('cgst',0):,.2f}", rs)])
        total_rows.append([Paragraph(f"SGST @ {bill.get('sgst_rate',0):.1f}%:", rs), Paragraph(f"Rs {bill.get('sgst',0):,.2f}", rs)])
    total_rows.append([Paragraph("<b>Total Invoice Value:</b>", rs), Paragraph(f"<b>Rs {bill['invoice_value']:,.2f}</b>", rs)])
    totals = Table(total_rows, colWidths=[32*mm,25*mm])
    totals.setStyle(TableStyle([("BOX",(0,0),(-1,-1),0.4,colors.black),("INNERGRID",(0,0),(-1,-1),0.3,colors.black),("VALIGN",(0,0),(-1,-1),"MIDDLE"),("ALIGN",(0,0),(-1,-1),"RIGHT"),("TOPPADDING",(0,0),(-1,-1),4),("BOTTOMPADDING",(0,0),(-1,-1),4)]))
    summary = Table([[
        Paragraph(f"<b>Amount in Words</b><br/>{escape(amount_words_text)}", ls),
        totals
    ]], colWidths=[123*mm, 57*mm])
    summary.setStyle(TableStyle([
        ("BOX",(0,0),(-1,-1),0.6,colors.black),
        ("INNERGRID",(0,0),(-1,-1),0.4,colors.black),
        ("VALIGN",(0,0),(-1,-1),"TOP"),
        ("TOPPADDING",(0,0),(0,0),6),
        ("BOTTOMPADDING",(0,0),(0,0),6),
        ("LEFTPADDING",(0,0),(0,0),6),
        ("RIGHTPADDING",(0,0),(0,0),6),
        ("TOPPADDING",(1,0),(1,0),0),
        ("BOTTOMPADDING",(1,0),(1,0),0),
        ("LEFTPADDING",(1,0),(1,0),0),
        ("RIGHTPADDING",(1,0),(1,0),0),
    ]))
    story += [summary, Spacer(1,3*mm)]
    bank_text = "-"
    if v_bank_name or v_bank_account or v_bank_ifsc:
        parts = []
        if v_bank_name:
            parts.append(f"Bank: {escape(v_bank_name)}")
        if v_bank_account:
            parts.append(f"A/C: {escape(v_bank_account)}")
        if v_bank_ifsc:
            parts.append(f"IFSC: {escape(v_bank_ifsc)}")
        bank_text = "<br/>".join(parts)
    footer = Table([[
        Paragraph(f"<b>Bank Details</b><br/>{bank_text}", ls),
        Paragraph(f"<b>Terms & Conditions</b><br/>{escape(v_terms or 'Goods once sold will not be taken back.')}", ls)
    ],[
        Paragraph("Computer generated invoice. Subject to jurisdiction.", s("ftn2", fontSize=8, textColor=colors.grey)),
        Paragraph(f"<b>For {escape(v_name)}</b><br/><br/><br/>Authorised Signatory", s("sig2", fontSize=9, fontName="Helvetica-Bold", alignment=TA_RIGHT, leading=13))
    ]], colWidths=[90*mm,90*mm])
    footer.setStyle(TableStyle([("BOX",(0,0),(-1,-1),0.6,colors.black),("INNERGRID",(0,0),(-1,-1),0.4,colors.black),("VALIGN",(0,0),(-1,-1),"TOP"),("TOPPADDING",(0,0),(-1,-1),6),("BOTTOMPADDING",(0,0),(-1,-1),6),("LEFTPADDING",(0,0),(-1,-1),6)]))
    story.append(footer)
    doc.build(story)
    return path


def record_item_lines(record):
    lines = record.get("items") or []
    return lines if lines else [{
        "line_no": 1,
        "item": record.get("item", "Goods"),
        "hsn_code": record.get("hsn_code", "99999999"),
        "qty": record.get("qty", 0),
        "unit": record.get("unit", "NOS"),
        "rate": record.get("rate", 0),
        "taxable_value": record.get("taxable_value", record.get("amount", 0)),
        "cgst_rate": record.get("cgst_rate", 0),
        "sgst_rate": record.get("sgst_rate", 0),
        "igst_rate": record.get("igst_rate", 0),
        "cgst": record.get("cgst", 0),
        "sgst": record.get("sgst", 0),
        "igst": record.get("igst", 0),
        "line_total": record.get("invoice_value", 0),
    }]


def sales_register_json(ca, bills, month=""):
    records = [bill_row_to_record(b) for b in bills]
    return {
        "export_type": "sales_register",
        "generated_at": datetime.now().isoformat(),
        "month_filter": month or "all",
        "count": len(records),
        "records": records,
    }


def gstr1_like_json(ca, bills, month=""):
    records = [bill_row_to_record(b) for b in bills]
    invoices = []
    for r in records:
        invoice_items = []
        for idx, line in enumerate(record_item_lines(r), 1):
            invoice_items.append({
                "num": idx,
                "itm_det": {
                    "txval": round(float(line.get("taxable_value", 0) or 0), 2),
                    "rt": round(float(line.get("cgst_rate", 0) or 0) + float(line.get("sgst_rate", 0) or 0) + float(line.get("igst_rate", 0) or 0), 2),
                    "camt": round(float(line.get("cgst", 0) or 0), 2),
                    "samt": round(float(line.get("sgst", 0) or 0), 2),
                    "iamt": round(float(line.get("igst", 0) or 0), 2),
                    "csamt": 0.0,
                },
                "desc": line.get("item", "Goods"),
                "hsn_sc": line.get("hsn_code", "99999999"),
                "qty": line.get("qty", 0),
                "unit": line.get("unit", "NOS"),
            })
        invoices.append({
            "inum": r["invoice_no"],
            "idt": r["date"],
            "val": round(r["invoice_value"], 2),
            "pos": r["place_of_supply_code"] or r["buyer_state_code"] or r["seller_state_code"],
            "rchrg": "Y" if str(r.get("reverse_charge", "No")).lower() == "yes" else "N",
            "etin": "" if r["buyer_gstin"] in ["", "UNREGISTERED"] else r["buyer_gstin"],
            "inv_typ": "R",
            "items": invoice_items,
        })
    return {
        "export_type": "gstr1_like",
        "generated_at": datetime.now().isoformat(),
        "month_filter": month or "all",
        "doc": {"count": len(invoices)},
        "b2b": [inv for inv in invoices if inv["etin"]],
        "b2cs": [inv for inv in invoices if not inv["etin"]],
    }


def compugst_export_rows(records):
    b2b_rows, b2cs_rows = [], []
    hsn_groups = {}
    skipped = 0
    for record in records:
        invoice_no = (record.get("invoice_no") or "").strip()
        invoice_date = compugst_export_date(record.get("date"))
        invoice_value = round(float(record.get("invoice_value", 0) or 0), 2)
        pos_code = (record.get("place_of_supply_code") or record.get("buyer_state_code") or record.get("seller_state_code") or "").strip()
        pos_name = (record.get("place_of_supply") or record.get("buyer_state") or record.get("seller_state") or "").strip()
        if not invoice_no or not invoice_date or invoice_value <= 0 or not pos_code:
            skipped += 1
            continue
        common_invoice = {
            "Invoice Number": invoice_no,
            "Invoice Date": invoice_date,
            "Invoice Value": invoice_value,
            "Place Of Supply Code": pos_code,
            "Place Of Supply": pos_name,
        }
        for line in record_item_lines(record):
            taxable_value = round(float(line.get("taxable_value", 0) or 0), 2)
            hsn_code = (line.get("hsn_code") or "").strip()
            if taxable_value <= 0 or not hsn_code:
                skipped += 1
                continue
            rate = round(float(line.get("cgst_rate", 0) or 0) + float(line.get("sgst_rate", 0) or 0) + float(line.get("igst_rate", 0) or 0), 2)
            if rate <= 0:
                skipped += 1
                continue
            row_common = {
                **common_invoice,
                "Rate": rate,
                "Taxable Value": taxable_value,
                "Integrated Tax Amount": round(float(line.get("igst", 0) or 0), 2),
                "Central Tax Amount": round(float(line.get("cgst", 0) or 0), 2),
                "State/UT Tax Amount": round(float(line.get("sgst", 0) or 0), 2),
                "Cess Amount": 0.0,
            }
            if record_is_registered(record):
                b2b_rows.append({
                    "GSTIN/UIN": record.get("buyer_gstin", ""),
                    "Receiver Name": record.get("buyer_name", ""),
                    **row_common,
                })
            else:
                b2cs_rows.append({
                    "Type": "OE",
                    **row_common,
                })
            hsn_key = (
                hsn_code,
                line.get("item") or "",
                (line.get("unit") or "NOS").strip().upper(),
                rate,
                "B2B" if record_is_registered(record) else "B2CS",
            )
            grp = hsn_groups.setdefault(hsn_key, {
                "HSN/SAC": hsn_code,
                "Description": line.get("item") or "",
                "UQC": (line.get("unit") or "NOS").strip().upper(),
                "Total Quantity": 0.0,
                "Total Value": 0.0,
                "Taxable Value": 0.0,
                "Integrated Tax Amount": 0.0,
                "Central Tax Amount": 0.0,
                "State/UT Tax Amount": 0.0,
                "Cess Amount": 0.0,
                "Rate": rate,
                "HSN Type": "B2B" if record_is_registered(record) else "B2CS",
            })
            grp["Total Quantity"] += float(line.get("qty", 0) or 0)
            grp["Total Value"] += round(float(line.get("line_total", 0) or 0), 2)
            grp["Taxable Value"] += taxable_value
            grp["Integrated Tax Amount"] += row_common["Integrated Tax Amount"]
            grp["Central Tax Amount"] += row_common["Central Tax Amount"]
            grp["State/UT Tax Amount"] += row_common["State/UT Tax Amount"]
    hsn_rows = []
    for key in sorted(hsn_groups.keys(), key=lambda x: (x[0], x[1], x[4], x[3])):
        row = hsn_groups[key]
        for field in ["Total Quantity", "Total Value", "Taxable Value", "Integrated Tax Amount", "Central Tax Amount", "State/UT Tax Amount", "Cess Amount"]:
            row[field] = round(row[field], 2)
        hsn_rows.append(row)
    return {"b2b": b2b_rows, "b2cs": b2cs_rows, "hsn": hsn_rows, "skipped": skipped}


def _build_bill(parsed, gstin, sender, vendor):
    vendor_id = vendor[0] if vendor else None
    buyer = get_buyer(parsed["buyer_name"], vendor_id=vendor_id)
    inv = validate_custom_invoice_no(parsed.get("invoice_no")) or get_next_invoice_no(vendor_id, parsed.get("date"))
    bill = calculate(parsed, gstin, inv, vendor=vendor, buyer=buyer)
    bill["vendor_name"] = vendor[2] if vendor else "Unknown"
    bill["vendor_id"] = vendor_id
    bill["buyer_id"] = buyer[0] if buyer else None
    bill["billing_address"] = buyer[5] if buyer and len(buyer) > 5 else ""
    bill["shipping_address"] = parsed.get("shipping_address") or (buyer[6] if buyer and len(buyer) > 6 else "")
    bill["buyer_phone"] = buyer[3] if buyer and len(buyer) > 3 else ""
    bill["seller_state"] = bill.get("seller_state") or (vendor[10] if vendor and len(vendor) > 10 else "")
    bill["seller_state_code"] = bill.get("seller_state_code") or (vendor[11] if vendor and len(vendor) > 11 else "")
    bill["buyer_state"] = bill.get("buyer_state") or (buyer[7] if buyer and len(buyer) > 7 else "")
    bill["buyer_state_code"] = bill.get("buyer_state_code") or (buyer[8] if buyer and len(buyer) > 8 else "")
    bill["place_of_supply"] = bill.get("place_of_supply") or bill["buyer_state"] or bill["seller_state"]
    bill["place_of_supply_code"] = bill.get("place_of_supply_code") or bill["buyer_state_code"] or bill["seller_state_code"]
    bill["financial_year"] = financial_year_for(bill["date"])
    ca_id = vendor[7] if vendor and len(vendor) > 7 else None
    ca_phone = vendor[6] if vendor else None
    if not ca_id and ca_phone:
        linked_ca = get_ca_by_phone(ca_phone)
        if linked_ca:
            ca_id = linked_ca[0]
            set_vendor_ca_link(vendor_id, ca_id)
    pdf_token = make_token()
    bill["pdf_file_id"] = pdf_token
    path = make_pdf(bill, vendor)
    save_bill(bill, path, pdf_token, ca_id)
    gst_total = bill["cgst"] + bill["sgst"] + bill.get("igst", 0.0)
    gst_label = f"IGST ({bill['igst_rate']:.0f}%)" if bill.get("igst", 0.0) else f"GST ({bill['cgst_rate'] + bill['sgst_rate']:.0f}%)"
    ca_forwarded = bool(ca_id and ca_phone)
    item_lines_text = "\n".join([f"- {line['item']} | {line['qty']} {line.get('unit','NOS')} | Rs{line['rate']:,.2f}" for line in bill.get("items", [])[:5]])
    if ca_forwarded:
        send_wa(ca_phone, f"New Bill from {bill['vendor_name']}\nInvoice: {bill['invoice_no']} | {bill['date']}\nBuyer: {bill['buyer_name']} ({bill['buyer_gstin']})\nItems:\n{item_lines_text}\nTaxable: Rs{bill['taxable_value']:,.2f}\n{gst_label}: Rs{gst_total:,.2f}\nTotal: Rs{bill['invoice_value']:,.2f}")
    pdf_url = f"{public_app_base_url()}/bill/{pdf_token}"
    ca_note = "Bill forwarded to CA." if ca_forwarded else "CA account is not linked, so this bill may not appear on the CA dashboard.\nUpdate the correct CA mobile number in vendor registration or vendor master."
    return (
        f"Bill ready!\nInvoice: {bill['invoice_no']}\nBuyer: {bill['buyer_name']}\nItems: {bill.get('item_count', len(bill.get('items', [])))}\n{item_lines_text}\nAmount: Rs{bill['taxable_value']:,.2f}\n{gst_label}: Rs{gst_total:,.2f}\nTotal: Rs{bill['invoice_value']:,.2f}\n\n{ca_note}\n\nPDF Download - send to client:\n{pdf_url}"
    )
# --- MULTI ITEM OVERRIDES END ---

app=Flask(__name__)
app.secret_key=SECRET_KEY
app.config.update(
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    SESSION_COOKIE_SECURE=False
)
init_db()

import threading,time
def warmup():
    try:
        http_requests.post(OLLAMA_URL,json={"model":MODEL,"prompt":"hi","stream":False},timeout=120)
        print("[OK] Model ready.")
        def keep_warm():
            while True:
                time.sleep(240)
                try: http_requests.post(OLLAMA_URL,json={"model":MODEL,"prompt":".","stream":False},timeout=30)
                except: pass
        threading.Thread(target=keep_warm,daemon=True).start()
    except Exception as e: print(f"[WARN] Warmup: {e}")
threading.Thread(target=warmup,daemon=True).start()

def ca_required(f):
    @wraps(f)
    def decorated(*args,**kwargs):
        ca=get_session_ca(session.get("ca_token"))
        if not ca: return redirect("/login")
        if not is_ca_active(ca): session.clear(); return redirect("/login?expired=1")
        return f(*args,ca=ca,**kwargs)
    return decorated

# â”€â”€ LOGIN â”€â”€
@app.route("/login",methods=["GET","POST"])
def login():
    expired=request.args.get("expired","")
    err=""
    if request.method=="POST":
        username=request.form.get("username","").strip()
        password=request.form.get("password","").strip()
        ca=get_ca_by_username(username)
        if not ca or not verify_password(ca[2], password): err="Wrong username or password."
        elif not is_ca_active(ca): expired="1"
        else:
            if not (ca[2].startswith("pbkdf2:") or ca[2].startswith("scrypt:")):
                update_ca_password_hash(ca[0], hash_pw(password))
            token=create_session(ca[0]); session["ca_token"]=token
            return redirect("/dashboard")
    return render_template_string("""<!DOCTYPE html><html><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>BillZet Login</title>
<link href="https://fonts.googleapis.com/css2?family=Playfair+Display:wght@700&family=DM+Sans:wght@400;500&display=swap" rel="stylesheet">
<style>*{margin:0;padding:0;box-sizing:border-box}body{font-family:'DM Sans',sans-serif;background:#0f2044;min-height:100vh;display:flex;align-items:center;justify-content:center}.card{background:#fff;border-radius:12px;padding:44px 40px;width:100%;max-width:400px;box-shadow:0 20px 60px rgba(0,0,0,.3)}.logo{font-family:'Playfair Display',serif;font-size:32px;color:#0f2044;text-align:center;margin-bottom:6px}.logo span{color:#c9a84c}.sub{font-size:13px;color:#6b7280;text-align:center;margin-bottom:32px}label{font-size:12px;font-weight:500;color:#374151;text-transform:uppercase;letter-spacing:.05em;display:block;margin-bottom:5px}input{width:100%;padding:11px 14px;border:1px solid #e5e0d8;border-radius:6px;font-size:14px;font-family:'DM Sans',sans-serif;background:#f8f5f0;margin-bottom:18px}input:focus{outline:none;border-color:#c9a84c}.btn{width:100%;padding:12px;background:#c9a84c;color:#0f2044;border:none;border-radius:6px;font-size:15px;font-weight:600;cursor:pointer;font-family:'DM Sans',sans-serif}.err{background:#fef2f2;color:#dc2626;padding:10px 14px;border-radius:6px;font-size:13px;margin-bottom:16px}.warn{background:#fffbeb;color:#b45309;padding:10px 14px;border-radius:6px;font-size:13px;margin-bottom:16px}</style></head>
<body><div class="card"><div class="logo">Bill<span>Zet</span></div><div class="sub">CA Dashboard Login</div>
{% if expired %}<div class="warn">Access expired. Please contact support.</div>{% endif %}
{% if err %}<div class="err">{{ err }}</div>{% endif %}
<form method="POST"><label>Username</label><input name="username" required autofocus><label>Password</label><input type="password" name="password" required><button class="btn">Login</button></form>
</div></body></html>""",err=err,expired=expired)

@app.route("/logout")
def logout():
    delete_session(session.get("ca_token","")); session.clear()
    return redirect("/login")

# â”€â”€ ADMIN â”€â”€
ADMIN_LOGIN_HTML="""<!DOCTYPE html><html><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>BillZet Admin Login</title>
<link href="https://fonts.googleapis.com/css2?family=Playfair+Display:wght@700&family=DM+Sans:wght@400;500&display=swap" rel="stylesheet">
<style>*{margin:0;padding:0;box-sizing:border-box}body{font-family:'DM Sans',sans-serif;background:#0f2044;min-height:100vh;display:flex;align-items:center;justify-content:center}.card{background:#fff;border-radius:12px;padding:44px 40px;width:100%;max-width:420px;box-shadow:0 20px 60px rgba(0,0,0,.3)}.logo{font-family:'Playfair Display',serif;font-size:32px;color:#0f2044;text-align:center;margin-bottom:6px}.logo span{color:#c9a84c}.sub{font-size:13px;color:#6b7280;text-align:center;margin-bottom:32px}.err{background:#fee2e2;color:#991b1b;padding:10px 14px;border-radius:6px;font-size:13px;margin-bottom:16px}label{font-size:12px;font-weight:500;color:#374151;text-transform:uppercase;letter-spacing:.05em;display:block;margin-bottom:5px}input{width:100%;padding:11px 14px;border:1px solid #e5e0d8;border-radius:6px;font-size:14px;font-family:'DM Sans',sans-serif;background:#f8f5f0;margin-bottom:18px}.btn{width:100%;padding:12px;background:#c9a84c;color:#0f2044;border:none;border-radius:6px;font-size:15px;font-weight:600;cursor:pointer;font-family:'DM Sans',sans-serif}.help{display:block;text-align:center;margin-top:12px;font-size:12px;color:#1d4ed8;text-decoration:none}.info{background:#eff6ff;color:#1d4ed8;padding:10px 14px;border-radius:6px;font-size:12px;margin-top:14px;line-height:1.5}</style></head>
<body><div class="card"><div class="logo">Bill<span>Zet</span></div><div class="sub">Admin Login</div>{% if err %}<div class="err">{{ err }}</div>{% endif %}<form method="POST"><label>Admin Password</label><input type="password" name="password" required autofocus><button class="btn">Enter Admin Panel</button></form><div class="help">Forgot password?</div><div class="info">Reset the admin password from your deployment environment.<br>Railway: Service -> Variables -> update <b>BILLZET_ADMIN_PASSWORD</b> -> save -> redeploy.<br>Local: set <b>BILLZET_ADMIN_PASSWORD</b> before starting BillZet again.</div></div></body></html>"""

@app.route("/admin",methods=["GET","POST"])
def admin():
    err=""
    if request.method=="POST":
        if request.form.get("password","") == ADMIN_PASSWORD:
            session["admin"]="ok"
            return redirect("/admin")
        err="Wrong admin password."
    if session.get("admin")!="ok":
        return render_template_string(ADMIN_LOGIN_HTML, err=err)
    cas=get_all_cas(); today=date.today().strftime("%Y-%m-%d")
    bill_counts={ca[0]:get_bill_count_for_ca(ca[0]) for ca in cas}
    ca_map = {ca[0]: ca for ca in cas}
    vendors = get_all_vendors()
    vendor_rows = []
    for vendor in vendors:
        total_vendor_bills, linked_vendor_bills = get_bill_counts_for_vendor(vendor[0])
        linked_ca = ca_map.get(vendor[7]) if vendor[7] else None
        sender_value = vendor[1] or ""
        channel = "WhatsApp" if sender_value.startswith("whatsapp:") else "Web/Test"
        vendor_rows.append({
            "id": vendor[0],
            "sender": sender_value,
            "channel": channel,
            "name": vendor[2],
            "gstin": vendor[3],
            "vendor_phone": vendor[5],
            "ca_phone": vendor[6],
            "ca_id": vendor[7],
            "registered_at": vendor[8],
            "linked_ca_name": linked_ca[3] if linked_ca else "",
            "linked_ca_phone": linked_ca[4] if linked_ca else "",
            "total_bills": total_vendor_bills,
            "linked_bills": linked_vendor_bills,
        })
    with db_connect() as c:
        total_bills=c.execute("SELECT COUNT(*) FROM bills").fetchone()[0]
        total_vendors=c.execute("SELECT COUNT(*) FROM vendors").fetchone()[0]
    active_cas=sum(1 for ca in cas if is_ca_active(ca))
    return render_template_string(ADMIN_HTML,cas=cas,today=today,bill_counts=bill_counts,total_cas=len(cas),total_vendors=total_vendors,total_bills=total_bills,active_cas=active_cas,vendor_rows=vendor_rows,msg=request.args.get("msg",""),err=request.args.get("err",""))

ADMIN_HTML="""<!DOCTYPE html><html><head><meta charset="UTF-8"><title>BillZet Admin</title>
<link href="https://fonts.googleapis.com/css2?family=Playfair+Display:wght@700&family=DM+Sans:wght@300;400;500&display=swap" rel="stylesheet">
<style>*{margin:0;padding:0;box-sizing:border-box}body{font-family:'DM Sans',sans-serif;background:#f8f5f0;color:#1a1a2e}header{background:#0f2044;padding:16px 32px;display:flex;align-items:center;justify-content:space-between}.logo{font-family:'Playfair Display',serif;color:#fff;font-size:20px}.logo span{color:#c9a84c}.badge{background:#c9a84c;color:#0f2044;padding:4px 12px;border-radius:4px;font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:.05em}.main{padding:28px 32px;max-width:1100px;margin:0 auto}h2{font-family:'Playfair Display',serif;color:#0f2044;font-size:22px;margin-bottom:20px}.section{background:#fff;border:1px solid #e5e0d8;border-radius:8px;padding:24px 28px;margin-bottom:24px}.section-title{font-size:12px;font-weight:600;text-transform:uppercase;letter-spacing:.08em;color:#6b7280;margin-bottom:16px}.form-row{display:flex;gap:12px;flex-wrap:wrap;margin-bottom:12px}.form-row input{padding:9px 12px;border:1px solid #e5e0d8;border-radius:4px;font-size:13px;font-family:'DM Sans',sans-serif;background:#f8f5f0;flex:1;min-width:140px}.btn{padding:9px 20px;border-radius:4px;font-size:13px;font-weight:500;cursor:pointer;border:none;font-family:'DM Sans',sans-serif;text-decoration:none;display:inline-block}.btn-gold{background:#c9a84c;color:#0f2044}.btn-green{background:#16a34a;color:#fff;font-size:11px;padding:5px 12px}.btn-red{background:#dc2626;color:#fff;font-size:11px;padding:5px 12px}.btn-grey{background:#6b7280;color:#fff;font-size:11px;padding:5px 12px}table{width:100%;border-collapse:collapse}thead{background:#0f2044}th{padding:10px 14px;text-align:left;font-size:11px;font-weight:600;letter-spacing:.06em;text-transform:uppercase;color:rgba(255,255,255,.8)}tbody tr{border-bottom:1px solid #e5e0d8}tbody tr:hover{background:#faf8f4}td{padding:10px 14px;font-size:13px}.active-badge{background:#dcfce7;color:#16a34a;padding:2px 8px;border-radius:10px;font-size:11px;font-weight:500}.inactive-badge{background:#fee2e2;color:#dc2626;padding:2px 8px;border-radius:10px;font-size:11px;font-weight:500}.expired-badge{background:#fef3c7;color:#b45309;padding:2px 8px;border-radius:10px;font-size:11px;font-weight:500}.msg-ok{background:#dcfce7;color:#166534;padding:10px 14px;border-radius:4px;font-size:13px;margin-bottom:16px}.msg-err{background:#fee2e2;color:#991b1b;padding:10px 14px;border-radius:4px;font-size:13px;margin-bottom:16px}input[type="date"]{padding:6px 10px;border:1px solid #e5e0d8;border-radius:4px;font-size:12px;font-family:'DM Sans',sans-serif}.stats-grid{display:grid;grid-template-columns:repeat(4,1fr);gap:16px}.stat{text-align:center;padding:16px;border:1px solid #e5e0d8;border-radius:8px}.stat-val{font-size:28px;font-weight:500;color:#0f2044}.stat-lbl{font-size:12px;color:#6b7280;margin-top:4px}</style></head>
<body><header><div class="logo">Bill<span>Zet</span></div><span class="badge">Admin Panel</span></header>
<div class="main"><h2>Control Panel</h2>
{% if msg %}<div class="msg-ok">{{ msg }}</div>{% endif %}
{% if err %}<div class="msg-err">{{ err }}</div>{% endif %}
<div class="section"><div class="section-title">Create New CA Account</div>
<form method="POST" action="/admin/create_ca">
<div class="form-row">
<input name="name" placeholder="CA Full Name *" required>
<input name="phone" placeholder="Phone *" required>
<input name="username" placeholder="Username *" required>
<input type="password" name="password" placeholder="Password *" required>
<input type="date" name="paid_until" title="Access expiry date">
</div>
<button type="submit" class="btn btn-gold">Create Account</button>
<span style="font-size:11px;color:#6b7280;margin-left:8px">Expiry date = when access stops. Leave blank = never expires.</span>
</form></div>
<div class="section"><div class="section-title">CA Accounts ({{ cas|length }})</div>
<table><thead><tr><th>#</th><th>Name</th><th>Username</th><th>Phone</th><th>Status</th><th>Paid Until</th><th>Bills</th><th>Actions</th></tr></thead>
<tbody>{% for ca in cas %}<tr>
<td>{{ loop.index }}</td><td><b>{{ ca[3] }}</b></td><td><code>{{ ca[1] }}</code></td><td>{{ ca[4] }}</td>
<td>{% if ca[5]==1 %}{% if ca[6] and ca[6]<today %}<span class="expired-badge">Expired</span>{% else %}<span class="active-badge">Active</span>{% endif %}{% else %}<span class="inactive-badge">Blocked</span>{% endif %}</td>
<td>{{ ca[6] or '-' }}</td><td>{{ bill_counts.get(ca[0],0) }}</td>
<td style="display:flex;gap:6px;align-items:center;flex-wrap:wrap">
{% if ca[5]==1 %}<form method="POST" action="/admin/toggle"><input type="hidden" name="ca_id" value="{{ ca[0] }}"><input type="hidden" name="active" value="0"><button type="submit" class="btn btn-red">Block</button></form>
{% else %}<form method="POST" action="/admin/toggle"><input type="hidden" name="ca_id" value="{{ ca[0] }}"><input type="hidden" name="active" value="1"><button type="submit" class="btn btn-green">Unblock</button></form>{% endif %}
<form method="POST" action="/admin/set_paid" style="display:flex;gap:6px;align-items:center"><input type="hidden" name="ca_id" value="{{ ca[0] }}"><input type="date" name="paid_until" value="{{ ca[6] or '' }}"><button type="submit" class="btn btn-grey">Set Expiry</button></form>
</td></tr>{% endfor %}</tbody></table></div>
<div class="section"><div class="section-title">System Overview</div>
<div class="stats-grid">
<div class="stat"><div class="stat-val">{{ total_cas }}</div><div class="stat-lbl">CA ACCOUNTS</div></div>
<div class="stat"><div class="stat-val">{{ total_vendors }}</div><div class="stat-lbl">VENDORS</div></div>
<div class="stat"><div class="stat-val">{{ total_bills }}</div><div class="stat-lbl">TOTAL BILLS</div></div>
<div class="stat"><div class="stat-val" style="color:#16a34a">{{ active_cas }}</div><div class="stat-lbl">ACTIVE CAs</div></div>
</div></div>
<div class="section"><div class="section-title">Vendor Directory (Debug View)</div>
<table><thead><tr><th>#</th><th>Vendor</th><th>Channel</th><th>Sender</th><th>Vendor Phone</th><th>CA Phone Saved</th><th>Linked CA</th><th>Bill Counts</th><th>Status</th><th>Delete</th></tr></thead>
<tbody>{% for v in vendor_rows %}<tr>
<td>{{ loop.index }}</td>
<td><b>{{ v.name }}</b><div style="font-size:11px;color:#6b7280;margin-top:3px">{{ v.gstin }}</div></td>
<td>{{ v.channel }}</td>
<td><code>{{ v.sender }}</code></td>
<td>{{ v.vendor_phone or "-" }}</td>
<td>{{ v.ca_phone or "-" }}</td>
<td>{% if v.ca_id %}<b>{{ v.linked_ca_name }}</b><div style="font-size:11px;color:#6b7280;margin-top:3px">{{ v.linked_ca_phone }}</div>{% else %}<span class="inactive-badge">Unlinked</span>{% endif %}</td>
<td>Total: {{ v.total_bills }}<div style="font-size:11px;color:#6b7280;margin-top:3px">Dashboard-linked: {{ v.linked_bills }}</div></td>
<td>{% if v.ca_id and v.total_bills == v.linked_bills %}<span class="active-badge">Healthy</span>{% elif v.ca_id %}<span class="expired-badge">Partial link</span>{% else %}<span class="inactive-badge">Needs CA link</span>{% endif %}</td>
<td><form method="POST" action="/admin/delete_vendor" onsubmit="return confirm('Delete vendor {{ v.name }}? This will also remove linked buyers, products, pending items, and bills for that vendor.');"><input type="hidden" name="vendor_id" value="{{ v.id }}"><button type="submit" class="btn btn-red">Delete</button></form></td>
</tr>{% endfor %}</tbody></table></div></div></body></html>"""

@app.route("/admin/logout")
def admin_logout():
    session.pop("admin", None)
    return redirect("/admin")

@app.route("/admin/create_ca",methods=["POST"])
def admin_create_ca():
    if session.get("admin")!="ok": return redirect("/admin")
    name=request.form.get("name","").strip(); phone=request.form.get("phone","").strip()
    username=request.form.get("username","").strip(); password=request.form.get("password","").strip()
    paid_until=request.form.get("paid_until","").strip()
    if not all([name,phone,username,password]): return redirect("/admin?err=All+fields+required")
    if get_ca_by_username(username): return redirect("/admin?err=Username+already+exists")
    create_ca(username,password,name,phone)
    if paid_until:
        ca=get_ca_by_username(username)
        if ca: set_paid_until(ca[0],paid_until)
    return redirect(f"/admin?msg=CA+account+created+for+{name}")

@app.route("/admin/toggle",methods=["POST"])
def admin_toggle():
    if session.get("admin")!="ok": return redirect("/admin")
    toggle_ca(int(request.form.get("ca_id",0)),int(request.form.get("active",1)))
    status="unblocked" if request.form.get("active")=="1" else "blocked"
    return redirect(f"/admin?msg=Account+{status}")

@app.route("/admin/set_paid",methods=["POST"])
def admin_set_paid():
    if session.get("admin")!="ok": return redirect("/admin")
    set_paid_until(int(request.form.get("ca_id",0)),request.form.get("paid_until","").strip())
    return redirect("/admin?msg=Expiry+date+updated")

@app.route("/admin/delete_vendor",methods=["POST"])
def admin_delete_vendor():
    if session.get("admin")!="ok": return redirect("/admin")
    vendor_id = int(request.form.get("vendor_id",0) or 0)
    vendor = get_vendor_by_id(vendor_id)
    if not vendor:
        return redirect("/admin?err=Vendor+not+found")
    with db_connect() as c:
        c.execute("DELETE FROM bills WHERE vendor_id=?", (vendor_id,))
        c.execute("DELETE FROM buyers WHERE vendor_id=?", (vendor_id,))
        c.execute("DELETE FROM vendor_products WHERE vendor_id=?", (vendor_id,))
        c.execute("DELETE FROM purchases WHERE vendor_id=?", (vendor_id,))
        c.execute("DELETE FROM pending WHERE sender=?", (vendor[1],))
        c.execute("DELETE FROM invoice_sequences WHERE vendor_id=?", (vendor_id,))
        c.execute("DELETE FROM vendors WHERE id=?", (vendor_id,))
    vendor_name = (vendor[2] or "Vendor").replace(" ", "+")
    return redirect(f"/admin?msg=Vendor+deleted:+{vendor_name}")

# â”€â”€ WhatsApp â”€â”€
@app.route("/whatsapp",methods=["POST"])
def whatsapp():
    msg=request.form.get("Body","").strip(); sender=request.form.get("From","")
    reply=process(sender,msg)
    if TWILIO_OK:
        r=MessagingResponse(); r.message(reply)
        return str(r),200,{"Content-Type":"text/xml"}
    return jsonify({"reply":reply})

@app.route("/test",methods=["POST"])
def test():
    data=request.json or {}
    return jsonify({"reply":process(data.get("sender","test"),data.get("message",""))})

# â”€â”€ Vendor PDF (token-based, no login needed) â”€â”€
@app.route("/bill/<token>")
def vendor_bill(token):
    bill=get_bill_by_token(token)
    if not bill: return "Bill not found.",404
    if not pdf_token_is_valid(bill): return "PDF link expired.",410
    pdf_path=bill[16]
    if pdf_path and os.path.exists(pdf_path):
        return send_file(pdf_path,as_attachment=False,download_name=f"{bill[1]}.pdf")
    return "PDF not available.",404

# â”€â”€ Protected dashboard â”€â”€
DASHBOARD_HTML="""<!DOCTYPE html><html lang="en"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>BillZet</title>
<link href="https://fonts.googleapis.com/css2?family=Playfair+Display:wght@700&family=DM+Sans:wght@300;400;500&display=swap" rel="stylesheet">
<style>:root{--navy:#0f2044;--gold:#c9a84c;--cream:#f8f5f0;--white:#fff;--text:#1a1a2e;--muted:#6b7280;--border:#e5e0d8}*{margin:0;padding:0;box-sizing:border-box}body{font-family:'DM Sans',sans-serif;background:var(--cream);color:var(--text)}header{background:var(--navy);padding:16px 32px;display:flex;align-items:center;justify-content:space-between}.logo{font-family:'Playfair Display',serif;color:#fff;font-size:20px}.logo span{color:var(--gold)}.ca-name{font-size:13px;color:rgba(255,255,255,.6);margin-left:12px}.btn{padding:9px 20px;border-radius:4px;font-size:13px;font-weight:500;cursor:pointer;border:none;font-family:'DM Sans',sans-serif;text-decoration:none;display:inline-block}.btn-gold{background:var(--gold);color:var(--navy)}.btn-ghost{background:transparent;color:rgba(255,255,255,.7);border:1px solid rgba(255,255,255,.25)}.btn-red{background:#dc2626;color:#fff;font-size:12px;padding:7px 14px}.main{padding:28px 32px;max-width:1400px;margin:0 auto}.stats{display:grid;grid-template-columns:repeat(4,1fr);gap:16px;margin-bottom:24px}.card{background:var(--white);border:1px solid var(--border);border-radius:8px;padding:20px 24px}.clabel{font-size:11px;text-transform:uppercase;letter-spacing:.08em;color:var(--muted);margin-bottom:8px}.cvalue{font-size:26px;font-weight:500;color:var(--navy)}.csub{font-size:12px;color:var(--muted);margin-top:4px}.filters{background:var(--white);border:1px solid var(--border);border-radius:8px;padding:14px 20px;margin-bottom:18px;display:flex;gap:12px;align-items:center;flex-wrap:wrap}.filters input,.filters select{padding:8px 12px;border:1px solid var(--border);border-radius:4px;font-size:13px;font-family:'DM Sans',sans-serif;background:var(--cream)}table{width:100%;border-collapse:collapse;background:var(--white);border-radius:8px;overflow:hidden;border:1px solid var(--border)}thead{background:var(--navy)}th{padding:11px 14px;text-align:left;font-size:11px;font-weight:600;letter-spacing:.06em;text-transform:uppercase;color:rgba(255,255,255,.8)}tbody tr{border-bottom:1px solid var(--border)}tbody tr:hover{background:#faf8f4}td{padding:11px 14px;font-size:13px}.inv{font-size:11px;color:var(--gold);font-weight:600}.gstin{font-size:11px;color:var(--muted);font-family:monospace}.amt{font-weight:500;color:var(--navy)}tfoot td{font-weight:700;border-top:2px solid var(--navy);background:#f0f4f0;padding:11px 14px}.hsn{background:#f0f4f0;border-radius:3px;padding:2px 6px;font-size:11px;font-family:monospace}.vtag{background:#e8f0fe;color:#1a3a7c;border-radius:3px;padding:2px 7px;font-size:11px;font-weight:500}</style></head>
<body><header>
<div style="display:flex;align-items:center"><div class="logo">Bill<span>Zet</span></div><span class="ca-name">{{ ca_name }}</span></div>
<div style="display:flex;gap:10px"><a href="/vendors" class="btn btn-ghost">Vendors ({{ total_vendors }})</a><a href="/products" class="btn btn-ghost">Products</a><a href="/purchases" class="btn btn-ghost">Purchases</a><button class="btn btn-ghost" type="button" onclick="exportBills('xlsx')">Filtered XLSX</button><button class="btn btn-ghost" type="button" onclick="exportBills('json')">Sales JSON</button><button class="btn btn-ghost" type="button" onclick="exportBills('gstr1')">GSTR-1 JSON</button><button class="btn btn-ghost" type="button" onclick="exportBills('compugst')">CompuGST XLSX</button><a href="/export" class="btn btn-gold">All Bills XLSX</a><a href="/logout" class="btn btn-red">Logout</a></div>
</header>
<div class="main">
<div class="stats">
<div class="card"><div class="clabel">Total Bills</div><div class="cvalue">{{ total_bills }}</div><div class="csub">all time</div></div>
<div class="card"><div class="clabel">Taxable Amount</div><div class="cvalue">Rs {{ "{:,.0f}".format(total_amt) }}</div></div>
<div class="card"><div class="clabel">Total GST</div><div class="cvalue">Rs {{ "{:,.0f}".format(total_gst) }}</div><div class="csub">CGST + SGST</div></div>
<div class="card"><div class="clabel">Invoice Value</div><div class="cvalue">Rs {{ "{:,.0f}".format(total_inv) }}</div></div>
</div>
<div class="filters">
<input id="fn" placeholder="Buyer name..." oninput="ft()">
<input id="fv" placeholder="Vendor name..." oninput="ft()">
<select id="fm" onchange="ft()"><option value="">All months</option>{% for m in months %}<option>{{ m }}</option>{% endfor %}</select>
<button class="btn" onclick="cl()" style="background:#f3f4f6;border:1px solid var(--border)">Clear</button>
</div>
<table>
<thead><tr><th>Invoice</th><th>Date</th><th>Vendor</th><th>Buyer</th><th>GSTIN</th><th>Item</th><th>HSN</th><th>Qty</th><th>Rate</th><th>Amount</th><th>CGST</th><th>SGST</th><th>Total</th><th>PDF</th></tr></thead>
<tbody id="tb">
{% for b in bills %}<tr>
<td><span class="inv">{{ b[1] }}</span></td><td>{{ b[2] }}</td>
<td><span class="vtag">{{ b[3] }}</span></td><td><b>{{ b[4] }}</b></td>
<td><span class="gstin">{{ b[5] }}</span></td><td>{{ b[6] }}</td>
<td><span class="hsn">{{ b[7] }}</span></td><td>{{ b[8] }}</td>
<td>{{ "%.2f"|format(b[9]) }}</td><td class="amt">Rs {{ "{:,.2f}".format(b[10]) }}</td>
<td>Rs {{ "{:,.2f}".format(b[13]) }}</td><td>Rs {{ "{:,.2f}".format(b[14]) }}</td>
<td class="amt"><b>Rs {{ "{:,.2f}".format(b[15]) }}</b></td>
<td><a href="/pdf/{{ b[1] }}" style="color:var(--gold);font-size:12px">PDF</a></td>
</tr>{% endfor %}
</tbody>
<tfoot><tr><td colspan="9">TOTAL</td><td>Rs {{ "{:,.2f}".format(total_amt) }}</td><td>Rs {{ "{:,.2f}".format(total_cgst) }}</td><td>Rs {{ "{:,.2f}".format(total_sgst) }}</td><td>Rs {{ "{:,.2f}".format(total_inv) }}</td><td></td></tr></tfoot>
</table></div>
<script>
function ft(){const n=document.getElementById('fn').value.toLowerCase(),v=document.getElementById('fv').value.toLowerCase(),m=document.getElementById('fm').value.toLowerCase();document.querySelectorAll('#tb tr').forEach(r=>{const nm=r.cells[3]?.textContent.toLowerCase()||'',vn=r.cells[2]?.textContent.toLowerCase()||'',dt=r.cells[1]?.textContent.toLowerCase()||'';r.style.display=(!n||nm.includes(n))&&(!v||vn.includes(v))&&(!m||dt.includes(m))?'':'none';});}
function cl(){document.getElementById('fn').value='';document.getElementById('fv').value='';document.getElementById('fm').value='';ft();}
function exportBills(format){const month=document.getElementById('fm').value;const q=new URLSearchParams();if(month)q.set('month',month);if(format&&format!=='xlsx')q.set('format',format);window.location.href='/export'+(q.toString()?'?'+q.toString():'');}
</script></body></html>"""

@app.route("/")
def landing():
    return render_template("landing.html")

@app.route("/privacy")
@app.route("/data-deletion")
def privacy():
    return render_template("privacy.html")

@app.route("/dashboard")
@ca_required
def dashboard(ca):
    bills=get_bills_for_ca(ca[0]); vendors=get_manageable_vendors_for_ca(ca)
    records=[bill_row_to_record(b) for b in bills]
    total_amt=sum(r["amount"] for r in records); total_cgst=sum(r["cgst"] for r in records)
    total_sgst=sum(r["sgst"] for r in records); total_igst=sum(r["igst"] for r in records); total_inv=sum(r["invoice_value"] for r in records)
    months=sorted(set(b[2][3:] for b in bills if b[2] and len(b[2])>=5),reverse=True)
    return render_template_string(DASHBOARD_HTML,bills=bills,total_bills=len(bills),total_vendors=len(vendors),ca_name=ca[3],total_amt=total_amt,total_cgst=total_cgst,total_sgst=total_sgst,total_gst=total_cgst+total_sgst+total_igst,total_inv=total_inv,months=months)

# â”€â”€ Vendors page â”€â”€
VENDORS_HTML="""<!DOCTYPE html><html><head><meta charset="UTF-8"><title>BillZet Vendors</title>
<link href="https://fonts.googleapis.com/css2?family=Playfair+Display:wght@700&family=DM+Sans:wght@300;400;500&display=swap" rel="stylesheet">
<style>:root{--navy:#0f2044;--gold:#c9a84c;--cream:#f8f5f0;--white:#fff;--muted:#6b7280;--border:#e5e0d8}*{margin:0;padding:0;box-sizing:border-box}body{font-family:'DM Sans',sans-serif;background:var(--cream)}header{background:var(--navy);padding:16px 32px;display:flex;align-items:center;justify-content:space-between}.logo{font-family:'Playfair Display',serif;color:#fff;font-size:20px}.logo span{color:var(--gold)}.btn{padding:9px 20px;border-radius:4px;font-size:13px;font-weight:500;cursor:pointer;border:none;font-family:'DM Sans',sans-serif;text-decoration:none;display:inline-block}.btn-gold{background:var(--gold);color:var(--navy)}.btn-ghost{background:transparent;color:rgba(255,255,255,.7);border:1px solid rgba(255,255,255,.25)}.main{padding:28px 32px;max-width:1220px;margin:0 auto}h2{font-family:'Playfair Display',serif;color:var(--navy);font-size:24px;margin-bottom:20px}.fc{background:#fff;border:1px solid var(--border);border-radius:8px;padding:24px 28px;margin-bottom:28px}.fg{display:grid;grid-template-columns:1fr 1fr;gap:14px}.fgrp{display:flex;flex-direction:column;gap:5px}label{font-size:12px;color:var(--muted);font-weight:500;text-transform:uppercase;letter-spacing:.05em}input,textarea,select{padding:9px 12px;border:1px solid var(--border);border-radius:4px;font-size:14px;font-family:'DM Sans',sans-serif;background:var(--cream)}textarea{min-height:92px;resize:vertical}input:focus,textarea:focus,select:focus{outline:none;border-color:var(--gold)}.hint{font-size:11px;color:var(--muted);margin-top:2px}.fa{margin-top:18px;display:flex;gap:10px;align-items:center;flex-wrap:wrap}.bs{background:var(--gold);color:var(--navy);padding:10px 28px;border-radius:4px;font-size:14px;font-weight:500;cursor:pointer;border:none;font-family:'DM Sans',sans-serif}.ok{color:#16a34a;font-size:13px;display:none}.er{color:#dc2626;font-size:13px;display:none}.panel{display:none;border:1px solid var(--border);background:#fffdf8;border-radius:8px;padding:18px 20px;margin:0 0 20px 0}.panel.open{display:block}table{width:100%;border-collapse:collapse;background:#fff;border-radius:8px;overflow:hidden;border:1px solid var(--border)}thead{background:var(--navy)}th{padding:11px 14px;text-align:left;font-size:11px;font-weight:600;letter-spacing:.06em;text-transform:uppercase;color:rgba(255,255,255,.8)}tbody tr{border-bottom:1px solid var(--border)}td{padding:11px 14px;font-size:13px;vertical-align:top}.gstin{font-size:11px;font-family:monospace;color:var(--muted)}.del,.editBtn{background:transparent;padding:4px 10px;border-radius:4px;font-size:11px;cursor:pointer;font-family:'DM Sans',sans-serif}.del{border:1px solid #fca5a5;color:#dc2626}.editBtn{border:1px solid #93c5fd;color:#1d4ed8;margin-right:6px}.ab{background:#dcfce7;color:#16a34a;padding:2px 8px;border-radius:10px;font-size:11px;font-weight:500}.warn{background:#fef3c7;color:#92400e;padding:2px 8px;border-radius:10px;font-size:11px;font-weight:500}.actions{white-space:nowrap}.caTag{font-size:11px;color:var(--muted)}.sub{font-size:11px;color:var(--muted);margin-top:3px}</style></head>
<body><header><div class="logo">Bill<span>Zet</span></div><div style="display:flex;gap:10px"><a href="/dashboard" class="btn btn-ghost">Dashboard</a><a href="/products" class="btn btn-ghost">Products</a><a href="/chat" class="btn btn-gold">Vendor Chat</a></div></header>
<div class="main"><h2>Vendor Management</h2>
<div class="fc"><div style="font-size:14px;font-weight:600;color:#0f2044;margin-bottom:16px;text-transform:uppercase;letter-spacing:.05em">Add New Vendor</div>
<div class="fg">
<div class="fgrp"><label>Firm Name *</label><input id="vN" placeholder="e.g. Moolchand Polymers"></div>
<div class="fgrp"><label>GSTIN</label><input id="vG" placeholder="e.g. 22AENPJ5428A1ZX"><span class="hint">Leave blank if unregistered</span></div>
<div class="fgrp"><label>Vendor Mobile *</label><input id="vP" placeholder="e.g. 9525413875" maxlength="10"></div>
<div class="fgrp"><label>Address</label><input id="vA" placeholder="e.g. Bhanpuri, Raipur"></div>
<div class="fgrp"><label>Email</label><input id="vE" placeholder="e.g. billing@firm.com"></div>
<div class="fgrp"><label>State</label><input id="vS" placeholder="e.g. Chhattisgarh"></div>
<div class="fgrp"><label>State Code</label><input id="vSC" placeholder="e.g. 22" maxlength="2"></div>
<div class="fgrp"><label>Bank Name</label><input id="vBN" placeholder="e.g. SBI Raipur"></div>
<div class="fgrp"><label>Bank Account No.</label><input id="vBA" placeholder="e.g. 1234567890"></div>
<div class="fgrp"><label>Bank IFSC</label><input id="vIF" placeholder="e.g. SBIN0001234"></div>
<div class="fgrp" style="grid-column:1 / -1"><label>Terms & Conditions</label><textarea id="vT" placeholder="e.g. Goods once sold will not be taken back."></textarea></div>
</div>
<div class="fa"><button class="bs" onclick="addV()">Add Vendor</button><span class="ok" id="ok">Added!</span><span class="er" id="er"></span></div>
</div>
<div class="panel" id="editPanel">
<div style="font-size:14px;font-weight:600;color:#0f2044;margin-bottom:16px;text-transform:uppercase;letter-spacing:.05em">Edit Vendor / Assign CA</div>
<input type="hidden" id="eId">
<div class="fg">
<div class="fgrp"><label>Firm Name *</label><input id="eN"></div>
<div class="fgrp"><label>GSTIN</label><input id="eG"></div>
<div class="fgrp"><label>Vendor Mobile *</label><input id="eP" maxlength="10"></div>
<div class="fgrp"><label>Address</label><input id="eA"></div>
<div class="fgrp"><label>Email</label><input id="eE"></div>
<div class="fgrp"><label>State</label><input id="eS"></div>
<div class="fgrp"><label>State Code</label><input id="eSC" maxlength="2"></div>
<div class="fgrp"><label>Assign CA</label><select id="eCA"><option value="">Keep unassigned</option>{% for c in all_cas %}<option value="{{ c[0] }}">{{ c[3] }}{% if c[1] %} ({{ c[1] }}){% endif %}</option>{% endfor %}</select></div>
<div class="fgrp"><label>Bank Name</label><input id="eBN"></div>
<div class="fgrp"><label>Bank Account No.</label><input id="eBA"></div>
<div class="fgrp"><label>Bank IFSC</label><input id="eIF"></div>
<div class="fgrp" style="grid-column:1 / -1"><label>Terms & Conditions</label><textarea id="eT"></textarea></div>
</div>
<div class="fa"><button class="bs" onclick="saveEdit()">Save Changes</button><button class="editBtn" onclick="closeEdit()">Cancel</button><span class="ok" id="eok">Saved!</span><span class="er" id="eer"></span></div>
</div>
<table><thead><tr><th>#</th><th>Firm Name</th><th>GSTIN</th><th>Phone</th><th>Linked CA</th><th>Status</th><th>Registered</th><th>Action</th></tr></thead>
<tbody id="vt">{% for i,r in vendors %}<tr id="vr-{{ r[0] }}">
<td>{{ i }}</td><td><b>{{ r[2] }}</b></td><td><span class="gstin">{{ r[3] }}</span></td><td>{{ r[5] }}</td>
<td>{% if ca_map.get(r[7]) %}<b>{{ ca_map[r[7]][3] }}</b><div class="sub">{{ ca_map[r[7]][4] or '' }}</div>{% else %}<span class="caTag">Not linked yet</span><div class="sub">{{ r[6] or '' }}</div>{% endif %}</td>
<td>{% if r[7] %}<span class="ab">Assigned</span>{% else %}<span class="warn">Needs CA link</span>{% endif %}</td><td>{{ r[8][:10] if r[8] else '-' }}</td>
<td class="actions"><button class="editBtn" onclick="openEdit({{ r[0] }})">Edit / Assign CA</button><button class="del" onclick="delV({{ r[0] }},'{{ r[2] }}')">Remove</button></td>
</tr>{% endfor %}</tbody></table>
<p style="font-size:13px;color:#6b7280;margin-top:12px">Total: {{ vendors|length }} vendor(s)</p>
</div>
<script>
const vendorsData={{ vendors_json|safe }};
async function addV(){
  const n=document.getElementById('vN').value.trim(),g=document.getElementById('vG').value.trim(),p=document.getElementById('vP').value.trim(),a=document.getElementById('vA').value.trim(),e=document.getElementById('vE').value.trim(),s=document.getElementById('vS').value.trim(),sc=document.getElementById('vSC').value.trim(),bn=document.getElementById('vBN').value.trim(),ba=document.getElementById('vBA').value.trim(),bi=document.getElementById('vIF').value.trim(),t=document.getElementById('vT').value.trim();
  const ok=document.getElementById('ok'),er=document.getElementById('er');ok.style.display='none';er.style.display='none';
  if(!n){er.textContent='Firm name required.';er.style.display='inline';return;}
  if(!p||p.length<10){er.textContent='Valid 10-digit phone required.';er.style.display='inline';return;}
  const r=await fetch('/api/add_vendor',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({name:n,gstin:g,phone:p,address:a,email:e,state:s,state_code:sc,bank_name:bn,bank_account_no:ba,bank_ifsc:bi,terms_text:t})});
  const d=await r.json();
  if(d.success){ok.style.display='inline';setTimeout(()=>location.reload(),800);}
  else{er.textContent=d.error||'Error.';er.style.display='inline';}
}
function openEdit(id){
  const row=vendorsData.find(v=>v.id===id);
  if(!row)return;
  document.getElementById('editPanel').classList.add('open');
  document.getElementById('eId').value=row.id;
  document.getElementById('eN').value=row.name||'';
  document.getElementById('eG').value=row.gstin||'';
  document.getElementById('eP').value=row.phone||'';
  document.getElementById('eA').value=row.address||'';
  document.getElementById('eE').value=row.email||'';
  document.getElementById('eS').value=row.state||'';
  document.getElementById('eSC').value=row.state_code||'';
  document.getElementById('eCA').value=row.ca_id ? String(row.ca_id) : '';
  document.getElementById('eBN').value=row.bank_name||'';
  document.getElementById('eBA').value=row.bank_account_no||'';
  document.getElementById('eIF').value=row.bank_ifsc||'';
  document.getElementById('eT').value=row.terms_text||'';
  document.getElementById('eok').style.display='none';
  document.getElementById('eer').style.display='none';
  window.scrollTo({top:document.getElementById('editPanel').offsetTop-16,behavior:'smooth'});
}
function closeEdit(){
  document.getElementById('editPanel').classList.remove('open');
}
async function saveEdit(){
  const payload={id:Number(document.getElementById('eId').value),name:document.getElementById('eN').value.trim(),gstin:document.getElementById('eG').value.trim(),phone:document.getElementById('eP').value.trim(),address:document.getElementById('eA').value.trim(),email:document.getElementById('eE').value.trim(),state:document.getElementById('eS').value.trim(),state_code:document.getElementById('eSC').value.trim(),ca_id:document.getElementById('eCA').value,bank_name:document.getElementById('eBN').value.trim(),bank_account_no:document.getElementById('eBA').value.trim(),bank_ifsc:document.getElementById('eIF').value.trim(),terms_text:document.getElementById('eT').value.trim()};
  const ok=document.getElementById('eok'),er=document.getElementById('eer');ok.style.display='none';er.style.display='none';
  if(!payload.name){er.textContent='Firm name required.';er.style.display='inline';return;}
  if(!payload.phone||payload.phone.length<10){er.textContent='Valid 10-digit phone required.';er.style.display='inline';return;}
  const r=await fetch('/api/update_vendor',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(payload)});
  const d=await r.json();
  if(d.success){ok.style.display='inline';setTimeout(()=>location.reload(),700);}
  else{er.textContent=d.error||'Error.';er.style.display='inline';}
}
async function delV(id,name){
  if(!confirm(`Remove "${name}"?`))return;
  const r=await fetch('/api/delete_vendor',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({id})});
  const d=await r.json();
  if(d.success)document.getElementById('vr-'+id)?.remove();
}
</script></body></html>"""

@app.route("/vendors")
@ca_required
def vendors_page(ca):
    rows=get_manageable_vendors_for_ca(ca)
    all_cas=get_all_cas()
    ca_map={c[0]:c for c in all_cas}
    vendors_json=json.dumps([{"id":r[0],"sender":r[1],"name":r[2],"gstin":r[3],"address":r[4],"phone":r[5],"ca_phone":r[6],"ca_id":r[7],"email":r[9],"state":r[10],"state_code":r[11],"bank_name":r[12],"bank_account_no":r[13],"bank_ifsc":r[14],"terms_text":r[15]} for r in rows])
    return render_template_string(VENDORS_HTML,vendors=list(enumerate(rows,1)),all_cas=all_cas,ca_map=ca_map,vendors_json=vendors_json)

PRODUCTS_HTML="""<!DOCTYPE html><html><head><meta charset="UTF-8"><title>BillZet Products</title>
<link href="https://fonts.googleapis.com/css2?family=Playfair+Display:wght@700&family=DM+Sans:wght@300;400;500&display=swap" rel="stylesheet">
<style>:root{--navy:#0f2044;--gold:#c9a84c;--cream:#f8f5f0;--white:#fff;--muted:#6b7280;--border:#e5e0d8}*{margin:0;padding:0;box-sizing:border-box}body{font-family:'DM Sans',sans-serif;background:var(--cream)}header{background:var(--navy);padding:16px 32px;display:flex;align-items:center;justify-content:space-between}.logo{font-family:'Playfair Display',serif;color:#fff;font-size:20px}.logo span{color:var(--gold)}.btn{padding:9px 20px;border-radius:4px;font-size:13px;font-weight:500;cursor:pointer;border:none;font-family:'DM Sans',sans-serif;text-decoration:none;display:inline-block}.btn-gold{background:var(--gold);color:var(--navy)}.btn-ghost{background:transparent;color:rgba(255,255,255,.7);border:1px solid rgba(255,255,255,.25)}.main{padding:28px 32px;max-width:1180px;margin:0 auto}.card{background:#fff;border:1px solid var(--border);border-radius:8px;padding:24px 28px;margin-bottom:24px}.grid{display:grid;grid-template-columns:repeat(2,1fr);gap:14px}.fgrp{display:flex;flex-direction:column;gap:5px}label{font-size:12px;color:var(--muted);font-weight:500;text-transform:uppercase;letter-spacing:.05em}input,select{padding:9px 12px;border:1px solid var(--border);border-radius:4px;font-size:14px;font-family:'DM Sans',sans-serif;background:var(--cream)}table{width:100%;border-collapse:collapse;background:#fff;border:1px solid var(--border);border-radius:8px;overflow:hidden}thead{background:var(--navy)}th{padding:11px 14px;text-align:left;font-size:11px;font-weight:600;letter-spacing:.06em;text-transform:uppercase;color:rgba(255,255,255,.8)}td{padding:11px 14px;font-size:13px;border-bottom:1px solid var(--border)}.del{background:transparent;border:1px solid #fca5a5;color:#dc2626;padding:4px 10px;border-radius:4px;font-size:11px;cursor:pointer;font-family:'DM Sans',sans-serif}.ok{color:#16a34a;font-size:13px;display:none}.er{color:#dc2626;font-size:13px;display:none}</style></head>
<body><header><div class="logo">Bill<span>Zet</span></div><div style="display:flex;gap:10px"><a href="/dashboard" class="btn btn-ghost">Dashboard</a><a href="/vendors" class="btn btn-ghost">Vendors</a><a href="/hsn" class="btn btn-ghost">HSN Master</a><a href="/chat" class="btn btn-gold">Vendor Chat</a></div></header>
<div class="main">
<div class="card"><div style="font-size:14px;font-weight:600;color:#0f2044;margin-bottom:16px;text-transform:uppercase;letter-spacing:.05em">Vendor Product Master</div>
<div class="grid">
<div class="fgrp"><label>Vendor *</label><select id="pv"><option value="">Select vendor</option>{% for v in vendors %}<option value="{{ v[0] }}">{{ v[2] }}</option>{% endfor %}</select></div>
<div class="fgrp"><label>Product Name *</label><input id="pn" placeholder="e.g. Plastic Bags"></div>
<div class="fgrp"><label>Aliases</label><input id="pa" placeholder="e.g. bags, bag, plastic bag"></div>
<div class="fgrp"><label>Unit</label><input id="pu" placeholder="e.g. NOS" value="NOS"></div>
<div class="fgrp"><label>HSN Code *</label><input id="ph" placeholder="e.g. 39239090"></div>
<div class="fgrp"><label>HSN Description</label><input id="pd" placeholder="e.g. Plastic articles"></div>
<div class="fgrp"><label>Total GST %</label><input id="pg" type="number" step="0.01" min="0" placeholder="e.g. 18" value="18"></div>
</div>
<div style="margin-top:18px;display:flex;gap:10px;align-items:center"><button class="btn btn-gold" onclick="addP()">Save Product</button><span class="ok" id="ok">Saved!</span><span class="er" id="er"></span></div>
</div>
<table><thead><tr><th>Vendor</th><th>Product</th><th>Aliases</th><th>Unit</th><th>HSN</th><th>GST</th><th>Action</th></tr></thead><tbody id="pt">{% for p in products %}<tr id="pr-{{ p.id }}"><td>{{ p.vendor_name }}</td><td><b>{{ p.name }}</b></td><td>{{ p.aliases or '-' }}</td><td>{{ p.unit }}</td><td><code>{{ p.hsn_code }}</code></td><td>{{ p.gst_display }}</td><td><button class="del" onclick="delP({{ p.id }})">Remove</button></td></tr>{% endfor %}</tbody></table>
</div>
<script>
async function addP(){
  const vendorId=document.getElementById('pv').value,name=document.getElementById('pn').value.trim(),aliases=document.getElementById('pa').value.trim(),unit=document.getElementById('pu').value.trim(),hsn=document.getElementById('ph').value.trim(),hsnDescription=document.getElementById('pd').value.trim(),gstRate=document.getElementById('pg').value.trim();
  const ok=document.getElementById('ok'),er=document.getElementById('er');ok.style.display='none';er.style.display='none';
  if(!vendorId){er.textContent='Vendor required.';er.style.display='inline';return;}
  if(!name){er.textContent='Product name required.';er.style.display='inline';return;}
  if(!hsn){er.textContent='HSN code required.';er.style.display='inline';return;}
  const r=await fetch('/api/add_product',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({vendor_id:vendorId,name,aliases,unit,hsn_code:hsn,hsn_description:hsnDescription,gst_rate:gstRate})});
  const d=await r.json();
  if(d.success){ok.style.display='inline';setTimeout(()=>location.reload(),700);}
  else{er.textContent=d.error||'Error.';er.style.display='inline';}
}
async function delP(id){
  if(!confirm('Remove this product?'))return;
  const r=await fetch('/api/delete_product',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({id})});
  const d=await r.json();
  if(d.success)document.getElementById('pr-'+id)?.remove();
}
</script></body></html>"""

@app.route("/products")
@ca_required
def products_page(ca):
    vendors=get_manageable_vendors_for_ca(ca)
    vendor_map={v[0]:v[2] for v in vendors}
    products=[]
    for v in vendors:
        for row in get_products_for_vendor(v[0]):
            cgst = row[9] if len(row) > 9 and row[9] is not None else None
            sgst = row[10] if len(row) > 10 and row[10] is not None else None
            gst_display = f"{round(float(cgst) + float(sgst))}%" if cgst is not None and sgst is not None else "-"
            products.append({
                "id": row[0],
                "vendor_id": row[1],
                "vendor_name": vendor_map.get(row[1], "-"),
                "name": row[2],
                "aliases": row[3] or "",
                "unit": row[4],
                "hsn_code": row[5],
                "gst_display": gst_display,
            })
    return render_template_string(PRODUCTS_HTML,vendors=vendors,products=products)

PURCHASES_HTML="""<!DOCTYPE html><html><head><meta charset="UTF-8"><title>BillZet Purchases</title>
<link href="https://fonts.googleapis.com/css2?family=Playfair+Display:wght@700&family=DM+Sans:wght@300;400;500&display=swap" rel="stylesheet">
<style>:root{--navy:#0f2044;--gold:#c9a84c;--cream:#f8f5f0;--white:#fff;--muted:#6b7280;--border:#e5e0d8}*{margin:0;padding:0;box-sizing:border-box}body{font-family:'DM Sans',sans-serif;background:var(--cream)}header{background:var(--navy);padding:16px 32px;display:flex;align-items:center;justify-content:space-between}.logo{font-family:'Playfair Display',serif;color:#fff;font-size:20px}.logo span{color:var(--gold)}.btn{padding:9px 20px;border-radius:4px;font-size:13px;font-weight:500;cursor:pointer;border:none;font-family:'DM Sans',sans-serif;text-decoration:none;display:inline-block}.btn-gold{background:var(--gold);color:var(--navy)}.btn-ghost{background:transparent;color:rgba(255,255,255,.7);border:1px solid rgba(255,255,255,.25)}.main{padding:28px 32px;max-width:1280px;margin:0 auto}.card{background:#fff;border:1px solid var(--border);border-radius:8px;padding:24px 28px;margin-bottom:24px}.stats{display:grid;grid-template-columns:repeat(4,1fr);gap:16px;margin-bottom:24px}.stat{background:#fff;border:1px solid var(--border);border-radius:8px;padding:18px 20px}.sl{font-size:11px;text-transform:uppercase;letter-spacing:.06em;color:var(--muted)}.sv{font-size:24px;color:var(--navy);font-weight:600;margin-top:8px}.hint{font-size:12px;color:var(--muted);margin-top:8px}.msg-ok{background:#dcfce7;color:#166534;padding:10px 14px;border-radius:4px;font-size:13px;margin-bottom:16px}.msg-err{background:#fee2e2;color:#991b1b;padding:10px 14px;border-radius:4px;font-size:13px;margin-bottom:16px}table{width:100%;border-collapse:collapse;background:#fff;border:1px solid var(--border);border-radius:8px;overflow:hidden}thead{background:var(--navy)}th{padding:10px 12px;text-align:left;font-size:11px;font-weight:600;letter-spacing:.06em;text-transform:uppercase;color:rgba(255,255,255,.8)}td{padding:10px 12px;font-size:12px;border-bottom:1px solid var(--border)}.bad{color:#b91c1c;font-weight:600}.ok{color:#166534;font-weight:600}</style></head>
<body><header><div class="logo">Bill<span>Zet</span></div><div style="display:flex;gap:10px"><a href="/dashboard" class="btn btn-ghost">Dashboard</a><a href="/vendors" class="btn btn-ghost">Vendors</a><a href="/products" class="btn btn-ghost">Products</a><a href="/chat" class="btn btn-gold">Vendor Chat</a></div></header>
<div class="main">
{% if msg %}<div class="msg-ok">{{ msg }}</div>{% endif %}
{% if err %}<div class="msg-err">{{ err }}</div>{% endif %}
<div class="card">
<div style="font-size:14px;font-weight:600;color:#0f2044;margin-bottom:14px;text-transform:uppercase;letter-spacing:.05em">Upload Purchase Register</div>
<form method="POST" action="/purchases/upload" enctype="multipart/form-data" style="display:flex;gap:12px;align-items:center;flex-wrap:wrap">
<input type="file" name="purchase_file" accept=".xlsx,.csv" required style="padding:9px 12px;border:1px solid var(--border);border-radius:4px;background:var(--cream)">
<button type="submit" class="btn btn-gold">Upload Purchases</button>
<a href="/purchases/export" class="btn btn-ghost">Export Purchases XLSX</a>
</form>
<div class="hint">Supported columns: supplier name, GSTIN, invoice no, date, taxable value, CGST, SGST, IGST, total, optional vendor name.</div>
</div>
<div class="stats">
<div class="stat"><div class="sl">Uploaded Rows</div><div class="sv">{{ total_rows }}</div></div>
<div class="stat"><div class="sl">Valid Rows</div><div class="sv">{{ ok_rows }}</div></div>
<div class="stat"><div class="sl">Issues Found</div><div class="sv">{{ issue_rows }}</div></div>
<div class="stat"><div class="sl">Total Purchase Value</div><div class="sv">Rs {{ "{:,.0f}".format(total_value) }}</div></div>
</div>
<table><thead><tr><th>Date</th><th>Supplier</th><th>GSTIN</th><th>Invoice</th><th>Vendor</th><th>Taxable</th><th>Total</th><th>Batch</th><th>Reconciliation</th></tr></thead><tbody>{% for r in rows %}<tr><td>{{ r.invoice_date or '-' }}</td><td><b>{{ r.supplier_name }}</b></td><td>{{ r.supplier_gstin or '-' }}</td><td>{{ r.invoice_no or '-' }}</td><td>{{ r.vendor_name or '-' }}</td><td>Rs {{ "{:,.2f}".format(r.taxable_value) }}</td><td>Rs {{ "{:,.2f}".format(r.invoice_value) }}</td><td>{{ r.upload_batch or '-' }}</td><td class="{{ 'ok' if r.recon_status == 'OK' else 'bad' }}">{{ r.recon_status }}</td></tr>{% endfor %}</tbody></table>
</div></body></html>"""

@app.route("/purchases")
@ca_required
def purchases_page(ca):
    purchase_rows=get_purchases_for_ca(ca[0])
    records=reconcile_purchases(purchase_rows)
    total_value=sum(r["invoice_value"] for r in records)
    ok_rows=sum(1 for r in records if r["recon_status"] == "OK")
    issue_rows=len(records)-ok_rows
    return render_template_string(PURCHASES_HTML,rows=records,total_rows=len(records),ok_rows=ok_rows,issue_rows=issue_rows,total_value=total_value,msg=request.args.get("msg",""),err=request.args.get("err",""))

@app.route("/pdf/<invoice_no>")
@ca_required
def get_pdf(invoice_no,ca):
    with db_connect() as c:
        row=c.execute("SELECT pdf_path FROM bills WHERE invoice_no=? AND ca_id=?",(invoice_no,ca[0])).fetchone()
    if row and row[0] and os.path.exists(row[0]):
        return send_file(row[0],as_attachment=True,download_name=f"{invoice_no}.pdf")
    return "Not found",404

@app.route("/export")
@ca_required
def export(ca):
    month=request.args.get("month",""); export_format=request.args.get("format","xlsx").lower(); bills=get_bills_for_ca(ca[0],month_filter=month)
    records=[bill_row_to_record(b) for b in bills]
    if export_format == "json":
        payload = sales_register_json(ca, bills, month=month)
        return app.response_class(json.dumps(payload, indent=2), mimetype="application/json", headers={"Content-Disposition":f"attachment; filename=bills_{month or 'all'}.json"})
    if export_format == "gstr1":
        payload = gstr1_like_json(ca, bills, month=month)
        return app.response_class(json.dumps(payload, indent=2), mimetype="application/json", headers={"Content-Disposition":f"attachment; filename=gstr1_{month or 'all'}.json"})
    if not EXCEL_OK: return "pip install openpyxl",500
    if export_format == "compugst":
        wb, export_meta = compugst_workbook(records)
        if not (export_meta["b2b"] or export_meta["b2cs"] or export_meta["hsn"]):
            return "No eligible bills found for CompuGST export.", 400
        buf=BytesIO(); wb.save(buf); buf.seek(0)
        return send_file(buf,as_attachment=True,download_name=f"compugst_gstr1_{month or 'all'}.xlsx",mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    wb=openpyxl.Workbook(); ws=wb.active; ws.title="Bills"
    headers=["Invoice No","Date","Vendor","Buyer Name","GSTIN","Place of Supply","Item","HSN","Qty","Unit","Rate","Discount","Taxable Value","CGST%","SGST%","IGST%","CGST","SGST","IGST","Total"]
    ws.append(headers); hf=PatternFill("solid",fgColor="0F2044")
    for cell in ws[1]: cell.font=Font(color="FFFFFF",bold=True,size=10); cell.fill=hf; cell.alignment=Alignment(horizontal="center")
    for r in records:
        ws.append([r["invoice_no"],r["date"],r["vendor_name"],r["buyer_name"],r["buyer_gstin"],r["place_of_supply"],r["item"],r["hsn_code"],r["qty"],r["unit"],r["rate"],r["discount"],r["taxable_value"],r["cgst_rate"],r["sgst_rate"],r["igst_rate"],r["cgst"],r["sgst"],r["igst"],r["invoice_value"]])
    lr=ws.max_row+1; ws.cell(lr,1,"TOTAL").font=Font(bold=True)
    totals_map={13:sum(r["taxable_value"] for r in records),17:sum(r["cgst"] for r in records),18:sum(r["sgst"] for r in records),19:sum(r["igst"] for r in records),20:sum(r["invoice_value"] for r in records)}
    for col,total in totals_map.items():
        c=ws.cell(lr,col,total); c.font=Font(bold=True)
    for i,w in enumerate([16,12,20,22,18,18,18,12,8,10,12,12,14,8,8,8,12,12,12,16],1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width=w
    buf=BytesIO(); wb.save(buf); buf.seek(0)
    return send_file(buf,as_attachment=True,download_name=f"bills_{month or 'all'}.xlsx",mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

@app.route("/api/add_vendor",methods=["POST"])
@ca_required
def api_add_vendor(ca):
    data=request.json or {}; name=data.get("name","").strip()
    gstin=data.get("gstin","").strip().upper() or "UNREGISTERED"
    phone=re.sub(r"\D","",data.get("phone",""))[-10:]
    address=data.get("address","Raipur (C.G.)").strip()
    email=data.get("email","").strip()
    state=data.get("state","").strip()
    state_code=re.sub(r"\D","",data.get("state_code",""))[:2]
    bank_name=data.get("bank_name","").strip()
    bank_account_no=data.get("bank_account_no","").strip()
    bank_ifsc=data.get("bank_ifsc","").strip().upper()
    terms_text=data.get("terms_text","").strip()
    if not name: return jsonify({"success":False,"error":"Firm name required."})
    if len(phone)<10: return jsonify({"success":False,"error":"Valid phone required."})
    sender=f"ca_added_{phone}"
    ca_phone_raw=re.sub(r"\D","",ca[4])[-10:] if ca[4] else "0000000000"
    try:
        save_vendor(sender=sender,name=name,gstin=gstin,phone=phone,ca_phone=f"whatsapp:+91{ca_phone_raw}",ca_id=ca[0],address=address,email=email,state=state,state_code=state_code,bank_name=bank_name,bank_account_no=bank_account_no,bank_ifsc=bank_ifsc,terms_text=terms_text)
        return jsonify({"success":True})
    except Exception as e: return jsonify({"success":False,"error":str(e)})

@app.route("/api/delete_vendor",methods=["POST"])
@ca_required
def api_delete_vendor(ca):
    data=request.json or {}; vid=data.get("id")
    if not vid: return jsonify({"success":False})
    try:
        vendor=get_vendor_by_id(vid)
        if not can_manage_vendor(ca, vendor):
            return jsonify({"success":False,"error":"Vendor not found."})
        with db_connect() as c: c.execute("DELETE FROM vendors WHERE id=?",(vid,))
        return jsonify({"success":True})
    except Exception as e: return jsonify({"success":False,"error":str(e)})

@app.route("/api/update_vendor",methods=["POST"])
@ca_required
def api_update_vendor(ca):
    data=request.json or {}
    try:
        vendor_id=int(data.get("id"))
    except Exception:
        return jsonify({"success":False,"error":"Valid vendor required."})
    vendor=get_vendor_by_id(vendor_id)
    if not can_manage_vendor(ca, vendor):
        return jsonify({"success":False,"error":"Vendor not found."})
    name=data.get("name","").strip()
    gstin=data.get("gstin","").strip().upper() or "UNREGISTERED"
    phone=re.sub(r"\D","",data.get("phone",""))[-10:]
    address=data.get("address","").strip()
    email=data.get("email","").strip()
    state=data.get("state","").strip()
    state_code=re.sub(r"\D","",data.get("state_code",""))[:2]
    bank_name=data.get("bank_name","").strip()
    bank_account_no=data.get("bank_account_no","").strip()
    bank_ifsc=data.get("bank_ifsc","").strip().upper()
    terms_text=data.get("terms_text","").strip()
    raw_ca_id=str(data.get("ca_id","")).strip()
    assigned_ca_id=None
    if raw_ca_id:
        try:
            assigned_ca_id=int(raw_ca_id)
        except ValueError:
            return jsonify({"success":False,"error":"Invalid CA selection."})
        if not get_ca_by_id(assigned_ca_id):
            return jsonify({"success":False,"error":"Selected CA not found."})
    if not name:
        return jsonify({"success":False,"error":"Firm name required."})
    if len(phone)<10:
        return jsonify({"success":False,"error":"Valid phone required."})
    try:
        update_vendor(vendor_id,name,gstin,phone,address=address,email=email,state=state,state_code=state_code,bank_name=bank_name,bank_account_no=bank_account_no,bank_ifsc=bank_ifsc,terms_text=terms_text)
        set_vendor_ca_link(vendor_id, assigned_ca_id)
        return jsonify({"success":True})
    except Exception as e:
        return jsonify({"success":False,"error":str(e)})

@app.route("/api/add_product",methods=["POST"])
@ca_required
def api_add_product(ca):
    data=request.json or {}
    try:
        vendor_id=int(data.get("vendor_id"))
    except Exception:
        return jsonify({"success":False,"error":"Valid vendor required."})
    name=data.get("name","").strip()
    aliases=data.get("aliases","").strip()
    unit=(data.get("unit","NOS") or "NOS").strip().upper()
    hsn_code=clean_hsn_code(data.get("hsn_code",""))
    hsn_description=data.get("hsn_description","").strip() or name
    try:
        gst_rate=round(float(data.get("gst_rate", 18) or 18), 2)
    except Exception:
        return jsonify({"success":False,"error":"Valid GST rate required."})
    if not name:
        return jsonify({"success":False,"error":"Product name required."})
    if not hsn_code:
        return jsonify({"success":False,"error":"HSN code must be 4 to 8 digits."})
    if gst_rate < 0:
        return jsonify({"success":False,"error":"GST rate cannot be negative."})
    vendor_ids={v[0] for v in get_manageable_vendors_for_ca(ca)}
    if vendor_id not in vendor_ids:
        return jsonify({"success":False,"error":"Vendor not found."})
    try:
        if not hsn_exists(hsn_code):
            half_rate=round(gst_rate / 2, 2)
            save_hsn_code(hsn_code, hsn_description, half_rate, half_rate)
        save_vendor_product(vendor_id,name,hsn_code,unit=unit,aliases=aliases)
        return jsonify({"success":True})
    except Exception as e:
        return jsonify({"success":False,"error":str(e)})

@app.route("/api/delete_product",methods=["POST"])
@ca_required
def api_delete_product(ca):
    data=request.json or {}
    pid=data.get("id")
    if not pid:
        return jsonify({"success":False})
    vendor_ids=[v[0] for v in get_manageable_vendors_for_ca(ca)]
    if not vendor_ids:
        return jsonify({"success":False,"error":"No vendors available."})
    placeholders=",".join("?" for _ in vendor_ids)
    try:
        with db_connect() as c:
            c.execute(f"""UPDATE vendor_products
                         SET is_active=0
                         WHERE id=? AND vendor_id IN ({placeholders})""",(pid,*vendor_ids))
        return jsonify({"success":True})
    except Exception as e:
        return jsonify({"success":False,"error":str(e)})

@app.route("/purchases/upload",methods=["POST"])
@ca_required
def upload_purchases(ca):
    if "purchase_file" not in request.files:
        return redirect("/purchases?err=Please+choose+a+file")
    file=request.files["purchase_file"]
    if not file or not file.filename:
        return redirect("/purchases?err=Please+choose+a+file")
    filename=file.filename.lower()
    if not (filename.endswith(".xlsx") or filename.endswith(".csv")):
        return redirect("/purchases?err=Only+.xlsx+or+.csv+files+are+supported")
    try:
        rows=parse_purchase_file(file)
        batch,count=save_purchase_records(ca[0],file.filename,rows)
        return redirect(f"/purchases?msg=Uploaded+{count}+purchase+rows+in+batch+{batch}")
    except Exception as e:
        return redirect(f"/purchases?err={str(e)}")

@app.route("/purchases/export")
@ca_required
def export_purchases(ca):
    if not EXCEL_OK: return "pip install openpyxl",500
    rows=reconcile_purchases(get_purchases_for_ca(ca[0]))
    wb=openpyxl.Workbook(); ws=wb.active; ws.title="Purchases"
    headers=["Date","Supplier","GSTIN","Invoice No","Vendor","Taxable Value","CGST","SGST","IGST","Total","Source File","Batch","Reconciliation"]
    ws.append(headers); hf=PatternFill("solid",fgColor="0F2044")
    for cell in ws[1]:
        cell.font=Font(color="FFFFFF",bold=True,size=10); cell.fill=hf; cell.alignment=Alignment(horizontal="center")
    for r in rows:
        ws.append([r["invoice_date"],r["supplier_name"],r["supplier_gstin"],r["invoice_no"],r["vendor_name"],r["taxable_value"],r["cgst"],r["sgst"],r["igst"],r["invoice_value"],r["source_file"],r["upload_batch"],r["recon_status"]])
    for i,w in enumerate([12,24,18,18,20,14,10,10,10,14,18,18,24],1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width=w
    buf=BytesIO(); wb.save(buf); buf.seek(0)
    return send_file(buf,as_attachment=True,download_name="purchases.xlsx",mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

HSN_HTML="""<!DOCTYPE html><html><head><meta charset="UTF-8"><title>BillZet HSN Master</title>
<link href="https://fonts.googleapis.com/css2?family=Playfair+Display:wght@700&family=DM+Sans:wght@300;400;500&display=swap" rel="stylesheet">
<style>:root{--navy:#0f2044;--gold:#c9a84c;--cream:#f8f5f0;--white:#fff;--muted:#6b7280;--border:#e5e0d8}*{margin:0;padding:0;box-sizing:border-box}body{font-family:'DM Sans',sans-serif;background:var(--cream);color:#1a1a2e}header{background:var(--navy);padding:16px 32px;display:flex;align-items:center;justify-content:space-between}.logo{font-family:'Playfair Display',serif;color:#fff;font-size:20px}.logo span{color:var(--gold)}.btn{padding:9px 20px;border-radius:4px;font-size:13px;font-weight:500;cursor:pointer;border:none;font-family:'DM Sans',sans-serif;text-decoration:none;display:inline-block}.btn-gold{background:var(--gold);color:var(--navy)}.btn-ghost{background:transparent;color:rgba(255,255,255,.7);border:1px solid rgba(255,255,255,.25)}.main{padding:28px 32px;max-width:1180px;margin:0 auto}.card{background:#fff;border:1px solid var(--border);border-radius:8px;padding:24px 28px;margin-bottom:24px}.grid{display:grid;grid-template-columns:1fr 2fr 120px 120px;gap:14px}.fgrp{display:flex;flex-direction:column;gap:5px}label{font-size:12px;color:var(--muted);font-weight:500;text-transform:uppercase;letter-spacing:.05em}input,textarea{padding:9px 12px;border:1px solid var(--border);border-radius:4px;font-size:14px;font-family:'DM Sans',sans-serif;background:var(--cream)}textarea{min-height:110px;resize:vertical}.actions{margin-top:18px;display:flex;gap:10px;align-items:center;flex-wrap:wrap}.ok{color:#16a34a;font-size:13px;display:none}.er{color:#dc2626;font-size:13px;display:none}.hint{font-size:12px;color:var(--muted);margin-top:8px}table{width:100%;border-collapse:collapse;background:#fff;border:1px solid var(--border);border-radius:8px;overflow:hidden}thead{background:var(--navy)}th{padding:11px 14px;text-align:left;font-size:11px;font-weight:600;letter-spacing:.06em;text-transform:uppercase;color:rgba(255,255,255,.8)}td{padding:11px 14px;font-size:13px;border-bottom:1px solid var(--border)}code{font-family:Consolas,monospace;color:var(--navy)}</style></head>
<body><header><div class="logo">Bill<span>Zet</span></div><div style="display:flex;gap:10px"><a href="/dashboard" class="btn btn-ghost">Dashboard</a><a href="/vendors" class="btn btn-ghost">Vendors</a><a href="/products" class="btn btn-ghost">Products</a><a href="/chat" class="btn btn-gold">Vendor Chat</a></div></header>
<div class="main">
<div class="card"><div style="font-size:14px;font-weight:600;color:#0f2044;margin-bottom:16px;text-transform:uppercase;letter-spacing:.05em">Add / Update HSN Code</div>
<div class="grid">
<div class="fgrp"><label>HSN Code *</label><input id="hc" placeholder="e.g. 39279090"></div>
<div class="fgrp"><label>Description *</label><input id="hd" placeholder="e.g. Plastic articles"></div>
<div class="fgrp"><label>CGST %</label><input id="hcg" type="number" step="0.01" min="0" value="9"></div>
<div class="fgrp"><label>SGST %</label><input id="hsg" type="number" step="0.01" min="0" value="9"></div>
</div>
<div class="actions"><button class="btn btn-gold" onclick="saveHsn()">Save HSN</button><span class="ok" id="ok">Saved!</span><span class="er" id="er"></span></div>
</div>
<div class="card"><div style="font-size:14px;font-weight:600;color:#0f2044;margin-bottom:12px;text-transform:uppercase;letter-spacing:.05em">Bulk Import</div>
<textarea id="bulk" placeholder="One HSN per line:&#10;39279090, Plastic articles, 9, 9&#10;998399, Other professional services, 9, 9"></textarea>
<div class="actions"><button class="btn btn-gold" onclick="importHsn()">Import HSN Codes</button><span class="ok" id="bok">Imported!</span><span class="er" id="ber"></span></div>
<div class="hint">Format: HSN, Description, CGST %, SGST %. Existing HSN rows will be updated.</div>
</div>
<table><thead><tr><th>HSN</th><th>Description</th><th>CGST %</th><th>SGST %</th><th>Total GST %</th></tr></thead><tbody>{% for r in rows %}<tr><td><code>{{ r[0] }}</code></td><td>{{ r[1] }}</td><td>{{ r[2] }}</td><td>{{ r[3] }}</td><td><b>{{ r[2] + r[3] }}</b></td></tr>{% endfor %}</tbody></table>
</div>
<script>
async function saveHsn(){
  const payload={hsn_code:document.getElementById('hc').value.trim(),description:document.getElementById('hd').value.trim(),cgst_rate:document.getElementById('hcg').value,sgst_rate:document.getElementById('hsg').value};
  const ok=document.getElementById('ok'),er=document.getElementById('er');ok.style.display='none';er.style.display='none';
  const r=await fetch('/api/hsn/add',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(payload)});
  const d=await r.json(); if(d.success){ok.style.display='inline';setTimeout(()=>location.reload(),700);}else{er.textContent=d.error||'Error.';er.style.display='inline';}
}
async function importHsn(){
  const ok=document.getElementById('bok'),er=document.getElementById('ber');ok.style.display='none';er.style.display='none';
  const r=await fetch('/api/hsn/import',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({text:document.getElementById('bulk').value})});
  const d=await r.json(); if(d.success){ok.textContent='Imported '+d.count+' HSN code(s).';ok.style.display='inline';setTimeout(()=>location.reload(),900);}else{er.textContent=d.error||'Error.';er.style.display='inline';}
}
</script></body></html>"""

@app.route("/hsn")
@ca_required
def hsn_page(ca):
    return render_template_string(HSN_HTML, rows=get_all_hsn())

@app.route("/api/hsn/add", methods=["POST"])
@ca_required
def api_hsn_add(ca):
    data = request.json or {}
    try:
        code = save_hsn_code(
            data.get("hsn_code", ""),
            data.get("description", ""),
            data.get("cgst_rate", 9),
            data.get("sgst_rate", 9),
        )
        return jsonify({"success": True, "hsn_code": code})
    except Exception as e:
        return jsonify({"success": False, "error": str(e)})

@app.route("/api/hsn/import", methods=["POST"])
@ca_required
def api_hsn_import(ca):
    text = (request.json or {}).get("text", "")
    count = 0
    errors = []
    for line_no, raw_line in enumerate(text.splitlines(), 1):
        line = raw_line.strip()
        if not line:
            continue
        parts = [p.strip() for p in line.split(",")]
        if len(parts) < 2:
            errors.append(f"Line {line_no}: use HSN, Description, CGST, SGST")
            continue
        try:
            cgst = parts[2] if len(parts) > 2 and parts[2] else 9
            sgst = parts[3] if len(parts) > 3 and parts[3] else 9
            save_hsn_code(parts[0], parts[1], cgst, sgst)
            count += 1
        except Exception as e:
            errors.append(f"Line {line_no}: {e}")
    if errors:
        return jsonify({"success": False, "error": "; ".join(errors[:3])})
    return jsonify({"success": True, "count": count})
CHAT_HTML="""<!DOCTYPE html><html lang="en"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1,maximum-scale=1"><title>BillZet</title>
<link href="https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500&display=swap" rel="stylesheet">
<style>*{margin:0;padding:0;box-sizing:border-box}body{font-family:'DM Sans',sans-serif;background:#e5ddd5;height:100vh;display:flex;flex-direction:column}.wa-header{background:#075e54;padding:12px 16px;display:flex;align-items:center;gap:12px;color:white;flex-shrink:0}.wa-avatar{width:40px;height:40px;border-radius:50%;background:#25d366;display:flex;align-items:center;justify-content:center;font-size:18px;font-weight:700}.wa-name{font-size:16px;font-weight:500}.wa-sub{font-size:12px;color:rgba(255,255,255,.7)}.chat-area{flex:1;overflow-y:auto;padding:12px 16px;display:flex;flex-direction:column;gap:8px}.msg{max-width:78%;padding:8px 12px;border-radius:8px;font-size:14px;line-height:1.6;word-break:break-word;white-space:pre-wrap}.msg-user{background:#dcf8c6;align-self:flex-end;border-bottom-right-radius:2px}.msg-bot{background:#fff;align-self:flex-start;border-bottom-left-radius:2px}.msg-time{font-size:10px;color:rgba(0,0,0,.4);text-align:right;margin-top:4px}.msg-bot .msg-time{text-align:left}.typing{background:#fff;border-radius:8px;padding:10px 14px;align-self:flex-start;display:none}.typing span{display:inline-block;width:8px;height:8px;background:#aaa;border-radius:50%;animation:bonce .8s infinite;margin:0 2px}.typing span:nth-child(2){animation-delay:.15s}.typing span:nth-child(3){animation-delay:.3s}@keyframes bonce{0%,60%,100%{transform:translateY(0)}30%{transform:translateY(-6px)}}.input-area{background:#f0f0f0;padding:8px 12px;display:flex;gap:8px;align-items:center;flex-shrink:0}.msg-input{flex:1;background:#fff;border:none;border-radius:24px;padding:10px 16px;font-size:15px;font-family:'DM Sans',sans-serif;outline:none;resize:none;max-height:100px;overflow-y:auto}.send-btn{width:44px;height:44px;border-radius:50%;background:#075e54;border:none;cursor:pointer;display:flex;align-items:center;justify-content:center;flex-shrink:0}.send-btn svg{fill:white;width:22px;height:22px}.bill-card{background:#f0fff4;border:1px solid #c3e6cb;border-radius:6px;padding:10px 12px;margin-top:4px;font-size:13px}.bill-title{font-weight:600;color:#075e54;margin-bottom:6px;font-size:14px}.bill-row{display:flex;justify-content:space-between;margin:3px 0;color:#333}.bill-total{border-top:1px solid #c3e6cb;margin-top:6px;padding-top:6px;font-weight:700;display:flex;justify-content:space-between}.pdf-btn{display:block;margin-top:10px;background:#075e54;color:#fff;padding:9px 16px;border-radius:6px;font-size:13px;font-weight:600;text-align:center;text-decoration:none}</style></head>
<body>
<div class="wa-header"><div class="wa-avatar">B</div><div><div class="wa-name">BillZet</div><div class="wa-sub">Create bills and forward to CA</div></div></div>
<div class="chat-area" id="chatArea"></div>
<div class="typing" id="typing"><span></span><span></span><span></span></div>
<div class="input-area">
<textarea class="msg-input" id="msgInput" placeholder="Type a message..." rows="1" onkeydown="handleKey(event)" oninput="autoResize(this)"></textarea>
<button class="send-btn" onclick="sendMsg()"><svg viewBox="0 0 24 24"><path d="M2.01 21L23 12 2.01 3 2 10l15 2-15 2z"/></svg></button>
</div>
<script>
const chatArea=document.getElementById('chatArea'),typing=document.getElementById('typing'),input=document.getElementById('msgInput');
let sessionId='vendor_'+Math.random().toString(36).substr(2,9);
window.onload=()=>autoSend('__start__');
function autoResize(el){el.style.height='auto';el.style.height=Math.min(el.scrollHeight,100)+'px'}
function handleKey(e){if(e.key==='Enter'&&!e.shiftKey){e.preventDefault();sendMsg()}}
function now(){return new Date().toLocaleTimeString('en-IN',{hour:'2-digit',minute:'2-digit'})}
function addMsg(text,isUser){
  const div=document.createElement('div');div.className='msg '+(isUser?'msg-user':'msg-bot');
  if(!isUser&&text.includes('Bill ready')){
    const lines=text.split('\\n').filter(l=>l.trim());let pdfUrl='';
    let html='<div class="bill-card"><div class="bill-title">Bill Ready</div>';
    lines.forEach(line=>{
      if(line.includes('Bill ready'))return;
      if(line.includes('Bill forwarded to CA'))return;
      if(line.includes('PDF Download'))return;
      if(line.startsWith('http')){pdfUrl=line.trim();return;}
      const parts=line.split(':');
      if(parts.length>=2){const key=parts[0].trim(),val=parts.slice(1).join(':').trim();
        if(!key||!val)return;
        if(line.includes('Total')){html+=`<div class="bill-total"><span>${key}</span><span>${val}</span></div>`}
        else{html+=`<div class="bill-row"><span>${key}</span><span>${val}</span></div>`}
      }
    });
    html+='<div style="margin-top:8px;font-size:12px;color:#075e54">Forwarded to CA</div>';
    if(pdfUrl)html+=`<a href="${pdfUrl}" target="_blank" class="pdf-btn">Bill PDF Download - Send to client</a>`;
    html+='</div>';div.innerHTML=html;
  }else{div.innerText=text;}
  div.innerHTML+=`<div class="msg-time">${now()}</div>`;
  chatArea.appendChild(div);chatArea.scrollTop=chatArea.scrollHeight;
}
async function autoSend(msg){
  chatArea.appendChild(typing);typing.style.display='block';
  try{const r=await fetch('/test',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({message:msg,sender:sessionId})});const d=await r.json();typing.style.display='none';addMsg(d.reply||'Error',false);}
  catch(e){typing.style.display='none';addMsg('Could not connect to server.',false)}
}
async function sendMsg(){
  const text=input.value.trim();if(!text)return;
  input.value='';input.style.height='auto';addMsg(text,true);
  chatArea.appendChild(typing);typing.style.display='block';chatArea.scrollTop=chatArea.scrollHeight;
  try{const r=await fetch('/test',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({message:text,sender:sessionId})});const d=await r.json();typing.style.display='none';addMsg(d.reply||'Something went wrong.',false);}
  catch(e){typing.style.display='none';addMsg('Could not connect to server.',false)}
}
</script></body></html>"""

@app.route("/chat")
def chat_ui(): return render_template("chat.html", states=STATE_CODES)

import sys
from meta_invoice_flow import register as register_meta_invoice_flow
register_meta_invoice_flow(app, sys.modules[__name__])

if __name__=="__main__":
    print("\n"+"="*55)
    print("  BILLZET v3 - Login + Admin + Multi-CA")
    print("="*55)
    print("  Admin     : http://127.0.0.1:5000/admin")
    print("  CA Login  : http://127.0.0.1:5000/login")
    print("  Vendor    : http://127.0.0.1:5000/chat")
    print(f"  Public URL: {public_app_base_url()}")
    print()
    print("  FIRST TIME:")
    print("  1. Open admin: http://127.0.0.1:5000/admin")
    print("  2. Login with your admin password")
    print("     (set BILLZET_ADMIN_PASSWORD before pilot go-live)")
    print("  3. Create CA account (e.g. username: tin  password: tin123)")
    print("  4. CA opens /login and signs in")
    print("="*55+"\n")
    app.run(debug=False, threaded=True, host="0.0.0.0", port=int(os.environ.get("PORT", 5000)))

