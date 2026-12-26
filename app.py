from contextlib import asynccontextmanager, contextmanager
import gc
import hashlib
import hmac
import io
import os
import re
import time
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP
from typing import List, Optional

import pdfplumber
import psycopg2
from psycopg2.extras import RealDictCursor, execute_values
from psycopg2.pool import ThreadedConnectionPool
from fastapi import Depends, FastAPI, File, Form, Header, HTTPException, UploadFile
from fastapi.responses import HTMLResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles
from itsdangerous import BadSignature, URLSafeTimedSerializer
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

APP_SECRET = os.environ.get("APP_SECRET", "change-this-secret-key-in-production")
DATABASE_URL = os.environ.get("DATABASE_URL", "")
if DATABASE_URL.startswith("postgres://"):
    DATABASE_URL = DATABASE_URL.replace("postgres://", "postgresql://", 1)

if not DATABASE_URL:
    raise RuntimeError("DATABASE_URL environment variable is not set! Add Neon PostgreSQL URL in Render Environment.")

DEFAULT_OFFICE_ID = "MBC_CC_BLOCK"
DEFAULT_OFFICE_NAME = "MBC CC Block"

serializer = URLSafeTimedSerializer(APP_SECRET)

FY_MONTHS = [
    "April", "May", "June", "July", "August", "September",
    "October", "November", "December", "January", "February", "March"
]
MONTH_ORDER = {m: i + 1 for i, m in enumerate(FY_MONTHS)}
MONTH_ABBR = {
    "jan": "January", "january": "January",
    "feb": "February", "february": "February",
    "mar": "March", "march": "March",
    "apr": "April", "april": "April",
    "may": "May",
    "jun": "June", "june": "June",
    "jul": "July", "july": "July",
    "aug": "August", "august": "August",
    "sep": "September", "sept": "September", "september": "September",
    "oct": "October", "october": "October",
    "nov": "November", "november": "November",
    "dec": "December", "december": "December",
}

VALID_PAYMENT_MODES = {
    "neft": "NEFT/RTGS",
    "rtgs": "NEFT/RTGS",
    "neft/rtgs": "NEFT/RTGS",
    "cheque": "Cheque",
    "dd": "DD",
    "upi": "Online/UPI",
    "online": "Online/UPI",
    "online/upi": "Online/UPI",
    "cash": "Cash",
    "adjustment": "Adjustment",
}

GL_TO_DB = {
    "1201015700": "rev_24_sp_doc",
    "1201016000": "rev_24_sp_parcel",
    "1201018200": "rev_24_spp_parspl",
    "1201015800": "rev_48_sp_doc",
    "1201002300": "rev_business_parcel",
    "1201002800": "rev_fgn_air_parcel",
    "1201017500": "rev_fgn_sp_doc",
    "1201017600": "rev_fgn_sp_merch",
    "1201003600": "rev_parcel",
    "1201000600": "rev_sp_inland_doc",
    "1201003400": "rev_sp_inland_parcel",
    "8661000100": "cgst",
    "8661000200": "sgst",
    "8661000400": "igst",
    "1201015200": "disc_business_parcel",
    "1201016200": "disc_sp_inland_doc",
    "1201016300": "disc_sp_inland_parcel",
}

PDF_PRODUCT_TO_DB = {
    "24_SPEEDPOST_DOC": "rev_24_sp_doc",
    "24_SPEEDPOST_PARCEL": "rev_24_sp_parcel",
    "24_SPP_PARSPL": "rev_24_spp_parspl",
    "48_SPEEDPOST_DOC": "rev_48_sp_doc",
    "BUSINESS_PARCEL": "rev_business_parcel",
    "FGN_AIR_PARCEL": "rev_fgn_air_parcel",
    "FGN_SP_DOCUMENT": "rev_fgn_sp_doc",
    "FGN_SP_DOC": "rev_fgn_sp_doc",
    "FGN_SP_MERCHANDISE": "rev_fgn_sp_merch",
    "FGN_SP_MERCH": "rev_fgn_sp_merch",
    "PARCEL": "rev_parcel",
    "SP_INLAND_DOC": "rev_sp_inland_doc",
    "SP_INLAND_PARCEL": "rev_sp_inland_parcel",
}

MAIL_TYPE_LABELS = {
    "rev_24_sp_doc": "24 SPEEDPOST DOC",
    "rev_24_sp_parcel": "24 SPEEDPOST PARCEL",
    "rev_24_spp_parspl": "24 SPP PARSPL",
    "rev_48_sp_doc": "48 SPEEDPOST DOC",
    "rev_business_parcel": "BUSINESS PARCEL",
    "rev_fgn_air_parcel": "FGN AIR PARCEL",
    "rev_fgn_sp_doc": "FGN SP DOCUMENT",
    "rev_fgn_sp_merch": "FGN SP MERCHANDISE",
    "rev_parcel": "PARCEL",
    "rev_sp_inland_doc": "SP INLAND DOC",
    "rev_sp_inland_parcel": "SP INLAND PARCEL",
}

CUSTOM_COLUMNS = [
    ("month_name", "Month"),
    ("customer_name", "Customer Name"),
    ("category", "Category"),
    ("customer_id", "Customer ID"),
    ("contract_id", "Contract ID"),
    ("account_type", "Type"),
    ("invoice_number", "Invoice Number"),
    ("invoice_count", "Invoices"),
    ("articles", "Articles"),
    ("total_amount", "Amount (Rs.)"),
    ("base_tariff", "Base Tariff (Rs.)"),
    ("rev_24_sp_doc", "24 SPEEDPOST DOC"),
    ("rev_24_sp_parcel", "24 SPEEDPOST PARCEL"),
    ("rev_24_spp_parspl", "24 SPP PARSPL"),
    ("rev_48_sp_doc", "48 SPEEDPOST DOC"),
    ("rev_business_parcel", "BUSINESS PARCEL"),
    ("rev_fgn_air_parcel", "FGN AIR PARCEL"),
    ("rev_fgn_sp_doc", "FGN SP DOCUMENT"),
    ("rev_fgn_sp_merch", "FGN SP MERCHANDISE"),
    ("rev_parcel", "PARCEL"),
    ("rev_sp_inland_doc", "SP INLAND DOC"),
    ("rev_sp_inland_parcel", "SP INLAND PARCEL"),
    ("cgst", "CGST"),
    ("sgst", "SGST"),
    ("igst", "IGST"),
    ("total_gst", "Total GST"),
    ("disc_business_parcel", "DISC BUSINESS PARCEL"),
    ("disc_sp_inland_doc", "DISC SP INLAND DOC"),
    ("disc_sp_inland_parcel", "DISC SP INLAND PARCEL"),
    ("total_discount", "Total Discount"),
]
CUSTOM_COL_LABELS = dict(CUSTOM_COLUMNS)
NUMERIC_CUSTOM_COLS = {
    "invoice_count", "articles", "total_amount", "base_tariff",
    "rev_24_sp_doc", "rev_24_sp_parcel", "rev_24_spp_parspl", "rev_48_sp_doc",
    "rev_business_parcel", "rev_fgn_air_parcel", "rev_fgn_sp_doc", "rev_fgn_sp_merch",
    "rev_parcel", "rev_sp_inland_doc", "rev_sp_inland_parcel",
    "cgst", "sgst", "igst", "total_gst",
    "disc_business_parcel", "disc_sp_inland_doc", "disc_sp_inland_parcel", "total_discount",
}

_db_pool: Optional[ThreadedConnectionPool] = None
_active_user_cache: dict = {}  # username -> (expires_at, is_valid)


def get_pool() -> ThreadedConnectionPool:
    global _db_pool
    if _db_pool is None:
        _db_pool = ThreadedConnectionPool(
            minconn=1,
            maxconn=10,
            dsn=DATABASE_URL,
            cursor_factory=RealDictCursor,
            connect_timeout=10,
            keepalives=1,
            keepalives_idle=30,
            keepalives_interval=10,
            keepalives_count=5,
        )
    return _db_pool


@contextmanager
def get_db_conn():
    pool = get_pool()
    conn = None
    for attempt in range(2):
        c = pool.getconn()
        try:
            if c.closed:
                pool.putconn(c, close=True)
                continue
            with c.cursor() as cur:
                cur.execute("SELECT 1")
            c.rollback()
            conn = c
            break
        except (psycopg2.OperationalError, psycopg2.InterfaceError):
            try:
                pool.putconn(c, close=True)
            except Exception:
                pass
            if attempt == 1:
                raise
    if conn is None:
        conn = pool.getconn()

    try:
        yield conn
    except Exception:
        try:
            if not conn.closed:
                conn.rollback()
        except Exception:
            pass
        raise
    finally:
        try:
            if conn.closed:
                pool.putconn(conn, close=True)
            else:
                conn.rollback()
                pool.putconn(conn)
        except Exception:
            pass


def hash_password(password: str) -> str:
    return hashlib.sha256(f"{APP_SECRET}:{password}".encode()).hexdigest()


def init_db():
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with get_db_conn() as conn:
        with conn.cursor() as cur:
            cur.execute("""
            CREATE TABLE IF NOT EXISTS offices (
                office_id TEXT PRIMARY KEY,
                office_name TEXT NOT NULL,
                is_active INTEGER NOT NULL DEFAULT 1,
                created_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS users (
                id SERIAL PRIMARY KEY,
                username TEXT UNIQUE NOT NULL,
                password_hash TEXT NOT NULL,
                role TEXT NOT NULL CHECK(role IN ('superadmin', 'supervisor', 'operator')),
                full_name TEXT NOT NULL,
                office_id TEXT NOT NULL DEFAULT 'MBC_CC_BLOCK',
                is_active INTEGER NOT NULL DEFAULT 1
            );

            ALTER TABLE users ADD COLUMN IF NOT EXISTS office_id TEXT NOT NULL DEFAULT 'MBC_CC_BLOCK';
            ALTER TABLE users ADD COLUMN IF NOT EXISTS is_active INTEGER NOT NULL DEFAULT 1;

            DO $$
            DECLARE r RECORD;
            BEGIN
                FOR r IN (
                    SELECT conname FROM pg_constraint
                    WHERE conrelid = 'users'::regclass AND contype = 'c'
                      AND pg_get_constraintdef(oid) LIKE '%role%'
                ) LOOP
                    EXECUTE 'ALTER TABLE users DROP CONSTRAINT IF EXISTS ' || quote_ident(r.conname);
                END LOOP;
            END $$;
            ALTER TABLE users ADD CONSTRAINT users_role_check CHECK (role IN ('superadmin', 'supervisor', 'operator'));

            CREATE TABLE IF NOT EXISTS customers (
                office_id TEXT NOT NULL DEFAULT 'MBC_CC_BLOCK',
                contract_id TEXT NOT NULL,
                customer_id TEXT NOT NULL,
                customer_name TEXT NOT NULL,
                category TEXT,
                account_type TEXT,
                first_seen_fy TEXT,
                first_seen_month TEXT,
                created_at TEXT NOT NULL,
                PRIMARY KEY (office_id, contract_id)
            );

            ALTER TABLE customers ADD COLUMN IF NOT EXISTS office_id TEXT NOT NULL DEFAULT 'MBC_CC_BLOCK';

            DO $$
            DECLARE pk_name TEXT;
            BEGIN
                SELECT conname INTO pk_name
                FROM pg_constraint
                WHERE conrelid = 'customers'::regclass AND contype = 'p'
                  AND array_length(conkey, 1) = 1;
                IF pk_name IS NOT NULL THEN
                    EXECUTE 'ALTER TABLE customers DROP CONSTRAINT ' || quote_ident(pk_name);
                    ALTER TABLE customers ADD PRIMARY KEY (office_id, contract_id);
                END IF;
            END $$;

            CREATE TABLE IF NOT EXISTS upload_batches (
                id SERIAL PRIMARY KEY,
                office_id TEXT NOT NULL DEFAULT 'MBC_CC_BLOCK',
                financial_year TEXT NOT NULL,
                month_name TEXT NOT NULL,
                month_order INTEGER NOT NULL,
                filename TEXT NOT NULL,
                source_type TEXT NOT NULL DEFAULT 'EXCEL',
                row_count INTEGER NOT NULL DEFAULT 0,
                total_articles INTEGER NOT NULL DEFAULT 0,
                total_amount DOUBLE PRECISION NOT NULL DEFAULT 0,
                uploaded_by TEXT NOT NULL,
                uploaded_at TEXT NOT NULL,
                status TEXT NOT NULL DEFAULT 'ACTIVE' CHECK(status IN ('ACTIVE', 'DELETED')),
                deleted_by TEXT,
                deleted_at TEXT,
                delete_reason TEXT
            );

            ALTER TABLE upload_batches ADD COLUMN IF NOT EXISTS office_id TEXT NOT NULL DEFAULT 'MBC_CC_BLOCK';
            ALTER TABLE upload_batches ADD COLUMN IF NOT EXISTS source_type TEXT NOT NULL DEFAULT 'EXCEL';
            UPDATE upload_batches SET source_type = 'PDF' WHERE filename LIKE 'PDF_BILLS_%' AND source_type = 'EXCEL';
            CREATE INDEX IF NOT EXISTS idx_batches_office ON upload_batches(office_id);

            CREATE TABLE IF NOT EXISTS monthly_records (
                id SERIAL PRIMARY KEY,
                office_id TEXT NOT NULL DEFAULT 'MBC_CC_BLOCK',
                batch_id INTEGER NOT NULL REFERENCES upload_batches(id),
                financial_year TEXT NOT NULL,
                month_name TEXT NOT NULL,
                month_order INTEGER NOT NULL,
                customer_name TEXT NOT NULL,
                category TEXT,
                customer_id TEXT NOT NULL,
                contract_id TEXT NOT NULL,
                account_type TEXT,
                invoice_number TEXT,
                articles INTEGER NOT NULL DEFAULT 0,
                amount DOUBLE PRECISION NOT NULL DEFAULT 0,
                base_tariff DOUBLE PRECISION NOT NULL DEFAULT 0,
                cgst DOUBLE PRECISION NOT NULL DEFAULT 0,
                sgst DOUBLE PRECISION NOT NULL DEFAULT 0,
                igst DOUBLE PRECISION NOT NULL DEFAULT 0,
                disc_business_parcel DOUBLE PRECISION NOT NULL DEFAULT 0,
                disc_sp_inland_doc DOUBLE PRECISION NOT NULL DEFAULT 0,
                disc_sp_inland_parcel DOUBLE PRECISION NOT NULL DEFAULT 0,
                rev_24_sp_doc DOUBLE PRECISION NOT NULL DEFAULT 0,
                rev_24_sp_parcel DOUBLE PRECISION NOT NULL DEFAULT 0,
                rev_24_spp_parspl DOUBLE PRECISION NOT NULL DEFAULT 0,
                rev_48_sp_doc DOUBLE PRECISION NOT NULL DEFAULT 0,
                rev_business_parcel DOUBLE PRECISION NOT NULL DEFAULT 0,
                rev_fgn_air_parcel DOUBLE PRECISION NOT NULL DEFAULT 0,
                rev_fgn_sp_doc DOUBLE PRECISION NOT NULL DEFAULT 0,
                rev_fgn_sp_merch DOUBLE PRECISION NOT NULL DEFAULT 0,
                rev_parcel DOUBLE PRECISION NOT NULL DEFAULT 0,
                rev_sp_inland_doc DOUBLE PRECISION NOT NULL DEFAULT 0,
                rev_sp_inland_parcel DOUBLE PRECISION NOT NULL DEFAULT 0,
                is_deleted INTEGER NOT NULL DEFAULT 0,
                deleted_by TEXT,
                deleted_at TEXT,
                delete_reason TEXT
            );

            ALTER TABLE monthly_records ADD COLUMN IF NOT EXISTS office_id TEXT NOT NULL DEFAULT 'MBC_CC_BLOCK';
            ALTER TABLE monthly_records ADD COLUMN IF NOT EXISTS is_deleted INTEGER NOT NULL DEFAULT 0;
            ALTER TABLE monthly_records ADD COLUMN IF NOT EXISTS deleted_by TEXT;
            ALTER TABLE monthly_records ADD COLUMN IF NOT EXISTS deleted_at TEXT;
            ALTER TABLE monthly_records ADD COLUMN IF NOT EXISTS delete_reason TEXT;

            CREATE INDEX IF NOT EXISTS idx_records_office_fy ON monthly_records(office_id, financial_year, month_order);
            CREATE INDEX IF NOT EXISTS idx_records_contract ON monthly_records(office_id, contract_id);
            CREATE INDEX IF NOT EXISTS idx_records_customer ON monthly_records(office_id, customer_id);

            CREATE TABLE IF NOT EXISTS bnpl_payments (
                id SERIAL PRIMARY KEY,
                office_id TEXT NOT NULL DEFAULT 'MBC_CC_BLOCK',
                financial_year TEXT NOT NULL,
                customer_id TEXT NOT NULL,
                contract_id TEXT NOT NULL,
                customer_name TEXT NOT NULL,
                record_id INTEGER,
                invoice_number TEXT,
                payment_date TEXT NOT NULL,
                amount DOUBLE PRECISION NOT NULL,
                payment_mode TEXT NOT NULL,
                reference_no TEXT,
                remarks TEXT,
                entered_by TEXT NOT NULL,
                created_at TEXT NOT NULL,
                is_deleted INTEGER NOT NULL DEFAULT 0,
                deleted_by TEXT,
                deleted_at TEXT,
                delete_reason TEXT
            );

            ALTER TABLE bnpl_payments ADD COLUMN IF NOT EXISTS office_id TEXT NOT NULL DEFAULT 'MBC_CC_BLOCK';
            ALTER TABLE bnpl_payments ADD COLUMN IF NOT EXISTS record_id INTEGER;
            CREATE INDEX IF NOT EXISTS idx_payments_office_fy ON bnpl_payments(office_id, financial_year);
            CREATE INDEX IF NOT EXISTS idx_payments_record_id ON bnpl_payments(office_id, record_id);

            DROP INDEX IF EXISTS idx_unique_bnpl_record_payment;

            CREATE TABLE IF NOT EXISTS audit_logs (
                id SERIAL PRIMARY KEY,
                office_id TEXT NOT NULL DEFAULT 'MBC_CC_BLOCK',
                action TEXT NOT NULL,
                username TEXT NOT NULL,
                role TEXT NOT NULL,
                details TEXT NOT NULL,
                created_at TEXT NOT NULL
            );

            ALTER TABLE audit_logs ADD COLUMN IF NOT EXISTS office_id TEXT NOT NULL DEFAULT 'MBC_CC_BLOCK';
            CREATE INDEX IF NOT EXISTS idx_audit_office ON audit_logs(office_id);
            """)

            cur.execute("SELECT COUNT(*) AS cnt FROM offices")
            if cur.fetchone()["cnt"] == 0:
                cur.execute(
                    "INSERT INTO offices (office_id, office_name, is_active, created_at) VALUES (%s, %s, 1, %s)",
                    (DEFAULT_OFFICE_ID, DEFAULT_OFFICE_NAME, now_str),
                )

            cur.execute("SELECT COUNT(*) AS cnt FROM users WHERE role <> 'superadmin'")
            if cur.fetchone()["cnt"] == 0:
                cur.execute(
                    "INSERT INTO users (username, password_hash, role, full_name, office_id, is_active) VALUES (%s, %s, %s, %s, %s, 1)",
                    ("supervisor", hash_password("admin123"), "supervisor", "Supervisory Officer", DEFAULT_OFFICE_ID),
                )
                cur.execute(
                    "INSERT INTO users (username, password_hash, role, full_name, office_id, is_active) VALUES (%s, %s, %s, %s, %s, 1)",
                    ("operator", hash_password("user123"), "operator", "Data Entry Operator", DEFAULT_OFFICE_ID),
                )

            cur.execute("SELECT COUNT(*) AS cnt FROM users WHERE role = 'superadmin'")
            if cur.fetchone()["cnt"] == 0:
                sa_user = os.environ.get("SUPERADMIN_USER", "superadmin")
                sa_pass = os.environ.get("SUPERADMIN_PASS", "superadmin123")
                cur.execute(
                    "INSERT INTO users (username, password_hash, role, full_name, office_id, is_active) VALUES (%s, %s, 'superadmin', 'Portal Super Admin', 'SYSTEM', 1)",
                    (sa_user, hash_password(sa_pass)),
                )

        conn.commit()


@asynccontextmanager
async def lifespan(app: FastAPI):
    init_db()
    yield
    global _db_pool
    if _db_pool is not None:
        _db_pool.closeall()
        _db_pool = None


app = FastAPI(title="BPC Billing, BNPL Dues & Analytics Portal", lifespan=lifespan)


@app.get("/health")
def health_check(db: int = 0):
    if db == 1:
        with get_db_conn() as conn:
            with conn.cursor() as cur:
                cur.execute("SELECT 1")
        return {"status": "ok", "db": "connected"}
    return {"status": "ok"}


def log_audit(conn, action: str, user: dict, details: str, office_id: Optional[str] = None):
    oid = office_id or user.get("office_id", DEFAULT_OFFICE_ID)
    with conn.cursor() as cur:
        cur.execute(
            "INSERT INTO audit_logs (office_id, action, username, role, details, created_at) VALUES (%s, %s, %s, %s, %s, %s)",
            (oid, action, user["username"], user["role"], details, datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        )


def verify_supervisor_password(conn, username: str, office_id: str, password: str):
    if not password:
        raise HTTPException(status_code=403, detail="Password confirmation is required")
    with conn.cursor() as cur:
        cur.execute(
            "SELECT password_hash, role, office_id FROM users WHERE username = %s AND is_active = 1",
            (username,),
        )
        row = cur.fetchone()
    if (
        not row
        or row["role"] != "supervisor"
        or row["office_id"] != office_id
        or not hmac.compare_digest(row["password_hash"], hash_password(password))
    ):
        raise HTTPException(status_code=403, detail="Invalid password. Deletion denied.")


def get_current_user(authorization: Optional[str] = Header(None)):
    if not authorization or not authorization.startswith("Bearer "):
        raise HTTPException(status_code=401, detail="Authentication required")
    token = authorization.split(" ", 1)[1]
    try:
        data = serializer.loads(token, max_age=60 * 60 * 12)
    except BadSignature:
        raise HTTPException(status_code=401, detail="Invalid or expired session")

    uname = data.get("username", "")
    oid = data.get("office_id", "")
    now_ts = time.time()
    cached = _active_user_cache.get((uname, oid))
    if cached and cached[0] > now_ts:
        if not cached[1]:
            raise HTTPException(status_code=401, detail="Account or office is deactivated")
        return data

    with get_db_conn() as conn:
        with conn.cursor() as cur:
            cur.execute(
                """SELECT u.is_active AS u_active, u.office_id, o.is_active AS o_active
                   FROM users u
                   LEFT JOIN offices o ON u.office_id = o.office_id
                   WHERE u.username = %s""",
                (uname,),
            )
            row = cur.fetchone()
    is_valid = bool(
        row
        and row["u_active"] == 1
        and row["office_id"] == oid
        and (data.get("role") == "superadmin" or row["o_active"] == 1)
    )
    _active_user_cache[(uname, oid)] = (now_ts + 30, is_valid)
    if not is_valid:
        raise HTTPException(status_code=401, detail="Account or office is deactivated")
    return data


def require_office_user(user: dict = Depends(get_current_user)):
    if user.get("role") not in ("supervisor", "operator") or not user.get("office_id") or user.get("office_id") == "SYSTEM":
        raise HTTPException(status_code=403, detail="Office user account required")
    return user


def require_supervisor(user: dict = Depends(require_office_user)):
    if user.get("role") != "supervisor":
        raise HTTPException(status_code=403, detail="Authorization required for this action")
    return user


def require_superadmin(user: dict = Depends(get_current_user)):
    if user.get("role") != "superadmin":
        raise HTTPException(status_code=403, detail="System administration authorization required")
    return user


def to_float(val) -> float:
    if val is None or val == "":
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).replace(",", "").replace("*", "").strip()
    try:
        return float(s) if s else 0.0
    except ValueError:
        return 0.0


def to_int(val) -> int:
    return int(round(to_float(val)))


def round_whole(val: float) -> float:
    return float(Decimal(str(val)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))


def to_clean_str(val) -> str:
    if val is None:
        return ""
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    return str(val).strip()


def normalize_office_id(raw: str) -> str:
    return re.sub(r"[^A-Za-z0-9]+", "_", raw.strip().upper()).strip("_")


def parse_excel_date(val) -> Optional[str]:
    if val is None or val == "":
        return None
    if isinstance(val, (datetime, date)):
        return val.strftime("%Y-%m-%d")
    s = str(val).strip()
    for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%Y/%m/%d", "%d.%m.%Y", "%d-%b-%Y", "%d %b %Y"):
        try:
            return datetime.strptime(s, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return None


def month_year_to_fy(month_name: str, year: int) -> str:
    if month_name in ("January", "February", "March"):
        return f"{year - 1}-{str(year)[-2:]}"
    return f"{year}-{str(year + 1)[-2:]}"


def current_fy_str() -> str:
    today = date.today()
    if today.month in (1, 2, 3):
        return f"{today.year - 1}-{str(today.year)[-2:]}"
    return f"{today.year}-{str(today.year + 1)[-2:]}"


def _clean_cell(c) -> str:
    return re.sub(r"\s+", " ", (c or "")).strip()


def _last_num_in_row(cells: List[str]) -> Optional[float]:
    for c in reversed(cells):
        m = re.search(r"([\d,]+(?:\.\d{1,2})?)", c)
        if m:
            return to_float(m.group(1))
    return None


def parse_bpc_bill_pdf(pdf_bytes: bytes) -> dict:
    plain_pages = []
    layout_pages = []
    all_tables = []
    p1_tables = []

    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        if not pdf.pages:
            raise ValueError("Empty PDF file")
        for idx, page in enumerate(pdf.pages):
            plain = page.extract_text() or ""
            try:
                layout_raw = page.extract_text(layout=True) or plain
                layout = "\n".join(re.sub(r"[ \t]+", " ", ln).strip() for ln in layout_raw.splitlines() if ln.strip())
            except Exception:
                layout = plain
            plain_pages.append(plain)
            layout_pages.append(layout)

            tables = page.extract_tables() or []
            if idx == 0:
                p1_tables = tables
            all_tables.extend(tables)

    p1_plain = plain_pages[0]
    p1_layout = layout_pages[0]
    full_plain = "\n".join(plain_pages)
    full_layout = "\n".join(layout_pages)

    if not full_plain.strip() and not full_layout.strip():
        raise ValueError("No readable text found in PDF (scanned image PDF is not supported)")

    def search_both(pattern: str, text_a: str, text_b: str):
        m = re.search(pattern, text_a, re.IGNORECASE)
        return m if m else re.search(pattern, text_b, re.IGNORECASE)

    # 1. Header fields
    cust_m = search_both(r"Customer\s*:\s*(\d+)\s*-\s*([^\n]+)", p1_plain, p1_layout)
    if not cust_m:
        cust_m = search_both(r"Customer\s*:\s*(\d+)\s*-\s*([^\n]+)", full_plain, full_layout)
    if not cust_m:
        raise ValueError("Customer ID / Name not found in PDF")
    customer_id = cust_m.group(1).strip()
    customer_name = re.split(r"\bBilling\s+Office\b", cust_m.group(2), flags=re.IGNORECASE)[0]
    customer_name = re.sub(r"\s+", " ", customer_name).strip()

    cont_m = search_both(r"Contract\s*(?:Id|No\.?)\s*:\s*([A-Za-z0-9_-]+)", p1_plain, p1_layout)
    if not cont_m:
        raise ValueError("Contract Id not found in PDF")
    contract_id = cont_m.group(1).strip()

    inv_m = search_both(r"(?:Invoice|Bill)\s*(?:Number|No\.?)\s*:\s*([A-Za-z0-9_/-]+)", p1_plain, p1_layout)
    invoice_number = inv_m.group(1).strip() if inv_m else ""

    mon_m = search_both(r"Month\s*:\s*([A-Za-z]+)[\s-]+(\d{4})", p1_plain, p1_layout)
    if not mon_m:
        raise ValueError("Billing Month & Year not found in PDF")
    month_name = MONTH_ABBR.get(mon_m.group(1).strip().lower())
    if not month_name:
        raise ValueError(f"Unrecognized month '{mon_m.group(1)}' in PDF")
    bill_year = int(mon_m.group(2))
    financial_year = month_year_to_fy(month_name, bill_year)

    # 2. Category & Account Type
    head_txt = re.sub(r"-\s*\n\s*", "", p1_plain[:800] + " " + p1_layout[:800]).upper()
    if "INDIAPOST PARCEL" in head_txt or "BUSINESS PARCEL" in head_txt:
        category = "BP"
    elif "SPEED POST" in head_txt or "SPEEDPOST" in head_txt:
        category = "SP"
    else:
        category = "R"

    if "ADVANCE COD" in head_txt:
        account_type = "Advance COD"
    elif "BNPL" in head_txt:
        account_type = "BNPL"
    else:
        account_type = "Advance"

    # 3. Page 1 Summary Numbers
    total_discount_pdf = 0.0
    base_tariff = 0.0
    cgst = 0.0
    sgst = 0.0
    igst = 0.0
    net_payable = 0.0
    articles_p1 = 0
    gross_p1 = 0.0

    for tbl in p1_tables:
        saw_1234_header = False
        for row in tbl:
            cells = [_clean_cell(c) for c in row if _clean_cell(c)]
            if not cells:
                continue
            joined = " ".join(cells).lower()

            if "(1)" in joined and "(2)" in joined and "(3)" in joined:
                saw_1234_header = True
                continue
            if saw_1234_header:
                saw_1234_header = False
                nums = [to_float(c) for c in cells if re.fullmatch(r"[\d,]+(?:\.\d{1,2})?", c)]
                if len(nums) >= 2:
                    articles_p1 = int(round(nums[0] + nums[1]))
                continue

            if "business for the month" in joined:
                val = _last_num_in_row(cells)
                if val is not None:
                    gross_p1 = val
            elif "total discount applicable" in joined:
                val = _last_num_in_row(cells)
                if val is not None:
                    total_discount_pdf = val
            elif "net " in joined and " charges" in joined:
                val = _last_num_in_row(cells)
                if val is not None:
                    base_tariff = val
            elif "cgst" in joined and "tax applicable" in joined:
                val = _last_num_in_row(cells)
                if val is not None:
                    cgst = val
            elif "sgst" in joined and "tax applicable" in joined:
                val = _last_num_in_row(cells)
                if val is not None:
                    sgst = val
            elif "igst" in joined and "tax applicable" in joined:
                val = _last_num_in_row(cells)
                if val is not None:
                    igst = val
            elif "net payable amount" in joined or "net amount to be received" in joined or "total payable amount" in joined:
                val = _last_num_in_row(cells)
                if val is not None:
                    net_payable = val

    num_pat = r"[:\-]?\s*(?:Rs\.?|INR|₹)?\s*([\d,]+(?:\.\d{1,2})?)"
    if total_discount_pdf == 0:
        m = search_both(rf"Total\s+Discount\s+applicable\s*{num_pat}", p1_layout, p1_plain)
        if m:
            total_discount_pdf = to_float(m.group(1))
    if base_tariff == 0:
        m = search_both(rf"Net\s+.+?\s+charges\s*{num_pat}", p1_layout, p1_plain)
        if m:
            base_tariff = to_float(m.group(1))
    if cgst == 0:
        m = search_both(rf"CGST[^\n]*?Tax\s+applicable\s*{num_pat}", p1_layout, p1_plain)
        if m:
            cgst = to_float(m.group(1))
    if sgst == 0:
        m = search_both(rf"SGST[^\n]*?Tax\s+applicable\s*{num_pat}", p1_layout, p1_plain)
        if m:
            sgst = to_float(m.group(1))
    if igst == 0:
        m = search_both(rf"IGST[^\n]*?Tax\s+applicable\s*{num_pat}", p1_layout, p1_plain)
        if m:
            igst = to_float(m.group(1))
    if net_payable == 0:
        m = (
            search_both(rf"(?:Net|Total)\s+payable\s+amount\s*{num_pat}", p1_layout, p1_plain)
            or search_both(rf"Net\s+amount\s+to\s+be\s+received\s*{num_pat}", p1_layout, p1_plain)
            or search_both(rf"(?:Net|Total)\s+payable\s+amount\s*{num_pat}", full_layout, full_plain)
        )
        if m:
            net_payable = to_float(m.group(1))
        elif base_tariff > 0:
            net_payable = round(base_tariff + cgst + sgst + igst, 2)

    if articles_p1 == 0:
        art_m = search_both(
            r"\(1\)\s*\(2\)\s*\(3\)\s*\(4\)[\s\S]{0,80}?(\d+)\s+(\d+)\s+[\d,]+\.\d{2}\s+[\d,]+\.\d{2}",
            p1_layout,
            p1_plain,
        )
        if art_m:
            articles_p1 = int(art_m.group(1)) + int(art_m.group(2))

    # 4. Product-wise Revenue & Discount Rates across ALL PDF tables
    revs = {col: 0.0 for col in MAIL_TYPE_LABELS.keys()}
    articles_detail = 0
    discount_rates = []

    for tbl in all_tables:
        for row in tbl:
            clean_cells = [_clean_cell(c) for c in row]

            non_empty = [c for c in clean_cells if c]
            if len(non_empty) >= 2 and re.fullmatch(r"\d+(?:\.\d+)?\s*%", non_empty[-1]):
                pct_val = to_float(non_empty[-1].replace("%", "")) / 100.0
                discount_rates.append((" ".join(non_empty[:-1]).lower(), pct_val))
                continue

            matched_prod = None
            matched_idx = -1
            for idx_c, cell_txt in enumerate(clean_cells):
                token_key = re.sub(r"\s+", "", cell_txt).upper()
                if token_key in PDF_PRODUCT_TO_DB:
                    matched_prod = PDF_PRODUCT_TO_DB[token_key]
                    matched_idx = idx_c
                    break

            if matched_prod:
                trailing_nums = []
                for cell_txt in clean_cells[matched_idx + 1:]:
                    if re.fullmatch(r"[\d,]+(?:\.\d{1,2})?", cell_txt):
                        trailing_nums.append(to_float(cell_txt))
                if len(trailing_nums) >= 2:
                    r_art = int(round(trailing_nums[0]))
                    r_tariff = trailing_nums[-1]
                    revs[matched_prod] = round(revs[matched_prod] + r_tariff, 2)
                    articles_detail += r_art
                continue

    if sum(revs.values()) == 0:
        prod_keys_regex = "|".join(sorted(PDF_PRODUCT_TO_DB.keys(), key=len, reverse=True))
        row_pat = re.compile(
            rf"\b({prod_keys_regex})\b\s+(\d+)\s+([\d,]+\.\d{{2}})\s+([\d,]+\.\d{{2}})"
        )
        scan_text = full_layout if row_pat.search(full_layout) else full_plain
        for m in row_pat.finditer(scan_text):
            db_col = PDF_PRODUCT_TO_DB[m.group(1)]
            revs[db_col] = round(revs[db_col] + to_float(m.group(4)), 2)
            articles_detail += int(m.group(2))

    if articles_p1 > 0:
        articles = articles_p1
    elif articles_detail > 0:
        articles = articles_detail
    else:
        tot_m = search_both(r"\bTotal\s+(\d+)\s+[\d,]+\.\d{2}\s+[\d,]+\.\d{2}", full_layout, full_plain)
        articles = int(tot_m.group(1)) if tot_m else 0

    if sum(revs.values()) == 0 and base_tariff > 0:
        gross_val = gross_p1 if gross_p1 > 0 else (base_tariff + total_discount_pdf)
        if category == "BP":
            revs["rev_business_parcel"] = round(gross_val, 2)
        else:
            revs["rev_sp_inland_doc"] = round(gross_val, 2)

    if base_tariff == 0 and net_payable > 0:
        base_tariff = round(net_payable - cgst - sgst - igst, 2)
    if base_tariff == 0 and sum(revs.values()) > 0:
        base_tariff = round(sum(revs.values()) - total_discount_pdf, 2)
        if net_payable == 0:
            net_payable = round(base_tariff + cgst + sgst + igst, 2)

    if net_payable == 0 and articles == 0:
        raise ValueError("Could not locate bill totals on Page 1")

    # 5. Product-wise Discount Calculation (Always ROUND to whole number)
    disc_business_parcel = 0.0
    disc_sp_inland_doc = 0.0
    disc_sp_inland_parcel = 0.0

    for label, pct in discount_rates:
        label_norm = re.sub(r"[_\s]+", " ", label).strip().lower()
        if "discount % applicable" in label_norm:
            continue
        if "24/48" in label_norm and "doc" in label_norm:
            disc_sp_inland_doc += round_whole((revs["rev_24_sp_doc"] + revs["rev_48_sp_doc"]) * pct)
        elif "24" in label_norm and ("parcel" in label_norm or "special" in label_norm or "spp" in label_norm):
            disc_sp_inland_parcel += round_whole((revs["rev_24_spp_parspl"] + revs["rev_24_sp_parcel"]) * pct)
        elif "sp inland doc" in label_norm or ("speed post" in label_norm and "doc" in label_norm):
            disc_sp_inland_doc += round_whole(revs["rev_sp_inland_doc"] * pct)
        elif "sp inland parcel" in label_norm or ("speed post" in label_norm and "parcel" in label_norm):
            disc_sp_inland_parcel += round_whole(revs["rev_sp_inland_parcel"] * pct)
        elif "business parcel" in label_norm or "indiapost parcel" in label_norm:
            disc_business_parcel += round_whole(revs["rev_business_parcel"] * pct)

    if (disc_business_parcel + disc_sp_inland_doc + disc_sp_inland_parcel) == 0 and total_discount_pdf > 0:
        r_2448_doc = search_both(r"24/48\s*Speed\s*Post\s*Document\s+(\d+(?:\.\d+)?)\s*%", full_layout, full_plain)
        if r_2448_doc:
            disc_sp_inland_doc += round_whole((revs["rev_24_sp_doc"] + revs["rev_48_sp_doc"]) * (to_float(r_2448_doc.group(1)) / 100.0))

        r_24_spp = search_both(r"24\s*Speed\s*Post\s*Parcel(?:\s*Special)?\s+(\d+(?:\.\d+)?)\s*%", full_layout, full_plain)
        if r_24_spp:
            disc_sp_inland_parcel += round_whole((revs["rev_24_spp_parspl"] + revs["rev_24_sp_parcel"]) * (to_float(r_24_spp.group(1)) / 100.0))

        r_sp_doc = search_both(r"SP[_\s]+Inland[_\s]+Doc(?:ument)?\s+(\d+(?:\.\d+)?)\s*%", full_layout, full_plain)
        if r_sp_doc:
            disc_sp_inland_doc += round_whole(revs["rev_sp_inland_doc"] * (to_float(r_sp_doc.group(1)) / 100.0))

        r_sp_pcl = search_both(r"(?:SP[_\s]+Inland|Speed\s*Post)[_\s]+Parcel\s+(\d+(?:\.\d+)?)\s*%", full_layout, full_plain)
        if r_sp_pcl:
            disc_sp_inland_parcel += round_whole(revs["rev_sp_inland_parcel"] * (to_float(r_sp_pcl.group(1)) / 100.0))

        r_bp = search_both(r"Business\s*Parcel\s+(\d+(?:\.\d+)?)\s*%", full_layout, full_plain)
        if r_bp:
            disc_business_parcel += round_whole(revs["rev_business_parcel"] * (to_float(r_bp.group(1)) / 100.0))

    calc_disc_sum = disc_business_parcel + disc_sp_inland_doc + disc_sp_inland_parcel
    target_disc = round_whole(total_discount_pdf)
    if calc_disc_sum == 0 and target_disc > 0:
        if category == "BP":
            disc_business_parcel = target_disc
        elif revs["rev_24_spp_parspl"] > 0 or revs["rev_24_sp_parcel"] > 0:
            disc_sp_inland_parcel = target_disc
        else:
            disc_sp_inland_doc = target_disc

    return {
        "customer_id": customer_id,
        "customer_name": customer_name,
        "contract_id": contract_id,
        "invoice_number": invoice_number,
        "month_name": month_name,
        "month_order": MONTH_ORDER[month_name],
        "financial_year": financial_year,
        "category": category,
        "account_type": account_type,
        "articles": articles,
        "amount": round(net_payable, 2),
        "base_tariff": round(base_tariff, 2),
        "cgst": round(cgst, 2),
        "sgst": round(sgst, 2),
        "igst": round(igst, 2),
        "disc_business_parcel": disc_business_parcel,
        "disc_sp_inland_doc": disc_sp_inland_doc,
        "disc_sp_inland_parcel": disc_sp_inland_parcel,
        **revs,
    }


# ---------------- AUTH & METADATA ----------------

@app.post("/api/login")
def login(username: str = Form(...), password: str = Form(...)):
    with get_db_conn() as conn:
        with conn.cursor() as cur:
            cur.execute(
                """SELECT u.*, o.office_name, o.is_active AS office_active
                   FROM users u
                   LEFT JOIN offices o ON u.office_id = o.office_id
                   WHERE u.username = %s""",
                (username.strip(),),
            )
            user = cur.fetchone()

    if not user or not hmac.compare_digest(user["password_hash"], hash_password(password)):
        raise HTTPException(status_code=401, detail="Invalid username or password")
    if user["is_active"] != 1:
        raise HTTPException(status_code=403, detail="This user account is deactivated.")
    if user["role"] != "superadmin" and (not user["office_name"] or user["office_active"] != 1):
        raise HTTPException(status_code=403, detail="This office account is currently deactivated.")

    office_name = "System Administration" if user["role"] == "superadmin" else user["office_name"]
    payload = {
        "username": user["username"],
        "role": user["role"],
        "full_name": user["full_name"],
        "office_id": user["office_id"],
        "office_name": office_name,
    }
    token = serializer.dumps(payload)
    return {"token": token, "user": payload}


@app.post("/api/change-password")
def change_password(
    old_password: str = Form(...),
    new_password: str = Form(...),
    user: dict = Depends(get_current_user),
):
    if len(new_password) < 6:
        raise HTTPException(status_code=400, detail="New password must be at least 6 characters")
    with get_db_conn() as conn:
        with conn.cursor() as cur:
            cur.execute("SELECT * FROM users WHERE username = %s", (user["username"],))
            row = cur.fetchone()
            if not row or not hmac.compare_digest(row["password_hash"], hash_password(old_password)):
                raise HTTPException(status_code=400, detail="Current password is incorrect")
            cur.execute("UPDATE users SET password_hash = %s WHERE username = %s", (hash_password(new_password), user["username"]))
        log_audit(conn, "PASSWORD_CHANGE", user, "Changed account password", office_id=user["office_id"])
        conn.commit()
    return {"message": "Password updated successfully"}


@app.get("/api/financial-years")
def list_financial_years(user: dict = Depends(require_office_user)):
    office_id = user["office_id"]
    cur_fy = current_fy_str()
    base_years = {"2024-25", "2025-26", "2026-27", cur_fy}
    with get_db_conn() as conn:
        with conn.cursor() as cur:
            cur.execute(
                """SELECT DISTINCT financial_year FROM monthly_records WHERE office_id = %s AND is_deleted = 0
                   UNION
                   SELECT DISTINCT financial_year FROM bnpl_payments WHERE office_id = %s AND is_deleted = 0""",
                (office_id, office_id),
            )
            for r in cur.fetchall():
                if r["financial_year"]:
                    base_years.add(r["financial_year"])
    return {"current_fy": cur_fy, "years": sorted(base_years)}


# ---------------- SUPER ADMIN: OFFICES & USERS ----------------

@app.get("/api/admin/offices")
def admin_list_offices(user: dict = Depends(require_superadmin)):
    with get_db_conn() as conn:
        with conn.cursor() as cur:
            cur.execute("""
                SELECT o.office_id, o.office_name, o.is_active, o.created_at,
                       (SELECT COUNT(*) FROM users u WHERE u.office_id = o.office_id AND u.role <> 'superadmin') AS user_count,
                       (SELECT COUNT(*) FROM customers c WHERE c.office_id = o.office_id) AS customer_count,
                       (SELECT COUNT(*) FROM monthly_records r WHERE r.office_id = o.office_id AND r.is_deleted = 0) AS active_records
                FROM offices o
                ORDER BY o.created_at ASC, o.office_name ASC
            """)
            return [dict(r) for r in cur.fetchall()]


@app.post("/api/admin/offices")
def admin_create_office(
    office_name: str = Form(...),
    office_code: str = Form(""),
    user: dict = Depends(require_superadmin),
):
    name = office_name.strip()
    if len(name) < 2:
        raise HTTPException(status_code=400, detail="Office name is required")
    oid = normalize_office_id(office_code if office_code.strip() else name)
    if not oid or oid == "SYSTEM":
        raise HTTPException(status_code=400, detail="Invalid office code")

    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with get_db_conn() as conn:
        with conn.cursor() as cur:
            cur.execute("SELECT office_id FROM offices WHERE office_id = %s", (oid,))
            if cur.fetchone():
                raise HTTPException(status_code=409, detail=f"Office Code '{oid}' already exists")
            cur.execute(
                "INSERT INTO offices (office_id, office_name, is_active, created_at) VALUES (%s, %s, 1, %s)",
                (oid, name, now_str),
            )
        log_audit(conn, "OFFICE_CREATE", user, f"Created office {name} ({oid})", office_id="SYSTEM")
        conn.commit()
    return {"message": f"Office '{name}' ({oid}) created successfully.", "office_id": oid}


@app.post("/api/admin/offices/{old_office_id}/update")
def admin_update_office(
    old_office_id: str,
    office_name: str = Form(...),
    office_code: str = Form(...),
    user: dict = Depends(require_superadmin),
):
    new_name = office_name.strip()
    if len(new_name) < 2:
        raise HTTPException(status_code=400, detail="Office name must be at least 2 characters")
    new_oid = normalize_office_id(office_code)
    if not new_oid or new_oid == "SYSTEM":
        raise HTTPException(status_code=400, detail="Invalid Office Code")

    with get_db_conn() as conn:
        with conn.cursor() as cur:
            cur.execute("SELECT * FROM offices WHERE office_id = %s", (old_office_id,))
            existing = cur.fetchone()
            if not existing:
                raise HTTPException(status_code=404, detail="Office not found")

            if new_oid != old_office_id:
                cur.execute("SELECT office_id FROM offices WHERE office_id = %s", (new_oid,))
                if cur.fetchone():
                    raise HTTPException(status_code=409, detail=f"Office Code '{new_oid}' already exists")

                cur.execute("UPDATE offices SET office_id = %s, office_name = %s WHERE office_id = %s", (new_oid, new_name, old_office_id))
                cur.execute("UPDATE users SET office_id = %s WHERE office_id = %s", (new_oid, old_office_id))
                cur.execute("UPDATE customers SET office_id = %s WHERE office_id = %s", (new_oid, old_office_id))
                cur.execute("UPDATE upload_batches SET office_id = %s WHERE office_id = %s", (new_oid, old_office_id))
                cur.execute("UPDATE monthly_records SET office_id = %s WHERE office_id = %s", (new_oid, old_office_id))
                cur.execute("UPDATE bnpl_payments SET office_id = %s WHERE office_id = %s", (new_oid, old_office_id))
                cur.execute("UPDATE audit_logs SET office_id = %s WHERE office_id = %s", (new_oid, old_office_id))
            else:
                cur.execute("UPDATE offices SET office_name = %s WHERE office_id = %s", (new_name, old_office_id))

        log_audit(
            conn,
            "OFFICE_UPDATE",
            user,
            f"Updated office '{existing['office_name']}' ({old_office_id}) -> '{new_name}' ({new_oid})",
            office_id="SYSTEM",
        )
        conn.commit()
    _active_user_cache.clear()

    msg = f"Office updated to '{new_name}' ({new_oid})."
    if new_oid != old_office_id:
        msg += " Note: Logged-in users of this office should logout and login again."
    return {"message": msg}


@app.post("/api/admin/offices/{office_id}/toggle")
def admin_toggle_office(office_id: str, user: dict = Depends(require_superadmin)):
    with get_db_conn() as conn:
        with conn.cursor() as cur:
            cur.execute("SELECT * FROM offices WHERE office_id = %s", (office_id,))
            off = cur.fetchone()
            if not off:
                raise HTTPException(status_code=404, detail="Office not found")
            new_state = 0 if off["is_active"] == 1 else 1
            cur.execute("UPDATE offices SET is_active = %s WHERE office_id = %s", (new_state, office_id))
        log_audit(conn, "OFFICE_STATUS", user, f"{'Activated' if new_state else 'Deactivated'} office {off['office_name']} ({office_id})", office_id="SYSTEM")
        conn.commit()
    _active_user_cache.clear()
    return {"message": f"Office {'activated' if new_state else 'deactivated'} successfully."}


@app.get("/api/admin/users")
def admin_list_users(user: dict = Depends(require_superadmin)):
    with get_db_conn() as conn:
        with conn.cursor() as cur:
            cur.execute("""
                SELECT u.id, u.username, u.role, u.full_name, u.office_id, u.is_active, o.office_name
                FROM users u
                LEFT JOIN offices o ON u.office_id = o.office_id
                WHERE u.role <> 'superadmin'
                ORDER BY o.office_name ASC, u.role DESC, u.username ASC
            """)
            return [dict(r) for r in cur.fetchall()]


@app.post("/api/admin/users")
def admin_create_user(
    office_id: str = Form(...),
    username: str = Form(...),
    full_name: str = Form(...),
    role: str = Form(...),
    password: str = Form("Dop@1234"),
    user: dict = Depends(require_superadmin),
):
    uname = username.strip()
    if len(uname) < 3 or " " in uname:
        raise HTTPException(status_code=400, detail="Username must be at least 3 characters without spaces")
    if role not in ("supervisor", "operator"):
        raise HTTPException(status_code=400, detail="Role must be supervisor or operator")
    pwd = password.strip() if password and password.strip() else "Dop@1234"
    if len(pwd) < 6:
        raise HTTPException(status_code=400, detail="Password must be at least 6 characters")

    with get_db_conn() as conn:
        with conn.cursor() as cur:
            cur.execute("SELECT office_name FROM offices WHERE office_id = %s", (office_id,))
            off = cur.fetchone()
            if not off:
                raise HTTPException(status_code=404, detail="Office not found")

            cur.execute("SELECT id FROM users WHERE username = %s", (uname,))
            if cur.fetchone():
                raise HTTPException(status_code=409, detail=f"Username '{uname}' already exists.")

            cur.execute(
                """INSERT INTO users (username, password_hash, role, full_name, office_id, is_active)
                   VALUES (%s, %s, %s, %s, %s, 1)""",
                (uname, hash_password(pwd), role, full_name.strip(), office_id),
            )
        log_audit(conn, "USER_CREATE", user, f"Created {role} '{uname}' for {off['office_name']} ({office_id})", office_id="SYSTEM")
        conn.commit()
    return {"message": f"User '{uname}' ({role}) created for {off['office_name']} with password '{pwd}'."}


@app.post("/api/admin/users/{user_id}/reset-password")
def admin_reset_password(
    user_id: int,
    new_password: str = Form("Dop@1234"),
    user: dict = Depends(require_superadmin),
):
    pwd = new_password.strip() if new_password and new_password.strip() else "Dop@1234"
    if len(pwd) < 6:
        raise HTTPException(status_code=400, detail="Password must be at least 6 characters")
    with get_db_conn() as conn:
        with conn.cursor() as cur:
            cur.execute("SELECT username, role, office_id FROM users WHERE id = %s AND role <> 'superadmin'", (user_id,))
            target = cur.fetchone()
            if not target:
                raise HTTPException(status_code=404, detail="Office user not found")
            cur.execute("UPDATE users SET password_hash = %s WHERE id = %s", (hash_password(pwd), user_id))
        log_audit(conn, "ADMIN_PASSWORD_RESET", user, f"Reset password for {target['username']} ({target['office_id']})", office_id="SYSTEM")
        conn.commit()
    return {"message": f"Password updated to '{pwd}' for '{target['username']}'."}


@app.post("/api/admin/users/{user_id}/toggle")
def admin_toggle_user(user_id: int, user: dict = Depends(require_superadmin)):
    with get_db_conn() as conn:
        with conn.cursor() as cur:
            cur.execute("SELECT username, is_active, office_id FROM users WHERE id = %s AND role <> 'superadmin'", (user_id,))
            target = cur.fetchone()
            if not target:
                raise HTTPException(status_code=404, detail="Office user not found")
            new_state = 0 if target["is_active"] == 1 else 1
            cur.execute("UPDATE users SET is_active = %s WHERE id = %s", (new_state, user_id))
        log_audit(conn, "USER_STATUS", user, f"{'Activated' if new_state else 'Deactivated'} user {target['username']}", office_id="SYSTEM")
        conn.commit()
    _active_user_cache.clear()
    return {"message": f"User '{target['username']}' {'activated' if new_state else 'deactivated'}."}


@app.post("/api/admin/users/{user_id}/delete")
def admin_delete_user(user_id: int, user: dict = Depends(require_superadmin)):
    with get_db_conn() as conn:
        with conn.cursor() as cur:
            cur.execute("SELECT username, role, office_id FROM users WHERE id = %s AND role <> 'superadmin'", (user_id,))
            target = cur.fetchone()
            if not target:
                raise HTTPException(status_code=404, detail="Office user not found")
            cur.execute("DELETE FROM users WHERE id = %s AND role <> 'superadmin'", (user_id,))
        log_audit(
            conn,
            "USER_DELETE",
            user,
            f"Deleted user '{target['username']}' ({target['role']}) from office {target['office_id']}",
            office_id="SYSTEM",
        )
        conn.commit()
    _active_user_cache.clear()
    return {"message": f"User '{target['username']}' deleted successfully."}


# ---------------- UPLOAD (EXCEL + TEMPLATE + BULK PDF), ENTRIES & DELETE ----------------

@app.get("/api/upload/template")
def download_monthly_upload_template(user: dict = Depends(require_office_user)):
    office_id = user["office_id"]
    office_name = user.get("office_name", office_id)
    with get_db_conn() as conn:
        with conn.cursor() as cur:
            cur.execute(
                "SELECT customer_name, category, customer_id, contract_id, account_type FROM customers WHERE office_id = %s ORDER BY customer_name ASC",
                (office_id,),
            )
            custs = cur.fetchall()

    wb = Workbook()
    ws = wb.active
    ws.title = "Monthly Billing"

    row1_cols = [
        "Customer Name", "Category", "Customer ID", "Contract ID",
        "Type", "Invoice Number", "Articles", "Amount", "BASE TARIFF",
    ]
    for i, title in enumerate(row1_cols, start=1):
        ws.cell(row=1, column=i, value=title)

    ws.cell(row=1, column=10, value="BASE TARIFF")
    ws.merge_cells("J1:T1")
    ws.cell(row=1, column=21, value="GST")
    ws.merge_cells("U1:W1")
    ws.cell(row=1, column=24, value="DISCOUNT")
    ws.merge_cells("X1:Z1")

    col_specs = [
        (10, "24 SPEEDPOST DOC", "1201015700"),
        (11, "24 SPEEDPOST PARCEL", "1201016000"),
        (12, "24 SPP PARSPL", "1201018200"),
        (13, "48 SPEEDPOST DOC", "1201015800"),
        (14, "BUSINESS PARCEL", "1201002300"),
        (15, "FGN AIR PARCEL", "1201002800"),
        (16, "FGN SP DOCUMENT", "1201017500"),
        (17, "FGN SP MERCHANDISE", "1201017600"),
        (18, "PARCEL", "1201003600"),
        (19, "SP INLAND DOC", "1201000600"),
        (20, "SP INLAND PARCEL", "1201003400"),
        (21, "CGST", "8661000100"),
        (22, "SGST", "8661000200"),
        (23, "IGST", "8661000400"),
        (24, "BUSINESS PARCEL", "1201015200"),
        (25, "SP INLAND DOC", "1201016200"),
        (26, "SP INLAND PARCEL", "1201016300"),
    ]
    for col_idx, label, gl_code in col_specs:
        ws.cell(row=2, column=col_idx, value=label)
        ws.cell(row=3, column=col_idx, value=gl_code)

    red_fill = PatternFill(start_color="B91C1C", end_color="B91C1C", fill_type="solid")
    slate_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    sub_fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
    white_bold = Font(color="FFFFFF", bold=True)
    dark_bold = Font(color="0F172A", bold=True)

    for c_i in range(1, 27):
        c1 = ws.cell(row=1, column=c_i)
        c1.fill = red_fill if c_i <= 9 else slate_fill
        c1.font = white_bold
        c2 = ws.cell(row=2, column=c_i)
        c2.fill = sub_fill
        c2.font = dark_bold
        c3 = ws.cell(row=3, column=c_i)
        c3.fill = sub_fill
        c3.font = Font(color="475569", size=9)
        ws.column_dimensions[get_column_letter(c_i)].width = 28 if c_i == 1 else 18

    dv_cat = DataValidation(type="list", formula1='"SP,BP,R"', allow_blank=True)
    dv_type = DataValidation(type="list", formula1='"BNPL,Advance,Advance COD"', allow_blank=True)
    ws.add_data_validation(dv_cat)
    ws.add_data_validation(dv_type)
    dv_cat.add("B4:B500")
    dv_type.add("E4:E500")

    ws2 = wb.create_sheet("Registered Customers")
    ws2.append(["Customer Name", "Category", "Customer ID", "Contract ID", "Type"])
    for c_i in range(1, 6):
        cell = ws2.cell(row=1, column=c_i)
        cell.fill = slate_fill
        cell.font = white_bold
    for c in custs:
        ws2.append([c["customer_name"], c["category"] or "", c["customer_id"], c["contract_id"], c["account_type"] or ""])
    for i, w in enumerate([34, 12, 18, 18, 16], start=1):
        ws2.column_dimensions[get_column_letter(i)].width = w

    ws3 = wb.create_sheet("Instructions")
    for line in [
        [f"Monthly Consolidated Billing Upload Instructions — {office_name}"],
        ["1. Enter customer billing rows in 'Monthly Billing' sheet starting from Row 4."],
        ["2. Do NOT delete or rename Rows 1-3 (Row 3 contains GL codes used for automatic mapping)."],
        ["3. Required columns: Customer Name, Customer ID, Contract ID."],
        ["4. Copy existing customer details easily from the 'Registered Customers' sheet."],
    ]:
        ws3.append(line)
    ws3.cell(row=1, column=1).font = Font(bold=True, size=12)
    ws3.column_dimensions["A"].width = 85

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    safe_oid = re.sub(r"[^A-Za-z0-9_-]", "", office_id)
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename=Monthly_Billing_Template_{safe_oid}.xlsx"},
    )


@app.post("/api/upload")
def upload_excel(
    financial_year: str = Form(...),
    month_name: str = Form(...),
    file: UploadFile = File(...),
    user: dict = Depends(require_office_user),
):
    office_id = user["office_id"]
    if month_name not in MONTH_ORDER:
        raise HTTPException(status_code=400, detail="Invalid month selected")
    fname = file.filename or "upload.xlsx"
    if not fname.lower().endswith((".xlsx", ".xlsm")):
        raise HTTPException(status_code=400, detail="Please upload an .xlsx or .xlsm Excel file")

    content = file.file.read()
    try:
        wb = load_workbook(io.BytesIO(content), data_only=True)
    except Exception as e:
        raise HTTPException(status_code=400, detail=f"Could not read Excel file: {e}")
    finally:
        del content

    ws = wb[month_name] if month_name in wb.sheetnames else wb.active

    gl_col_map = {}
    for col_idx in range(1, min(ws.max_column + 1, 35)):
        gl_val = to_clean_str(ws.cell(row=3, column=col_idx).value)
        if gl_val in GL_TO_DB:
            gl_col_map[GL_TO_DB[gl_val]] = col_idx

    default_cols = {
        "rev_24_sp_doc": 10, "rev_24_sp_parcel": 11, "rev_24_spp_parspl": 12,
        "rev_48_sp_doc": 13, "rev_business_parcel": 14, "rev_fgn_air_parcel": 15,
        "rev_fgn_sp_doc": 16, "rev_fgn_sp_merch": 17, "rev_parcel": 18,
        "rev_sp_inland_doc": 19, "rev_sp_inland_parcel": 20,
        "cgst": 21, "sgst": 22, "igst": 23,
        "disc_business_parcel": 24, "disc_sp_inland_doc": 25, "disc_sp_inland_parcel": 26,
    }
    for k, idx in default_cols.items():
        gl_col_map.setdefault(k, idx)

    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    m_order = MONTH_ORDER[month_name]

    parsed_items = []
    cust_upsert_map = {}
    total_articles = 0
    total_amount = 0.0

    for r in range(4, ws.max_row + 1):
        cust_name = to_clean_str(ws.cell(row=r, column=1).value)
        category = to_clean_str(ws.cell(row=r, column=2).value)
        cust_id = to_clean_str(ws.cell(row=r, column=3).value)
        contract_id = to_clean_str(ws.cell(row=r, column=4).value)
        acc_type = to_clean_str(ws.cell(row=r, column=5).value)
        invoice_no = to_clean_str(ws.cell(row=r, column=6).value)

        if not cust_name or not contract_id or not cust_id:
            continue

        articles = to_int(ws.cell(row=r, column=7).value)
        amount = to_float(ws.cell(row=r, column=8).value)
        base_tariff = to_float(ws.cell(row=r, column=9).value)
        vals = {field: to_float(ws.cell(row=r, column=col_i).value) for field, col_i in gl_col_map.items()}

        if amount > 0 and base_tariff == 0:
            gst_sum = vals["cgst"] + vals["sgst"] + vals["igst"]
            if gst_sum > 0:
                base_tariff = round(max(amount - gst_sum, 0.0), 2)
            else:
                base_tariff = round(amount / 1.18, 2)

        cust_upsert_map[contract_id] = (
            office_id, contract_id, cust_id, cust_name, category, acc_type, financial_year, month_name, now_str
        )
        parsed_items.append((
            cust_name, category, cust_id, contract_id, acc_type, invoice_no,
            articles, amount, base_tariff, vals
        ))
        total_articles += articles
        total_amount += amount

    wb.close()
    row_count = len(parsed_items)
    if row_count == 0:
        raise HTTPException(
            status_code=400,
            detail="No valid billing rows found in Excel. Ensure data starts at Row 4 with Customer Name, Customer ID, and Contract ID."
        )

    with get_db_conn() as conn:
        with conn.cursor() as cur:
            cur.execute(
                """SELECT b.id, b.filename
                   FROM upload_batches b
                   WHERE b.office_id = %s AND b.financial_year = %s AND b.month_name = %s
                     AND b.status = 'ACTIVE' AND b.source_type = 'EXCEL'
                     AND EXISTS (SELECT 1 FROM monthly_records m WHERE m.batch_id = b.id AND m.is_deleted = 0)""",
                (office_id, financial_year, month_name),
            )
            existing = cur.fetchone()
            if existing:
                raise HTTPException(
                    status_code=409,
                    detail=f"{month_name} ({financial_year}) Excel is already uploaded ({existing['filename']}). Delete the month first before re-uploading."
                )

            cur.execute(
                """INSERT INTO upload_batches
                   (office_id, financial_year, month_name, month_order, filename, source_type,
                    row_count, total_articles, total_amount, uploaded_by, uploaded_at, status)
                   VALUES (%s, %s, %s, %s, %s, 'EXCEL', %s, %s, %s, %s, %s, 'ACTIVE')
                   RETURNING id""",
                (office_id, financial_year, month_name, m_order, fname, row_count, total_articles, round(total_amount, 2), user["username"], now_str),
            )
            batch_id = cur.fetchone()["id"]

            cids = list(cust_upsert_map.keys())
            cur.execute(
                "SELECT contract_id FROM customers WHERE office_id = %s AND contract_id = ANY(%s)",
                (office_id, cids),
            )
            existing_cids = {r["contract_id"] for r in cur.fetchall()}
            new_customers = sum(1 for cid in cids if cid not in existing_cids)

            execute_values(
                cur,
                """INSERT INTO customers
                   (office_id, contract_id, customer_id, customer_name, category, account_type, first_seen_fy, first_seen_month, created_at)
                   VALUES %s
                   ON CONFLICT (office_id, contract_id) DO UPDATE SET
                       customer_name = EXCLUDED.customer_name,
                       category = EXCLUDED.category,
                       account_type = EXCLUDED.account_type,
                       customer_id = EXCLUDED.customer_id""",
                list(cust_upsert_map.values()),
                page_size=200,
            )

            record_tuples = [
                (
                    office_id, batch_id, financial_year, month_name, m_order,
                    cust_name, category, cust_id, contract_id, acc_type, invoice_no,
                    articles, amount, base_tariff, vals["cgst"], vals["sgst"], vals["igst"],
                    vals["disc_business_parcel"], vals["disc_sp_inland_doc"], vals["disc_sp_inland_parcel"],
                    vals["rev_24_sp_doc"], vals["rev_24_sp_parcel"], vals["rev_24_spp_parspl"], vals["rev_48_sp_doc"],
                    vals["rev_business_parcel"], vals["rev_fgn_air_parcel"], vals["rev_fgn_sp_doc"], vals["rev_fgn_sp_merch"],
                    vals["rev_parcel"], vals["rev_sp_inland_doc"], vals["rev_sp_inland_parcel"],
                )
                for (cust_name, category, cust_id, contract_id, acc_type, invoice_no, articles, amount, base_tariff, vals) in parsed_items
            ]

            execute_values(
                cur,
                """INSERT INTO monthly_records (
                    office_id, batch_id, financial_year, month_name, month_order,
                    customer_name, category, customer_id, contract_id, account_type, invoice_number,
                    articles, amount, base_tariff, cgst, sgst, igst,
                    disc_business_parcel, disc_sp_inland_doc, disc_sp_inland_parcel,
                    rev_24_sp_doc, rev_24_sp_parcel, rev_24_spp_parspl, rev_48_sp_doc,
                    rev_business_parcel, rev_fgn_air_parcel, rev_fgn_sp_doc, rev_fgn_sp_merch,
                    rev_parcel, rev_sp_inland_doc, rev_sp_inland_parcel
                ) VALUES %s""",
                record_tuples,
                page_size=200,
            )

        log_audit(
            conn,
            "EXCEL_UPLOAD",
            user,
            f"Uploaded {month_name} ({financial_year}) - {fname} | Rows: {row_count}, New Contracts: {new_customers}, Articles: {total_articles}, Revenue: {round(total_amount, 2)}",
            office_id=office_id,
        )
        conn.commit()

    return {
        "message": f"Successfully uploaded {month_name} ({financial_year})",
        "batch_id": batch_id,
        "row_count": row_count,
        "new_customers": new_customers,
        "total_articles": total_articles,
        "total_amount": round(total_amount, 2),
    }


@app.post("/api/upload-pdfs")
def upload_pdf_bills(
    files: List[UploadFile] = File(...),
    user: dict = Depends(require_office_user),
):
    office_id = user["office_id"]
    if not files:
        raise HTTPException(status_code=400, detail="Please select at least one PDF file")
    if len(files) > 30:
        raise HTTPException(status_code=400, detail="Please upload maximum 30 PDF files at a time")

    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    results = []
    saved_count = 0
    skipped_count = 0
    failed_count = 0
    total_saved_amount = 0.0

    with get_db_conn() as conn:
        batch_cache = {}
        with conn.cursor() as cur:
            for f in files:
                fname = f.filename or "bill.pdf"
                if not fname.lower().endswith(".pdf"):
                    failed_count += 1
                    results.append({"filename": fname, "status": "FAILED", "message": "Not a .pdf file"})
                    continue

                content = f.file.read()
                try:
                    parsed = parse_bpc_bill_pdf(content)
                except Exception as e:
                    failed_count += 1
                    results.append({"filename": fname, "status": "FAILED", "message": str(e)})
                    continue
                finally:
                    del content
                    gc.collect()

                fy = parsed["financial_year"]
                m_name = parsed["month_name"]
                m_order = parsed["month_order"]

                cur.execute(
                    """SELECT id FROM monthly_records
                       WHERE office_id = %s AND financial_year = %s AND month_name = %s
                         AND contract_id = %s AND COALESCE(invoice_number, '') = %s AND is_deleted = 0""",
                    (office_id, fy, m_name, parsed["contract_id"], parsed["invoice_number"]),
                )
                if cur.fetchone():
                    skipped_count += 1
                    results.append({
                        "filename": fname,
                        "status": "SKIPPED",
                        "customer": parsed["customer_name"],
                        "invoice": parsed["invoice_number"],
                        "month": f"{m_name} ({fy})",
                        "amount": parsed["amount"],
                        "message": "Duplicate — already in database",
                    })
                    continue

                b_key = (fy, m_name)
                if b_key not in batch_cache:
                    cur.execute(
                        """SELECT id FROM upload_batches
                           WHERE office_id = %s AND financial_year = %s AND month_name = %s
                             AND status = 'ACTIVE' AND source_type = 'PDF'
                           ORDER BY id DESC LIMIT 1""",
                        (office_id, fy, m_name),
                    )
                    b_row = cur.fetchone()
                    if b_row:
                        batch_cache[b_key] = b_row["id"]
                    else:
                        cur.execute(
                            """INSERT INTO upload_batches
                               (office_id, financial_year, month_name, month_order, filename, source_type, uploaded_by, uploaded_at, status)
                               VALUES (%s, %s, %s, %s, %s, 'PDF', %s, %s, 'ACTIVE')
                               RETURNING id""",
                            (office_id, fy, m_name, m_order, f"PDF_BILLS_{m_name}_{fy}", user["username"], now_str),
                        )
                        batch_cache[b_key] = cur.fetchone()["id"]
                batch_id = batch_cache[b_key]

                cur.execute(
                    """INSERT INTO customers
                       (office_id, contract_id, customer_id, customer_name, category, account_type, first_seen_fy, first_seen_month, created_at)
                       VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s)
                       ON CONFLICT (office_id, contract_id) DO UPDATE SET
                           customer_name = EXCLUDED.customer_name,
                           category = EXCLUDED.category,
                           account_type = EXCLUDED.account_type,
                           customer_id = EXCLUDED.customer_id""",
                    (
                        office_id, parsed["contract_id"], parsed["customer_id"], parsed["customer_name"],
                        parsed["category"], parsed["account_type"], fy, m_name, now_str,
                    ),
                )

                cur.execute(
                    """INSERT INTO monthly_records (
                        office_id, batch_id, financial_year, month_name, month_order,
                        customer_name, category, customer_id, contract_id, account_type, invoice_number,
                        articles, amount, base_tariff, cgst, sgst, igst,
                        disc_business_parcel, disc_sp_inland_doc, disc_sp_inland_parcel,
                        rev_24_sp_doc, rev_24_sp_parcel, rev_24_spp_parspl, rev_48_sp_doc,
                        rev_business_parcel, rev_fgn_air_parcel, rev_fgn_sp_doc, rev_fgn_sp_merch,
                        rev_parcel, rev_sp_inland_doc, rev_sp_inland_parcel
                    ) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)""",
                    (
                        office_id, batch_id, fy, m_name, m_order,
                        parsed["customer_name"], parsed["category"], parsed["customer_id"],
                        parsed["contract_id"], parsed["account_type"], parsed["invoice_number"],
                        parsed["articles"], parsed["amount"], parsed["base_tariff"],
                        parsed["cgst"], parsed["sgst"], parsed["igst"],
                        parsed["disc_business_parcel"], parsed["disc_sp_inland_doc"], parsed["disc_sp_inland_parcel"],
                        parsed["rev_24_sp_doc"], parsed["rev_24_sp_parcel"], parsed["rev_24_spp_parspl"],
                        parsed["rev_48_sp_doc"], parsed["rev_business_parcel"], parsed["rev_fgn_air_parcel"],
                        parsed["rev_fgn_sp_doc"], parsed["rev_fgn_sp_merch"], parsed["rev_parcel"],
                        parsed["rev_sp_inland_doc"], parsed["rev_sp_inland_parcel"],
                    ),
                )

                cur.execute(
                    """UPDATE upload_batches
                       SET row_count = row_count + 1,
                           total_articles = total_articles + %s,
                           total_amount = ROUND((total_amount + %s)::NUMERIC, 2)::DOUBLE PRECISION
                       WHERE id = %s AND office_id = %s""",
                    (parsed["articles"], parsed["amount"], batch_id, office_id),
                )

                saved_count += 1
                total_saved_amount += parsed["amount"]
                total_disc = round_whole(
                    parsed["disc_business_parcel"] + parsed["disc_sp_inland_doc"] + parsed["disc_sp_inland_parcel"]
                )
                results.append({
                    "filename": fname,
                    "status": "SAVED",
                    "customer": parsed["customer_name"],
                    "invoice": parsed["invoice_number"],
                    "month": f"{m_name} ({fy})",
                    "articles": parsed["articles"],
                    "discount": total_disc,
                    "amount": parsed["amount"],
                    "message": "Saved to database",
                })

        if saved_count > 0:
            log_audit(
                conn,
                "PDF_BULK_UPLOAD",
                user,
                f"Uploaded {saved_count} PDF bills (Skipped: {skipped_count}, Failed: {failed_count}) | Total Rs. {round(total_saved_amount, 2)}",
                office_id=office_id,
            )
        conn.commit()

    return {
        "saved": saved_count,
        "skipped": skipped_count,
        "failed": failed_count,
        "total_amount": round(total_saved_amount, 2),
        "results": results,
    }


@app.post("/api/months/delete")
def delete_whole_month(
    financial_year: str = Form(...),
    month_name: str = Form(...),
    reason: str = Form(...),
    supervisor_password: str = Form(...),
    user: dict = Depends(require_supervisor),
):
    office_id = user["office_id"]
    if month_name not in MONTH_ORDER:
        raise HTTPException(status_code=400, detail="Invalid month selected")
    if not reason.strip():
        raise HTTPException(status_code=400, detail="Deletion reason is required")

    with get_db_conn() as conn:
        verify_supervisor_password(conn, user["username"], office_id, supervisor_password)
        with conn.cursor() as cur:
            cur.execute(
                "SELECT COUNT(*) AS cnt FROM monthly_records WHERE office_id = %s AND financial_year = %s AND month_name = %s AND is_deleted = 0",
                (office_id, financial_year, month_name),
            )
            cnt = cur.fetchone()["cnt"]
            if cnt == 0:
                raise HTTPException(status_code=404, detail=f"No active entries found for {month_name} ({financial_year})")

            cur.execute(
                """SELECT COUNT(*) AS pcnt
                   FROM bnpl_payments p
                   JOIN monthly_records m ON (
                       p.record_id = m.id
                       OR (
                           p.record_id IS NULL
                           AND COALESCE(TRIM(p.invoice_number), '') <> ''
                           AND UPPER(TRIM(p.invoice_number)) = UPPER(TRIM(COALESCE(m.invoice_number, '')))
                           AND p.contract_id = m.contract_id
                           AND p.financial_year = m.financial_year
                       )
                   )
                   WHERE m.office_id = %s AND m.financial_year = %s AND m.month_name = %s
                     AND m.is_deleted = 0 AND p.office_id = %s AND p.is_deleted = 0""",
                (office_id, financial_year, month_name, office_id),
            )
            pcnt = cur.fetchone()["pcnt"]
            if pcnt > 0:
                raise HTTPException(
                    status_code=400,
                    detail=f"Cannot delete {month_name} ({financial_year}) because {pcnt} payment(s) are already recorded against bills of this month. Delete those payment entries first.",
                )

            now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            cur.execute(
                """UPDATE monthly_records
                   SET is_deleted = 1, deleted_by = %s, deleted_at = %s, delete_reason = %s
                   WHERE office_id = %s AND financial_year = %s AND month_name = %s AND is_deleted = 0""",
                (user["username"], now_str, f"Month deleted: {reason.strip()}", office_id, financial_year, month_name),
            )
            cur.execute(
                """UPDATE upload_batches
                   SET status = 'DELETED', deleted_by = %s, deleted_at = %s, delete_reason = %s
                   WHERE office_id = %s AND financial_year = %s AND month_name = %s AND status = 'ACTIVE'""",
                (user["username"], now_str, reason.strip(), office_id, financial_year, month_name),
            )
        log_audit(
            conn,
            "MONTH_DELETE",
            user,
            f"Deleted all {cnt} entries for {month_name} ({financial_year}). Reason: {reason.strip()}",
            office_id=office_id,
        )
        conn.commit()
    return {"message": f"Deleted all {cnt} entries for {month_name} ({financial_year}). You can now re-upload."}


@app.get("/api/records")
def list_records(
    financial_year: str,
    month_name: Optional[str] = None,
    search: Optional[str] = None,
    include_deleted: bool = False,
    user: dict = Depends(require_office_user),
):
    office_id = user["office_id"]
    if include_deleted and user.get("role") != "supervisor":
        include_deleted = False

    where = ["office_id = %s", "financial_year = %s"]
    params = [office_id, financial_year]

    if not include_deleted:
        where.append("is_deleted = 0")
    if month_name and month_name != "ALL":
        where.append("month_name = %s")
        params.append(month_name)
    if search and search.strip():
        where.append(
            "(customer_name ILIKE %s OR customer_id ILIKE %s OR contract_id ILIKE %s OR COALESCE(invoice_number, '') ILIKE %s)"
        )
        q = f"%{search.strip()}%"
        params.extend([q, q, q, q])

    where_sql = " AND ".join(where)
    with get_db_conn() as conn:
        with conn.cursor() as cur:
            cur.execute(f"SELECT COUNT(*) AS cnt FROM monthly_records WHERE {where_sql}", params)
            total_count = cur.fetchone()["cnt"]
            cur.execute(
                f"""
                SELECT id, batch_id, financial_year, month_name, customer_name, category,
                       customer_id, contract_id, account_type, invoice_number, articles, amount,
                       is_deleted, deleted_by, deleted_at, delete_reason
                FROM monthly_records
                WHERE {where_sql}
                ORDER BY month_order DESC, id DESC
                LIMIT 500
                """,
                params,
            )
            rows = [dict(r) for r in cur.fetchall()]
    return {"rows": rows, "total_count": total_count, "truncated": total_count > 500}


@app.post("/api/records/{record_id}/delete")
def delete_record(
    record_id: int,
    reason: str = Form(...),
    supervisor_password: str = Form(...),
    user: dict = Depends(require_supervisor),
):
    office_id = user["office_id"]
    if not reason.strip():
        raise HTTPException(status_code=400, detail="Deletion reason is required")
    with get_db_conn() as conn:
        verify_supervisor_password(conn, user["username"], office_id, supervisor_password)
        with conn.cursor() as cur:
            cur.execute(
                "SELECT * FROM monthly_records WHERE id = %s AND office_id = %s AND is_deleted = 0",
                (record_id, office_id),
            )
            rec = cur.fetchone()
            if not rec:
                raise HTTPException(status_code=404, detail="Billing entry not found for your office")

            cur.execute(
                """SELECT id FROM bnpl_payments
                   WHERE office_id = %s AND is_deleted = 0
                     AND (
                         record_id = %s
                         OR (
                             record_id IS NULL
                             AND COALESCE(TRIM(invoice_number), '') <> ''
                             AND UPPER(TRIM(invoice_number)) = UPPER(TRIM(COALESCE(%s, '')))
                             AND contract_id = %s
                             AND financial_year = %s
                         )
                     )
                   LIMIT 1""",
                (office_id, record_id, rec["invoice_number"], rec["contract_id"], rec["financial_year"]),
            )
            if cur.fetchone():
                raise HTTPException(
                    status_code=400,
                    detail="Cannot delete this bill because a BNPL payment is already recorded against it. Delete the payment entry first.",
                )

            now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            cur.execute(
                "UPDATE monthly_records SET is_deleted = 1, deleted_by = %s, deleted_at = %s, delete_reason = %s WHERE id = %s AND office_id = %s",
                (user["username"], now_str, reason.strip(), record_id, office_id),
            )
            cur.execute(
                """UPDATE upload_batches
                   SET row_count = GREATEST(row_count - 1, 0),
                       total_articles = GREATEST(total_articles - %s, 0),
                       total_amount = ROUND(GREATEST(total_amount - %s, 0)::NUMERIC, 2)::DOUBLE PRECISION
                   WHERE id = %s AND office_id = %s""",
                (rec["articles"], rec["amount"], rec["batch_id"], office_id),
            )
            cur.execute(
                "SELECT COUNT(*) AS rem FROM monthly_records WHERE batch_id = %s AND office_id = %s AND is_deleted = 0",
                (rec["batch_id"], office_id),
            )
            if cur.fetchone()["rem"] == 0:
                cur.execute(
                    """UPDATE upload_batches
                       SET status = 'DELETED', deleted_by = %s, deleted_at = %s, delete_reason = %s
                       WHERE id = %s AND office_id = %s AND status = 'ACTIVE'""",
                    (user["username"], now_str, f"All entries deleted ({reason.strip()})", rec["batch_id"], office_id),
                )
        inv_txt = rec["invoice_number"] or "N/A"
        log_audit(
            conn,
            "ENTRY_DELETE",
            user,
            f"Deleted Entry #{record_id} ({rec['customer_name']} | {rec['contract_id']} | Inv: {inv_txt} | {rec['month_name']} {rec['financial_year']} | Rs. {rec['amount']}). Reason: {reason.strip()}",
            office_id=office_id,
        )
        conn.commit()
    return {"message": f"Billing Entry ({rec['customer_name']}) deleted successfully."}


# ---------------- CUSTOMERS & BNPL PAYMENTS ----------------

@app.get("/api/customers")
def list_customers(account_type: Optional[str] = None, user: dict = Depends(require_office_user)):
    office_id = user["office_id"]
    with get_db_conn() as conn:
        if account_type:
            sql = """
            SELECT c.* FROM customers c
            WHERE c.office_id = %s
              AND (
                  c.account_type = %s
                  OR EXISTS (
                      SELECT 1 FROM monthly_records m
                      WHERE m.office_id = c.office_id
                        AND m.contract_id = c.contract_id
                        AND m.account_type = %s
                        AND m.is_deleted = 0
                  )
              )
            ORDER BY c.customer_name ASC, c.category ASC
            """
            params = [office_id, account_type, account_type]
        else:
            sql = "SELECT * FROM customers WHERE office_id = %s ORDER BY customer_name ASC, category ASC"
            params = [office_id]

        with conn.cursor() as cur:
            cur.execute(sql, params)
            return [dict(r) for r in cur.fetchall()]


def fetch_unpaid_bnpl_bills(conn, office_id: str, financial_year: str, contract_id: Optional[str] = None):
    where = [
        "m.office_id = %s",
        "m.is_deleted = 0",
        "m.financial_year = %s",
        "m.account_type = 'BNPL'",
    ]
    params = [office_id, financial_year]
    if contract_id:
        where.append("m.contract_id = %s")
        params.append(contract_id)

    sql = f"""
    SELECT m.id, m.financial_year, m.month_name, m.month_order,
           m.customer_id, m.customer_name, m.contract_id, m.category,
           COALESCE(TRIM(m.invoice_number), '') AS invoice_number,
           m.articles,
           ROUND(m.amount::NUMERIC, 2)::DOUBLE PRECISION AS billed_amount,
           ROUND(COALESCE(pay.paid_amount, 0)::NUMERIC, 2)::DOUBLE PRECISION AS paid_amount,
           ROUND((m.amount - COALESCE(pay.paid_amount, 0))::NUMERIC, 2)::DOUBLE PRECISION AS due_amount
    FROM monthly_records m
    LEFT JOIN LATERAL (
        SELECT COALESCE(SUM(p.amount), 0) AS paid_amount
        FROM bnpl_payments p
        WHERE p.office_id = m.office_id
          AND p.is_deleted = 0
          AND (
              p.record_id = m.id
              OR (
                  p.record_id IS NULL
                  AND COALESCE(TRIM(p.invoice_number), '') <> ''
                  AND UPPER(TRIM(p.invoice_number)) = UPPER(TRIM(COALESCE(m.invoice_number, '')))
                  AND p.contract_id = m.contract_id
                  AND p.financial_year = m.financial_year
              )
          )
    ) pay ON TRUE
    WHERE {' AND '.join(where)}
      AND (m.amount - COALESCE(pay.paid_amount, 0)) > 0.01
    ORDER BY m.customer_name ASC, m.month_order ASC, m.id ASC
    """
    with conn.cursor() as cur:
        cur.execute(sql, params)
        return [dict(r) for r in cur.fetchall()]


@app.get("/api/bnpl/unpaid-bills")
def get_unpaid_bnpl_bills(
    financial_year: str,
    contract_id: Optional[str] = None,
    user: dict = Depends(require_office_user),
):
    with get_db_conn() as conn:
        return fetch_unpaid_bnpl_bills(conn, user["office_id"], financial_year, contract_id)


@app.get("/api/payments")
def list_payments(
    financial_year: Optional[str] = None,
    contract_id: Optional[str] = None,
    user: dict = Depends(require_office_user),
):
    office_id = user["office_id"]
    sql = """
    SELECT p.*, m.month_name AS bill_month, m.amount AS billed_amount
    FROM bnpl_payments p
    LEFT JOIN monthly_records m ON p.record_id = m.id AND m.office_id = p.office_id
    WHERE p.office_id = %s AND p.is_deleted = 0
    """
    params = [office_id]
    if financial_year:
        sql += " AND p.financial_year = %s"
        params.append(financial_year)
    if contract_id:
        sql += " AND p.contract_id = %s"
        params.append(contract_id)
    sql += " ORDER BY p.payment_date DESC, p.id DESC"
    with get_db_conn() as conn:
        with conn.cursor() as cur:
            cur.execute(sql, params)
            return [dict(r) for r in cur.fetchall()]


@app.get("/api/payments/template")
def download_payments_template(
    financial_year: Optional[str] = None,
    user: dict = Depends(require_office_user),
):
    office_id = user["office_id"]
    office_name = user.get("office_name", office_id)
    fy = financial_year or current_fy_str()

    with get_db_conn() as conn:
        unpaid_bills = fetch_unpaid_bnpl_bills(conn, office_id, fy)
        with conn.cursor() as cur:
            cur.execute(
                """SELECT DISTINCT c.contract_id, c.customer_id, c.customer_name, c.category
                   FROM customers c
                   WHERE c.office_id = %s
                     AND (
                         c.account_type = 'BNPL'
                         OR EXISTS (
                             SELECT 1 FROM monthly_records m
                             WHERE m.office_id = c.office_id AND m.contract_id = c.contract_id
                               AND m.account_type = 'BNPL' AND m.is_deleted = 0
                         )
                     )
                   ORDER BY c.customer_name ASC""",
                (office_id,),
            )
            bnpl_custs = cur.fetchall()

    wb = Workbook()

    ws = wb.active
    ws.title = "BNPL Payments"
    headers = [
        ("Contract ID *", True),
        ("Customer Name (Optional)", False),
        ("Invoice No *", True),
        ("Payment Date (YYYY-MM-DD) *", True),
        ("Amount *", True),
        ("Payment Mode *", True),
        ("Reference No (Optional)", False),
        ("Remarks (Optional)", False),
    ]
    ws.append([h[0] for h in headers])
    req_fill = PatternFill(start_color="B91C1C", end_color="B91C1C", fill_type="solid")
    opt_fill = PatternFill(start_color="475569", end_color="475569", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    for col_idx, (_, is_req) in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = req_fill if is_req else opt_fill
        cell.font = header_font

    widths = [22, 30, 24, 28, 16, 20, 24, 28]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    dv = DataValidation(
        type="list",
        formula1='"NEFT/RTGS,Cheque,DD,Online/UPI,Cash,Adjustment"',
        allow_blank=False,
    )
    ws.add_data_validation(dv)
    dv.add("F2:F500")

    ws2 = wb.create_sheet("Pending BNPL Bills")
    ws2.append(["Contract ID", "Invoice No", "Customer Name", "Customer ID", "Month", "Billed Amount", "Already Paid", "Pending Balance", "Category"])
    slate_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    for col_idx in range(1, 10):
        cell = ws2.cell(row=1, column=col_idx)
        cell.fill = slate_fill
        cell.font = header_font
    for b in unpaid_bills:
        ws2.append([
            b["contract_id"], b["invoice_number"], b["customer_name"],
            b["customer_id"], b["month_name"], b["billed_amount"],
            b["paid_amount"], b["due_amount"], b["category"] or "",
        ])
    for i, w in enumerate([22, 24, 34, 18, 14, 16, 15, 16, 12], start=1):
        ws2.column_dimensions[get_column_letter(i)].width = w

    ws3 = wb.create_sheet("Active BNPL Customers")
    ws3.append(["Contract ID", "Customer ID", "Customer Name", "Category"])
    for col_idx in range(1, 5):
        cell = ws3.cell(row=1, column=col_idx)
        cell.fill = slate_fill
        cell.font = header_font
    for c in bnpl_custs:
        ws3.append([c["contract_id"], c["customer_id"], c["customer_name"], c["category"] or ""])
    for i, w in enumerate([22, 18, 36, 14], start=1):
        ws3.column_dimensions[get_column_letter(i)].width = w

    ws4 = wb.create_sheet("Instructions")
    instructions = [
        [f"BNPL Payments Bulk Upload Instructions — {office_name} (FY {fy})"],
        ["RED headers marked with * are MANDATORY: Contract ID *, Invoice No *, Payment Date *, Amount *, Payment Mode *."],
        ["SLATE headers marked (Optional) can be left blank."],
        ["1. Copy Contract ID * and Invoice No * directly from the 'Pending BNPL Bills' sheet into 'BNPL Payments' (Row 2 onwards)."],
        ["2. Part-payments are allowed up to the Pending Balance of that invoice. Once fully paid, any further payment is blocked."],
        ["3. Payment amount exceeding the Pending Balance of an invoice will be rejected."],
        ["4. Payment Date * formats supported: YYYY-MM-DD (e.g., 2026-12-16), DD-MM-YYYY, or DD/MM/YYYY."],
        ["5. Payment Mode * dropdown options: NEFT/RTGS, Cheque, DD, Online/UPI, Cash, Adjustment."],
        ["6. Do not rename or delete Row 1 headers in 'BNPL Payments'."],
    ]
    for row in instructions:
        ws4.append(row)
    ws4.cell(row=1, column=1).font = Font(bold=True, size=12)
    ws4.cell(row=2, column=1).font = Font(bold=True, color="B91C1C")
    ws4.column_dimensions["A"].width = 105

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    safe_oid = re.sub(r"[^A-Za-z0-9_-]", "", office_id)
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename=BNPL_Payments_Template_{safe_oid}_{fy}.xlsx"},
    )


@app.post("/api/payments/upload")
def upload_payments_excel(
    financial_year: str = Form(...),
    file: UploadFile = File(...),
    user: dict = Depends(require_office_user),
):
    office_id = user["office_id"]
    fname = file.filename or "payments.xlsx"
    if not fname.lower().endswith((".xlsx", ".xlsm")):
        raise HTTPException(status_code=400, detail="Please upload an .xlsx or .xlsm Excel file")

    content = file.file.read()
    try:
        wb = load_workbook(io.BytesIO(content), data_only=True)
    except Exception as e:
        raise HTTPException(status_code=400, detail=f"Could not read Excel file: {e}")
    finally:
        del content

    ws = wb["BNPL Payments"] if "BNPL Payments" in wb.sheetnames else wb.active

    col_map = {}
    for c_idx in range(1, min(ws.max_column + 1, 20)):
        h = to_clean_str(ws.cell(row=1, column=c_idx).value).lower()
        if "contract" in h:
            col_map["contract_id"] = c_idx
        elif "invoice" in h:
            col_map["invoice_number"] = c_idx
        elif "date" in h:
            col_map["payment_date"] = c_idx
        elif "amount" in h:
            col_map["amount"] = c_idx
        elif "mode" in h:
            col_map["payment_mode"] = c_idx
        elif "ref" in h or "utr" in h or "cheque" in h:
            col_map["reference_no"] = c_idx
        elif "remark" in h:
            col_map["remarks"] = c_idx

    defaults = {
        "contract_id": 1,
        "invoice_number": 3,
        "payment_date": 4,
        "amount": 5,
        "payment_mode": 6,
        "reference_no": 7,
        "remarks": 8,
    }
    for k, idx in defaults.items():
        col_map.setdefault(k, idx)

    with get_db_conn() as conn:
        with conn.cursor() as cur:
            cur.execute("SELECT contract_id, customer_id, customer_name FROM customers WHERE office_id = %s", (office_id,))
            cust_map = {row["contract_id"]: row for row in cur.fetchall()}

            cur.execute(
                """SELECT id, contract_id, customer_id, customer_name, month_name,
                          COALESCE(TRIM(invoice_number), '') AS invoice_number,
                          account_type, amount
                   FROM monthly_records
                   WHERE office_id = %s AND financial_year = %s AND is_deleted = 0 FOR UPDATE""",
                (office_id, financial_year),
            )
            bill_map = {}
            for b in cur.fetchall():
                inv_norm = b["invoice_number"].strip().upper()
                if inv_norm:
                    bill_map.setdefault((b["contract_id"], inv_norm), []).append(b)

            cur.execute(
                """SELECT record_id, contract_id, COALESCE(TRIM(invoice_number), '') AS invoice_number, amount
                   FROM bnpl_payments
                   WHERE office_id = %s AND financial_year = %s AND is_deleted = 0""",
                (office_id, financial_year),
            )
            db_paid_by_record = {}
            db_paid_by_legacy_inv = {}
            for p in cur.fetchall():
                if p["record_id"] is not None:
                    db_paid_by_record[p["record_id"]] = db_paid_by_record.get(p["record_id"], 0.0) + float(p["amount"] or 0)
                else:
                    inv_norm = p["invoice_number"].strip().upper()
                    if inv_norm:
                        k = (p["contract_id"], inv_norm)
                        db_paid_by_legacy_inv[k] = db_paid_by_legacy_inv.get(k, 0.0) + float(p["amount"] or 0)

        errors = []
        valid_rows = []
        excel_paid_by_record = {}
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        for r in range(2, ws.max_row + 1):
            contract_id = to_clean_str(ws.cell(row=r, column=col_map["contract_id"]).value)
            inv_no = to_clean_str(ws.cell(row=r, column=col_map["invoice_number"]).value)
            raw_date = ws.cell(row=r, column=col_map["payment_date"]).value
            raw_amount = ws.cell(row=r, column=col_map["amount"]).value
            raw_mode = to_clean_str(ws.cell(row=r, column=col_map["payment_mode"]).value)
            ref_no = to_clean_str(ws.cell(row=r, column=col_map["reference_no"]).value)
            remarks = to_clean_str(ws.cell(row=r, column=col_map["remarks"]).value)

            if not contract_id and not inv_no and (raw_date is None or raw_date == "") and to_float(raw_amount) == 0:
                continue

            row_errs = []
            if not contract_id:
                row_errs.append("Contract ID is missing")
            elif contract_id not in cust_map:
                row_errs.append(f"Contract ID '{contract_id}' not found in customers")

            parsed_date = parse_excel_date(raw_date)
            if not parsed_date:
                row_errs.append(f"Invalid Payment Date '{raw_date}' (use YYYY-MM-DD or DD-MM-YYYY)")

            amount = round(to_float(raw_amount), 2)
            if amount <= 0:
                row_errs.append("Amount must be greater than 0")

            matched_bill = None
            inv_norm = inv_no.strip().upper()
            if not inv_norm:
                row_errs.append("Invoice No is mandatory")
            elif contract_id:
                candidates = bill_map.get((contract_id, inv_norm), [])
                if not candidates:
                    row_errs.append(f"Invoice '{inv_no}' not found for Contract '{contract_id}' in FY {financial_year}")
                else:
                    bnpl_candidates = [b for b in candidates if (b["account_type"] or "") == "BNPL"]
                    if not bnpl_candidates:
                        row_errs.append(f"Invoice '{inv_no}' is not a BNPL bill")
                    else:
                        def bill_remaining(b):
                            paid_db = db_paid_by_record.get(b["id"], 0.0) + db_paid_by_legacy_inv.get((contract_id, inv_norm), 0.0)
                            paid_ex = excel_paid_by_record.get(b["id"], 0.0)
                            return round(float(b["amount"]) - (paid_db + paid_ex), 2)

                        unpaid_cands = [b for b in bnpl_candidates if bill_remaining(b) > 0.01]
                        if not unpaid_cands:
                            row_errs.append(f"Invoice '{inv_no}' is already fully paid (duplicate payment not allowed)")
                        else:
                            matched_bill = unpaid_cands[0]
                            rem = bill_remaining(matched_bill)
                            if amount > 0 and amount > rem + 0.01:
                                row_errs.append(f"Amount Rs. {amount} exceeds remaining balance Rs. {rem} for Invoice '{inv_no}' (Billed: Rs. {round(matched_bill['amount'], 2)})")

            mode = VALID_PAYMENT_MODES.get(raw_mode.lower(), raw_mode or "NEFT/RTGS")

            if row_errs:
                errors.append(f"Row {r}: " + "; ".join(row_errs))
            else:
                excel_paid_by_record[matched_bill["id"]] = excel_paid_by_record.get(matched_bill["id"], 0.0) + amount
                cust = cust_map[contract_id]
                valid_rows.append((
                    office_id,
                    financial_year,
                    cust["customer_id"],
                    contract_id,
                    cust["customer_name"],
                    matched_bill["id"],
                    matched_bill["invoice_number"],
                    parsed_date,
                    amount,
                    mode,
                    ref_no,
                    remarks,
                    user["username"],
                    now_str,
                ))

        wb.close()

        if errors:
            preview = "\n".join(errors[:15])
            if len(errors) > 15:
                preview += f"\n...and {len(errors) - 15} more error(s)."
            raise HTTPException(status_code=400, detail=f"Excel rejected (no rows saved). Fix these errors:\n{preview}")

        if not valid_rows:
            raise HTTPException(status_code=400, detail="No valid payment rows found in the uploaded Excel file.")

        total_amount = round(sum(row[8] for row in valid_rows), 2)
        with conn.cursor() as cur:
            execute_values(
                cur,
                """INSERT INTO bnpl_payments
                   (office_id, financial_year, customer_id, contract_id, customer_name, record_id, invoice_number,
                    payment_date, amount, payment_mode, reference_no, remarks, entered_by, created_at)
                   VALUES %s""",
                valid_rows,
                page_size=200,
            )

        log_audit(
            conn,
            "BNPL_PAYMENT_BULK_UPLOAD",
            user,
            f"Uploaded {len(valid_rows)} BNPL payments via Excel ({fname}) | FY {financial_year} | Total Rs. {total_amount}",
            office_id=office_id,
        )
        conn.commit()

    return {
        "message": f"Successfully uploaded {len(valid_rows)} BNPL payments (Total: Rs. {total_amount})",
        "count": len(valid_rows),
        "total_amount": total_amount,
    }


@app.post("/api/payments")
def add_payment(
    financial_year: str = Form(...),
    contract_id: str = Form(...),
    record_id: int = Form(...),
    payment_date: str = Form(...),
    amount: float = Form(...),
    payment_mode: str = Form(...),
    reference_no: str = Form(""),
    remarks: str = Form(""),
    user: dict = Depends(require_office_user),
):
    office_id = user["office_id"]
    amount = round(amount, 2)
    if amount <= 0:
        raise HTTPException(status_code=400, detail="Payment amount must be greater than 0")

    with get_db_conn() as conn:
        with conn.cursor() as cur:
            cur.execute(
                "SELECT * FROM customers WHERE office_id = %s AND contract_id = %s",
                (office_id, contract_id),
            )
            cust = cur.fetchone()
            if not cust:
                raise HTTPException(status_code=404, detail="Contract ID not found for your office")

            cur.execute(
                """SELECT * FROM monthly_records
                   WHERE id = %s AND office_id = %s AND contract_id = %s
                     AND financial_year = %s AND is_deleted = 0
                   FOR UPDATE""",
                (record_id, office_id, contract_id, financial_year),
            )
            rec = cur.fetchone()
            if not rec:
                raise HTTPException(status_code=404, detail="Selected bill/invoice was not found for this contract & FY")
            if (rec["account_type"] or "") != "BNPL":
                raise HTTPException(status_code=400, detail="Selected bill is not a BNPL bill")

            inv_no = (rec["invoice_number"] or "").strip()

            cur.execute(
                """SELECT COALESCE(SUM(amount), 0) AS already_paid
                   FROM bnpl_payments
                   WHERE office_id = %s AND is_deleted = 0
                     AND (
                         record_id = %s
                         OR (
                             record_id IS NULL
                             AND COALESCE(TRIM(invoice_number), '') <> ''
                             AND UPPER(TRIM(invoice_number)) = UPPER(TRIM(%s))
                             AND contract_id = %s
                             AND financial_year = %s
                         )
                     )""",
                (office_id, record_id, inv_no, contract_id, financial_year),
            )
            already_paid = round(float(cur.fetchone()["already_paid"] or 0), 2)
            billed_amt = round(float(rec["amount"] or 0), 2)
            remaining = round(billed_amt - already_paid, 2)

            if remaining <= 0.01:
                raise HTTPException(
                    status_code=409,
                    detail=f"Invoice '{inv_no or rec['month_name']}' is already fully paid (Billed: Rs. {billed_amt}, Paid: Rs. {already_paid}). Further payment is not allowed.",
                )

            if amount > remaining + 0.01:
                raise HTTPException(
                    status_code=400,
                    detail=f"Payment amount (Rs. {amount}) exceeds remaining balance (Rs. {remaining}) for Invoice '{inv_no or rec['month_name']}' (Billed: Rs. {billed_amt}, Already Paid: Rs. {already_paid}).",
                )

            now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            cur.execute(
                """INSERT INTO bnpl_payments
                   (office_id, financial_year, customer_id, contract_id, customer_name, record_id, invoice_number,
                    payment_date, amount, payment_mode, reference_no, remarks, entered_by, created_at)
                   VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)""",
                (
                    office_id, financial_year, cust["customer_id"], contract_id, cust["customer_name"],
                    record_id, inv_no, payment_date, amount, payment_mode,
                    reference_no.strip(), remarks.strip(), user["username"], now_str,
                ),
            )
        new_rem = round(remaining - amount, 2)
        status_txt = "FULL PAID" if new_rem <= 0.01 else f"PARTIAL (Remaining Due: Rs. {new_rem})"
        log_audit(
            conn,
            "BNPL_PAYMENT",
            user,
            f"Payment Rs. {amount} for {cust['customer_name']} ({contract_id}) | Inv: {inv_no or record_id} ({rec['month_name']}) | {status_txt} | FY {financial_year} | Mode: {payment_mode} | Ref: {reference_no}",
            office_id=office_id,
        )
        conn.commit()
    return {"message": f"Payment Rs. {amount} saved for Invoice {inv_no or rec['month_name']} ({status_txt})."}


@app.post("/api/payments/{payment_id}/delete")
def delete_payment(
    payment_id: int,
    supervisor_password: str = Form(...),
    user: dict = Depends(require_supervisor),
):
    office_id = user["office_id"]
    with get_db_conn() as conn:
        verify_supervisor_password(conn, user["username"], office_id, supervisor_password)
        with conn.cursor() as cur:
            cur.execute(
                "SELECT * FROM bnpl_payments WHERE id = %s AND office_id = %s AND is_deleted = 0",
                (payment_id, office_id),
            )
            pay = cur.fetchone()
            if not pay:
                raise HTTPException(status_code=404, detail="Payment record not found for your office")
            now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            cur.execute(
                """UPDATE bnpl_payments
                   SET is_deleted = 1, deleted_by = %s, deleted_at = %s, delete_reason = 'Deleted by supervisor'
                   WHERE id = %s AND office_id = %s AND is_deleted = 0""",
                (user["username"], now_str, payment_id, office_id),
            )
        log_audit(
            conn,
            "BNPL_PAYMENT_DELETE",
            user,
            f"Deleted payment #{payment_id} ({pay['customer_name']} | {pay['contract_id']} | Inv: {pay['invoice_number'] or 'N/A'} | Rs. {pay['amount']})",
            office_id=office_id,
        )
        conn.commit()
    return {"message": "Payment entry deleted. Bill balance has been restored."}


# ---------------- BNPL INVOICE-WISE PAYMENT REPORT ----------------

def compute_bnpl_invoice_report(
    conn,
    office_id: str,
    financial_year: str,
    month_name: Optional[str] = None,
    status: str = "ALL",
    search: Optional[str] = None,
):
    where = [
        "m.office_id = %s",
        "m.is_deleted = 0",
        "m.financial_year = %s",
        "m.account_type = 'BNPL'",
    ]
    params = [office_id, financial_year]

    if month_name and month_name != "ALL":
        where.append("m.month_name = %s")
        params.append(month_name)
    if search and search.strip():
        where.append(
            "(m.customer_name ILIKE %s OR m.customer_id ILIKE %s OR m.contract_id ILIKE %s OR COALESCE(m.invoice_number, '') ILIKE %s)"
        )
        q = f"%{search.strip()}%"
        params.extend([q, q, q, q])

    sql = f"""
    SELECT
        m.id AS record_id,
        m.month_name,
        m.month_order,
        m.customer_name,
        m.customer_id,
        m.contract_id,
        m.category,
        COALESCE(TRIM(m.invoice_number), '') AS invoice_number,
        m.articles,
        ROUND(m.amount::NUMERIC, 2)::DOUBLE PRECISION AS billed_amount,
        CASE
            WHEN COALESCE(pay.paid_amount, 0) <= 0.009 THEN 'UNPAID'
            WHEN (m.amount - COALESCE(pay.paid_amount, 0)) > 0.01 THEN 'PARTIAL'
            ELSE 'PAID'
        END AS payment_status,
        ROUND(COALESCE(pay.paid_amount, 0)::NUMERIC, 2)::DOUBLE PRECISION AS paid_amount,
        ROUND((m.amount - COALESCE(pay.paid_amount, 0))::NUMERIC, 2)::DOUBLE PRECISION AS balance_amount,
        COALESCE(pay.payment_date, '') AS payment_date,
        COALESCE(pay.payment_mode, '') AS payment_mode,
        COALESCE(pay.reference_no, '') AS reference_no,
        COALESCE(pay.remarks, '') AS remarks
    FROM monthly_records m
    LEFT JOIN LATERAL (
        SELECT
            COALESCE(SUM(p.amount), 0) AS paid_amount,
            STRING_AGG(p.payment_date, ', ' ORDER BY p.payment_date ASC, p.id ASC) AS payment_date,
            STRING_AGG(DISTINCT NULLIF(TRIM(p.payment_mode), ''), ', ') AS payment_mode,
            STRING_AGG(NULLIF(TRIM(p.reference_no), ''), ', ' ORDER BY p.payment_date ASC, p.id ASC) AS reference_no,
            STRING_AGG(NULLIF(TRIM(p.remarks), ''), '; ' ORDER BY p.payment_date ASC, p.id ASC) AS remarks
        FROM bnpl_payments p
        WHERE p.office_id = m.office_id
          AND p.is_deleted = 0
          AND (
              p.record_id = m.id
              OR (
                  p.record_id IS NULL
                  AND COALESCE(TRIM(p.invoice_number), '') <> ''
                  AND UPPER(TRIM(p.invoice_number)) = UPPER(TRIM(COALESCE(m.invoice_number, '')))
                  AND p.contract_id = m.contract_id
                  AND p.financial_year = m.financial_year
              )
          )
    ) pay ON TRUE
    WHERE {' AND '.join(where)}
    ORDER BY m.month_order ASC, m.customer_name ASC, m.id ASC
    """
    with conn.cursor() as cur:
        cur.execute(sql, params)
        rows = [dict(r) for r in cur.fetchall()]

    if status == "PENDING":
        rows = [r for r in rows if r["payment_status"] in ("UNPAID", "PARTIAL")]
    elif status in ("PAID", "PARTIAL", "UNPAID"):
        rows = [r for r in rows if r["payment_status"] == status]

    return rows


@app.get("/api/reports/bnpl-invoices")
def get_bnpl_invoice_report(
    financial_year: str,
    month_name: Optional[str] = "ALL",
    status: str = "ALL",
    search: Optional[str] = None,
    user: dict = Depends(require_office_user),
):
    with get_db_conn() as conn:
        rows = compute_bnpl_invoice_report(conn, user["office_id"], financial_year, month_name, status, search)

    paid_count = sum(1 for r in rows if r["payment_status"] == "PAID")
    partial_count = sum(1 for r in rows if r["payment_status"] == "PARTIAL")
    unpaid_count = sum(1 for r in rows if r["payment_status"] == "UNPAID")
    summary = {
        "total_bills": len(rows),
        "paid_bills": paid_count,
        "partial_bills": partial_count,
        "unpaid_bills": unpaid_count,
        "total_billed": round(sum(r["billed_amount"] for r in rows), 2),
        "total_paid": round(sum(r["paid_amount"] for r in rows), 2),
        "total_balance": round(sum(r["balance_amount"] for r in rows), 2),
    }
    return {"summary": summary, "rows": rows}


@app.get("/api/reports/bnpl-invoices/export")
def export_bnpl_invoice_report(
    financial_year: str,
    month_name: Optional[str] = "ALL",
    status: str = "ALL",
    search: Optional[str] = None,
    user: dict = Depends(require_office_user),
):
    with get_db_conn() as conn:
        rows = compute_bnpl_invoice_report(conn, user["office_id"], financial_year, month_name, status, search)

    wb = Workbook()
    ws = wb.active
    ws.title = "BNPL Invoice Payment Status"
    headers = [
        "Month", "Customer Name", "Customer ID", "Contract ID", "Category",
        "Invoice No.", "Articles", "Billed Amount (Rs.)", "Status",
        "Payment Date(s)", "Paid Amount (Rs.)", "Balance Due (Rs.)",
        "Payment Mode(s)", "Reference / UTR No.", "Remarks",
    ]
    ws.append(headers)
    header_fill = PatternFill(start_color="B91C1C", end_color="B91C1C", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    for c_i in range(1, len(headers) + 1):
        ws.cell(row=1, column=c_i).fill = header_fill
        ws.cell(row=1, column=c_i).font = header_font

    for r in rows:
        ws.append([
            r["month_name"], r["customer_name"], r["customer_id"], r["contract_id"],
            r["category"] or "", r["invoice_number"], r["articles"], r["billed_amount"],
            r["payment_status"], r["payment_date"], r["paid_amount"], r["balance_amount"],
            r["payment_mode"], r["reference_no"], r["remarks"],
        ])

    ws.append([
        "GRAND TOTAL", "", "", "", "", "",
        sum(r["articles"] for r in rows),
        round(sum(r["billed_amount"] for r in rows), 2),
        f"Paid: {sum(1 for r in rows if r['payment_status'] == 'PAID')} | Partial: {sum(1 for r in rows if r['payment_status'] == 'PARTIAL')} | Unpaid: {sum(1 for r in rows if r['payment_status'] == 'UNPAID')}",
        "",
        round(sum(r["paid_amount"] for r in rows), 2),
        round(sum(r["balance_amount"] for r in rows), 2),
        "", "", "",
    ])
    for c_i in range(1, len(headers) + 1):
        ws.cell(row=ws.max_row, column=c_i).font = Font(bold=True)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    filename = f"BNPL_Invoice_Payment_Report_{financial_year}_{month_name or 'ALL'}_{status}.xlsx"
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename={filename}"},
    )


# ---------------- FY DUES REPORT (OFFICE ISOLATED) ----------------

def compute_dues_data(
    conn,
    office_id: str,
    financial_year: str,
    up_to_month: str = "March",
    up_to_payment_date: Optional[str] = None,
    account_type: str = "BNPL",
    group_by: str = "contract",
    only_dues: bool = False,
):
    max_order = MONTH_ORDER.get(up_to_month, 12)
    pay_date_filter = ""
    pay_params = [office_id, financial_year]
    if up_to_payment_date:
        pay_date_filter = " AND payment_date <= %s"
        pay_params.append(up_to_payment_date)

    bill_type_filter = ""
    bill_params = [office_id, financial_year, max_order]
    if account_type and account_type != "ALL":
        bill_type_filter = " AND account_type = %s"
        bill_params.append(account_type)

    if account_type == "ALL":
        outer_filter = ""
        outer_params = []
        paid_expr_cust = "COALESCE(MAX(p.total_paid), 0)"
        paid_expr_cont = "COALESCE(p.total_paid, 0)"
    elif account_type == "BNPL":
        outer_filter = " AND (c.account_type = %s OR COALESCE(b.total_billed, 0) > 0 OR COALESCE(p.total_paid, 0) > 0)"
        outer_params = [account_type]
        paid_expr_cust = "COALESCE(MAX(p.total_paid), 0)"
        paid_expr_cont = "COALESCE(p.total_paid, 0)"
    else:
        outer_filter = " AND (c.account_type = %s OR COALESCE(b.total_billed, 0) > 0)"
        outer_params = [account_type]
        paid_expr_cust = "0::DOUBLE PRECISION"
        paid_expr_cont = "0::DOUBLE PRECISION"

    if group_by == "customer":
        outer_filter_cust = outer_filter.replace("COALESCE(b.total_billed, 0)", "COALESCE(b_agg.total_billed, 0)").replace("COALESCE(p.total_paid, 0)", "COALESCE(p_agg.total_paid, 0)")
        sql = f"""
        SELECT
            c.customer_id,
            MAX(c.customer_name) AS customer_name,
            STRING_AGG(DISTINCT c.contract_id, ',') AS contract_id,
            STRING_AGG(DISTINCT c.category, ',') AS category,
            CASE WHEN %s <> 'ALL' THEN %s ELSE STRING_AGG(DISTINCT c.account_type, ',') END AS account_type,
            COALESCE(MAX(b_agg.total_articles), 0) AS total_articles,
            COALESCE(MAX(b_agg.total_billed), 0) AS total_billed,
            {paid_expr_cust.replace('p.total_paid', 'p_agg.total_paid')} AS total_paid,
            ROUND((COALESCE(MAX(b_agg.total_billed), 0) - {paid_expr_cust.replace('p.total_paid', 'p_agg.total_paid')})::NUMERIC, 2)::DOUBLE PRECISION AS dues
        FROM customers c
        LEFT JOIN (
            SELECT customer_id, SUM(articles) AS total_articles, SUM(amount) AS total_billed
            FROM monthly_records
            WHERE office_id = %s AND is_deleted = 0 AND financial_year = %s AND month_order <= %s {bill_type_filter}
            GROUP BY customer_id
        ) b_agg ON c.customer_id = b_agg.customer_id
        LEFT JOIN (
            SELECT customer_id, SUM(amount) AS total_paid
            FROM bnpl_payments
            WHERE office_id = %s AND is_deleted = 0 AND financial_year = %s {pay_date_filter}
            GROUP BY customer_id
        ) p_agg ON c.customer_id = p_agg.customer_id
        WHERE c.office_id = %s
        GROUP BY c.customer_id
        HAVING 1=1 {outer_filter_cust.replace('c.account_type = %s', 'BOOL_OR(c.account_type = %s)').replace('COALESCE(b_agg.total_billed, 0)', 'COALESCE(MAX(b_agg.total_billed), 0)').replace('COALESCE(p_agg.total_paid, 0)', 'COALESCE(MAX(p_agg.total_paid), 0)')}
        ORDER BY dues DESC, customer_name ASC
        """
        params = [account_type, account_type] + bill_params + pay_params + [office_id] + outer_params
    else:
        sql = f"""
        SELECT
            c.customer_id,
            c.customer_name,
            c.contract_id,
            c.category,
            CASE WHEN %s <> 'ALL' THEN %s ELSE c.account_type END AS account_type,
            COALESCE(b.total_articles, 0) AS total_articles,
            COALESCE(b.total_billed, 0) AS total_billed,
            {paid_expr_cont} AS total_paid,
            ROUND((COALESCE(b.total_billed, 0) - {paid_expr_cont})::NUMERIC, 2)::DOUBLE PRECISION AS dues
        FROM customers c
        LEFT JOIN (
            SELECT contract_id, SUM(articles) AS total_articles, SUM(amount) AS total_billed
            FROM monthly_records
            WHERE office_id = %s AND is_deleted = 0 AND financial_year = %s AND month_order <= %s {bill_type_filter}
            GROUP BY contract_id
        ) b ON c.contract_id = b.contract_id
        LEFT JOIN (
            SELECT contract_id, SUM(amount) AS total_paid
            FROM bnpl_payments
            WHERE office_id = %s AND is_deleted = 0 AND financial_year = %s {pay_date_filter}
            GROUP BY contract_id
        ) p ON c.contract_id = p.contract_id
        WHERE c.office_id = %s {outer_filter}
        ORDER BY dues DESC, c.customer_name ASC
        """
        params = [account_type, account_type] + bill_params + pay_params + [office_id] + outer_params

    with conn.cursor() as cur:
        cur.execute(sql, params)
        rows = [dict(r) for r in cur.fetchall()]
    if only_dues:
        rows = [r for r in rows if abs(r["dues"]) > 0.01]
    return rows


@app.get("/api/reports/dues")
def get_dues_report(
    financial_year: str,
    up_to_month: str = "March",
    up_to_payment_date: Optional[str] = None,
    account_type: str = "BNPL",
    group_by: str = "contract",
    only_dues: bool = False,
    user: dict = Depends(require_office_user),
):
    with get_db_conn() as conn:
        rows = compute_dues_data(
            conn, user["office_id"], financial_year, up_to_month, up_to_payment_date, account_type, group_by, only_dues
        )
    summary = {
        "total_billed": round(sum(r["total_billed"] for r in rows), 2),
        "total_paid": round(sum(r["total_paid"] for r in rows), 2),
        "total_dues": round(sum(r["dues"] for r in rows), 2),
        "count": len(rows),
    }
    return {"summary": summary, "rows": rows}


@app.get("/api/reports/dues/export")
def export_dues_report(
    financial_year: str,
    up_to_month: str = "March",
    up_to_payment_date: Optional[str] = None,
    account_type: str = "BNPL",
    group_by: str = "contract",
    only_dues: bool = False,
    user: dict = Depends(require_office_user),
):
    with get_db_conn() as conn:
        rows = compute_dues_data(
            conn, user["office_id"], financial_year, up_to_month, up_to_payment_date, account_type, group_by, only_dues
        )

    wb = Workbook()
    ws = wb.active
    ws.title = "FY Dues Report"
    headers = ["Customer Name", "Customer ID", "Contract ID", "Category", "Type", "Articles", "Total Billed", "Total Paid", "Outstanding Dues"]
    ws.append(headers)
    for r in rows:
        ws.append([
            r["customer_name"], r["customer_id"], r["contract_id"], r["category"],
            r["account_type"], r["total_articles"], r["total_billed"], r["total_paid"], r["dues"]
        ])

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    filename = f"Dues_Report_{financial_year}_upto_{up_to_month}.xlsx"
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename={filename}"},
    )


# ---------------- CUSTOM REPORT BUILDER ----------------

def compute_custom_report(
    conn,
    office_id: str,
    financial_year: str,
    months: Optional[str] = None,
    category: Optional[str] = None,
    account_type: Optional[str] = None,
    customer_query: Optional[str] = None,
    mail_type: Optional[str] = None,
    group_by: str = "customer",
    only_billed: bool = False,
):
    where = ["office_id = %s", "is_deleted = 0", "financial_year = %s"]
    params = [office_id, financial_year]

    if months:
        m_list = [m.strip() for m in months.split(",") if m.strip()]
        if m_list:
            placeholders = ",".join(["%s"] * len(m_list))
            where.append(f"month_name IN ({placeholders})")
            params.extend(m_list)
    if category and category != "ALL":
        where.append("category = %s")
        params.append(category)
    if account_type and account_type != "ALL":
        where.append("account_type = %s")
        params.append(account_type)
    if customer_query:
        where.append("(customer_name ILIKE %s OR customer_id ILIKE %s OR contract_id ILIKE %s OR COALESCE(invoice_number, '') ILIKE %s)")
        q = f"%{customer_query.strip()}%"
        params.extend([q, q, q, q])
    if mail_type and mail_type in MAIL_TYPE_LABELS:
        where.append(f"{mail_type} > 0")
    if only_billed:
        where.append("(articles <> 0 OR amount <> 0)")

    where_sql = " AND ".join(where)

    if group_by == "mail_type":
        select_parts = []
        for col, label in MAIL_TYPE_LABELS.items():
            if mail_type and mail_type != "ALL" and col != mail_type:
                continue
            select_parts.append(
                f"SELECT month_order, MAX(month_name) AS month_name, "
                f"'{label}' AS group_label, '{col}' AS group_key, "
                f"COUNT(CASE WHEN {col} > 0 THEN 1 END) AS bill_count, "
                f"COALESCE(ROUND(SUM({col})::NUMERIC, 2), 0)::DOUBLE PRECISION AS revenue "
                f"FROM monthly_records WHERE {where_sql} "
                f"GROUP BY month_order"
            )
        if not select_parts:
            return []
        sql = " UNION ALL ".join(select_parts)
        with conn.cursor() as cur:
            cur.execute(sql, params * len(select_parts))
            rows = [dict(r) for r in cur.fetchall()]
        if only_billed:
            rows = [r for r in rows if abs(r["revenue"] or 0) > 0.01]
        rows.sort(key=lambda x: (x.get("month_order") or 0, -(x.get("revenue") or 0)))
        return rows

    group_map = {
        "customer": (
            "customer_id, month_order",
            "customer_id || '_' || month_order::TEXT",
            "MAX(customer_name) || ' — ' || MAX(month_name)",
            "month_order ASC, total_amount DESC",
        ),
        "contract": (
            "contract_id, month_order",
            "contract_id || '_' || month_order::TEXT",
            "MAX(customer_name) || ' (' || contract_id || ') — ' || MAX(month_name)",
            "month_order ASC, total_amount DESC",
        ),
        "month": (
            "month_order",
            "month_order::TEXT",
            "MAX(month_name)",
            "month_order ASC",
        ),
    }
    g_by, g_key, g_label, order_by = group_map.get(group_by, group_map["customer"])

    if group_by == "month":
        identity_cols = """
            '' AS customer_name,
            '' AS category,
            '' AS customer_id,
            '' AS contract_id,
            '' AS account_type,
            '' AS invoice_number,
        """
    else:
        identity_cols = """
            MAX(customer_name) AS customer_name,
            COALESCE(STRING_AGG(DISTINCT NULLIF(TRIM(category), ''), ', '), '') AS category,
            COALESCE(STRING_AGG(DISTINCT NULLIF(TRIM(customer_id), ''), ', '), '') AS customer_id,
            COALESCE(STRING_AGG(DISTINCT NULLIF(TRIM(contract_id), ''), ', '), '') AS contract_id,
            COALESCE(STRING_AGG(DISTINCT NULLIF(TRIM(account_type), ''), ', '), '') AS account_type,
            COALESCE(STRING_AGG(DISTINCT NULLIF(TRIM(invoice_number), ''), ', '), '') AS invoice_number,
        """

    mail_sums = ", ".join([f"COALESCE(ROUND(SUM({c})::NUMERIC, 2), 0)::DOUBLE PRECISION AS {c}" for c in MAIL_TYPE_LABELS.keys()])
    sql = f"""
    SELECT
        {g_key} AS group_key,
        {g_label} AS group_label,
        MAX(month_name) AS month_name,
        {identity_cols}
        COUNT(CASE
            WHEN UPPER(TRIM(COALESCE(invoice_number, ''))) NOT IN ('', '-', '0', 'NA', 'N/A', 'NIL', 'NONE')
            THEN 1
        END) AS invoice_count,
        COALESCE(SUM(articles), 0) AS articles,
        COALESCE(ROUND(SUM(amount)::NUMERIC, 2), 0)::DOUBLE PRECISION AS total_amount,
        COALESCE(ROUND(SUM(base_tariff)::NUMERIC, 2), 0)::DOUBLE PRECISION AS base_tariff,
        COALESCE(ROUND(SUM(cgst)::NUMERIC, 2), 0)::DOUBLE PRECISION AS cgst,
        COALESCE(ROUND(SUM(sgst)::NUMERIC, 2), 0)::DOUBLE PRECISION AS sgst,
        COALESCE(ROUND(SUM(igst)::NUMERIC, 2), 0)::DOUBLE PRECISION AS igst,
        COALESCE(ROUND(SUM(cgst + sgst + igst)::NUMERIC, 2), 0)::DOUBLE PRECISION AS total_gst,
        COALESCE(ROUND(SUM(disc_business_parcel)::NUMERIC, 2), 0)::DOUBLE PRECISION AS disc_business_parcel,
        COALESCE(ROUND(SUM(disc_sp_inland_doc)::NUMERIC, 2), 0)::DOUBLE PRECISION AS disc_sp_inland_doc,
        COALESCE(ROUND(SUM(disc_sp_inland_parcel)::NUMERIC, 2), 0)::DOUBLE PRECISION AS disc_sp_inland_parcel,
        COALESCE(ROUND(SUM(disc_business_parcel + disc_sp_inland_doc + disc_sp_inland_parcel)::NUMERIC, 2), 0)::DOUBLE PRECISION AS total_discount,
        {mail_sums}
    FROM monthly_records
    WHERE {where_sql}
    GROUP BY {g_by}
    ORDER BY {order_by}
    """
    with conn.cursor() as cur:
        cur.execute(sql, params)
        return [dict(r) for r in cur.fetchall()]


@app.get("/api/reports/custom")
def get_custom_report(
    financial_year: str,
    months: Optional[str] = None,
    category: Optional[str] = None,
    account_type: Optional[str] = None,
    customer_query: Optional[str] = None,
    mail_type: Optional[str] = None,
    group_by: str = "customer",
    only_billed: bool = False,
    user: dict = Depends(require_office_user),
):
    with get_db_conn() as conn:
        rows = compute_custom_report(
            conn, user["office_id"], financial_year, months, category, account_type, customer_query, mail_type, group_by, only_billed
        )
    return {
        "group_by": group_by,
        "columns": [{"key": k, "label": v, "numeric": k in NUMERIC_CUSTOM_COLS} for k, v in CUSTOM_COLUMNS],
        "rows": rows,
    }


@app.get("/api/reports/custom/export")
def export_custom_report(
    financial_year: str,
    months: Optional[str] = None,
    category: Optional[str] = None,
    account_type: Optional[str] = None,
    customer_query: Optional[str] = None,
    mail_type: Optional[str] = None,
    group_by: str = "customer",
    only_billed: bool = False,
    columns: Optional[str] = None,
    user: dict = Depends(require_office_user),
):
    with get_db_conn() as conn:
        rows = compute_custom_report(
            conn, user["office_id"], financial_year, months, category, account_type, customer_query, mail_type, group_by, only_billed
        )

    wb = Workbook()
    ws = wb.active
    ws.title = "Custom Report"

    header_fill = PatternFill(start_color="B91C1C", end_color="B91C1C", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    total_font = Font(bold=True)

    if group_by == "mail_type":
        ws.append(["Month", "Mail Type", "Bills / Entries", "Base Revenue (Rs.)"])
        for c_i in range(1, 5):
            ws.cell(row=1, column=c_i).fill = header_fill
            ws.cell(row=1, column=c_i).font = header_font
        for r in rows:
            ws.append([r.get("month_name", ""), r["group_label"], r.get("bill_count", 0), r["revenue"]])
        ws.append(["GRAND TOTAL", "", "", round(sum(r["revenue"] or 0 for r in rows), 2)])
        for c_i in range(1, 5):
            ws.cell(row=ws.max_row, column=c_i).font = total_font
    else:
        month_hidden = {"customer_name", "category", "customer_id", "contract_id", "account_type", "invoice_number"}
        all_keys = [k for k, _ in CUSTOM_COLUMNS if not (group_by == "month" and k in month_hidden)]
        if columns:
            req_cols = [c.strip() for c in columns.split(",") if c.strip() in CUSTOM_COL_LABELS and not (group_by == "month" and c.strip() in month_hidden)]
            selected_keys = req_cols if req_cols else all_keys
        else:
            selected_keys = all_keys

        include_group_label = (group_by == "month" and "month_name" not in selected_keys)
        headers = (["Group"] if include_group_label else []) + [CUSTOM_COL_LABELS[k] for k in selected_keys]
        ws.append(headers)
        for c_i in range(1, len(headers) + 1):
            ws.cell(row=1, column=c_i).fill = header_fill
            ws.cell(row=1, column=c_i).font = header_font

        for r in rows:
            row_vals = ([r["group_label"]] if include_group_label else []) + [r.get(k, 0 if k in NUMERIC_CUSTOM_COLS else "") for k in selected_keys]
            ws.append(row_vals)

        total_row = (["GRAND TOTAL"] if include_group_label else [])
        for idx, k in enumerate(selected_keys):
            if idx == 0 and not include_group_label:
                total_row.append("GRAND TOTAL")
            elif k in NUMERIC_CUSTOM_COLS:
                total_row.append(round(sum(float(r.get(k) or 0) for r in rows), 2))
            else:
                total_row.append("")
        ws.append(total_row)
        for c_i in range(1, len(headers) + 1):
            ws.cell(row=ws.max_row, column=c_i).font = total_font

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename=Custom_Report_{financial_year}_{group_by}.xlsx"},
    )


# ---------------- DASHBOARD (OFFICE ISOLATED) ----------------

@app.get("/api/dashboard")
def get_dashboard(financial_year: str, user: dict = Depends(require_office_user)):
    office_id = user["office_id"]
    with get_db_conn() as conn:
        with conn.cursor() as cur:
            cur.execute(
                """SELECT
                    COUNT(DISTINCT contract_id) AS active_contracts,
                    COALESCE(SUM(articles), 0) AS total_articles,
                    ROUND(COALESCE(SUM(amount), 0)::NUMERIC, 2)::DOUBLE PRECISION AS total_revenue
                   FROM monthly_records WHERE office_id = %s AND is_deleted = 0 AND financial_year = %s""",
                (office_id, financial_year),
            )
            totals = cur.fetchone()

            cur.execute(
                "SELECT ROUND(COALESCE(SUM(amount), 0)::NUMERIC, 2)::DOUBLE PRECISION AS total FROM monthly_records WHERE office_id = %s AND is_deleted = 0 AND financial_year = %s AND account_type = 'BNPL'",
                (office_id, financial_year),
            )
            bnpl_billed = cur.fetchone()["total"]

            cur.execute(
                "SELECT ROUND(COALESCE(SUM(amount), 0)::NUMERIC, 2)::DOUBLE PRECISION AS total FROM bnpl_payments WHERE office_id = %s AND financial_year = %s AND is_deleted = 0",
                (office_id, financial_year),
            )
            bnpl_paid = cur.fetchone()["total"]

            cur.execute(
                """SELECT MAX(month_name) AS month_name, SUM(articles) AS articles,
                          ROUND(SUM(amount)::NUMERIC, 2)::DOUBLE PRECISION AS revenue
                   FROM monthly_records WHERE office_id = %s AND is_deleted = 0 AND financial_year = %s
                   GROUP BY month_order ORDER BY month_order ASC""",
                (office_id, financial_year),
            )
            monthly = cur.fetchall()

    return {
        "active_contracts": totals["active_contracts"],
        "total_articles": totals["total_articles"],
        "total_revenue": totals["total_revenue"],
        "bnpl_billed": bnpl_billed,
        "bnpl_paid": bnpl_paid,
        "bnpl_dues": round(bnpl_billed - bnpl_paid, 2),
        "monthly": [dict(m) for m in monthly],
    }


@app.get("/", response_class=HTMLResponse)
def serve_home():
    with open("static/index.html", "r", encoding="utf-8") as f:
        return f.read()


if os.path.isdir("static"):
    app.mount("/static", StaticFiles(directory="static"), name="static")
