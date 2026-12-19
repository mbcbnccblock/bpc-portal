
**Recorded BNPL Payments** থেকে **"Show Deleted Payments"** অপশন এবং পেমেন্ট ডিলিটের লগ সরিয়ে দেওয়া হয়েছে। এখন পেমেন্ট ডিলিট করলে শুধু পাসওয়ার্ড কনফার্মেশন চাইবে এবং ডাটাবেস থেকে সরাসরি ডিলিট হয়ে যাবে।

নিচে আপডেট করা সম্পূর্ণ `app.py` এবং `static/index.html` দেওয়া হলো:

### `app.py`

```python
import hashlib
import hmac
import io
import os
import re
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP
from typing import List, Optional

import pdfplumber
import psycopg2
from psycopg2.extras import RealDictCursor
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

app = FastAPI(title="BPC Billing, BNPL Dues & Analytics Portal")


@app.get("/health")
def health_check():
    return {"status": "ok"}


def get_db():
    return psycopg2.connect(DATABASE_URL, cursor_factory=RealDictCursor)


def hash_password(password: str) -> str:
    return hashlib.sha256(f"{APP_SECRET}:{password}".encode()).hexdigest()


def init_db():
    conn = get_db()
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    try:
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
            CREATE INDEX IF NOT EXISTS idx_payments_office_fy ON bnpl_payments(office_id, financial_year);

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
    finally:
        conn.close()


init_db()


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
        return data
    except BadSignature:
        raise HTTPException(status_code=401, detail="Invalid or expired session")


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

            # Check Discount Rate row FIRST (must come before PDF_PRODUCT_TO_DB check!)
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


# ---------------- AUTH ----------------

@app.post("/api/login")
def login(username: str = Form(...), password: str = Form(...)):
    conn = get_db()
    try:
        with conn.cursor() as cur:
            cur.execute(
                """SELECT u.*, o.office_name, o.is_active AS office_active
                   FROM users u
                   LEFT JOIN offices o ON u.office_id = o.office_id
                   WHERE u.username = %s""",
                (username.strip(),),
            )
            user = cur.fetchone()
    finally:
        conn.close()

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
    conn = get_db()
    try:
        with conn.cursor() as cur:
            cur.execute("SELECT * FROM users WHERE username = %s", (user["username"],))
            row = cur.fetchone()
            if not row or not hmac.compare_digest(row["password_hash"], hash_password(old_password)):
                raise HTTPException(status_code=400, detail="Current password is incorrect")
            cur.execute("UPDATE users SET password_hash = %s WHERE username = %s", (hash_password(new_password), user["username"]))
        log_audit(conn, "PASSWORD_CHANGE", user, "Changed account password", office_id=user["office_id"])
        conn.commit()
    finally:
        conn.close()
    return {"message": "Password updated successfully"}


# ---------------- SUPER ADMIN: OFFICES & USERS ----------------

@app.get("/api/admin/offices")
def admin_list_offices(user: dict = Depends(require_superadmin)):
    conn = get_db()
    try:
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
    finally:
        conn.close()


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
    conn = get_db()
    try:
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
    finally:
        conn.close()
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

    conn = get_db()
    try:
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
    finally:
        conn.close()

    msg = f"Office updated to '{new_name}' ({new_oid})."
    if new_oid != old_office_id:
        msg += " Note: Logged-in users of this office should logout and login again."
    return {"message": msg}


@app.post("/api/admin/offices/{office_id}/toggle")
def admin_toggle_office(office_id: str, user: dict = Depends(require_superadmin)):
    conn = get_db()
    try:
        with conn.cursor() as cur:
            cur.execute("SELECT * FROM offices WHERE office_id = %s", (office_id,))
            off = cur.fetchone()
            if not off:
                raise HTTPException(status_code=404, detail="Office not found")
            new_state = 0 if off["is_active"] == 1 else 1
            cur.execute("UPDATE offices SET is_active = %s WHERE office_id = %s", (new_state, office_id))
        log_audit(conn, "OFFICE_STATUS", user, f"{'Activated' if new_state else 'Deactivated'} office {off['office_name']} ({office_id})", office_id="SYSTEM")
        conn.commit()
    finally:
        conn.close()
    return {"message": f"Office {'activated' if new_state else 'deactivated'} successfully."}


@app.get("/api/admin/users")
def admin_list_users(user: dict = Depends(require_superadmin)):
    conn = get_db()
    try:
        with conn.cursor() as cur:
            cur.execute("""
                SELECT u.id, u.username, u.role, u.full_name, u.office_id, u.is_active, o.office_name
                FROM users u
                LEFT JOIN offices o ON u.office_id = o.office_id
                WHERE u.role <> 'superadmin'
                ORDER BY o.office_name ASC, u.role DESC, u.username ASC
            """)
            return [dict(r) for r in cur.fetchall()]
    finally:
        conn.close()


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

    conn = get_db()
    try:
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
    finally:
        conn.close()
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
    conn = get_db()
    try:
        with conn.cursor() as cur:
            cur.execute("SELECT username, role, office_id FROM users WHERE id = %s AND role <> 'superadmin'", (user_id,))
            target = cur.fetchone()
            if not target:
                raise HTTPException(status_code=404, detail="Office user not found")
            cur.execute("UPDATE users SET password_hash = %s WHERE id = %s", (hash_password(pwd), user_id))
        log_audit(conn, "ADMIN_PASSWORD_RESET", user, f"Reset password for {target['username']} ({target['office_id']})", office_id="SYSTEM")
        conn.commit()
    finally:
        conn.close()
    return {"message": f"Password updated to '{pwd}' for '{target['username']}'."}


@app.post("/api/admin/users/{user_id}/toggle")
def admin_toggle_user(user_id: int, user: dict = Depends(require_superadmin)):
    conn = get_db()
    try:
        with conn.cursor() as cur:
            cur.execute("SELECT username, is_active, office_id FROM users WHERE id = %s AND role <> 'superadmin'", (user_id,))
            target = cur.fetchone()
            if not target:
                raise HTTPException(status_code=404, detail="Office user not found")
            new_state = 0 if target["is_active"] == 1 else 1
            cur.execute("UPDATE users SET is_active = %s WHERE id = %s", (new_state, user_id))
        log_audit(conn, "USER_STATUS", user, f"{'Activated' if new_state else 'Deactivated'} user {target['username']}", office_id="SYSTEM")
        conn.commit()
    finally:
        conn.close()
    return {"message": f"User '{target['username']}' {'activated' if new_state else 'deactivated'}."}


@app.post("/api/admin/users/{user_id}/delete")
def admin_delete_user(user_id: int, user: dict = Depends(require_superadmin)):
    conn = get_db()
    try:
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
    finally:
        conn.close()
    return {"message": f"User '{target['username']}' deleted successfully."}


# ---------------- UPLOAD (EXCEL + TEMPLATE + BULK PDF), ENTRIES & DELETE ----------------

@app.get("/api/upload/template")
def download_monthly_upload_template(user: dict = Depends(require_office_user)):
    office_id = user["office_id"]
    office_name = user.get("office_name", office_id)
    conn = get_db()
    try:
        with conn.cursor() as cur:
            cur.execute(
                "SELECT customer_name, category, customer_id, contract_id, account_type FROM customers WHERE office_id = %s ORDER BY customer_name ASC",
                (office_id,),
            )
            custs = cur.fetchall()
    finally:
        conn.close()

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
async def upload_excel(
    financial_year: str = Form(...),
    month_name: str = Form(...),
    file: UploadFile = File(...),
    user: dict = Depends(require_office_user),
):
    office_id = user["office_id"]
    if month_name not in MONTH_ORDER:
        raise HTTPException(status_code=400, detail="Invalid month selected")
    if not file.filename.lower().endswith((".xlsx", ".xlsm")):
        raise HTTPException(status_code=400, detail="Please upload an .xlsx or .xlsm Excel file")

    content = await file.read()
    try:
        wb = load_workbook(io.BytesIO(content), data_only=True)
    except Exception as e:
        raise HTTPException(status_code=400, detail=f"Could not read Excel file: {e}")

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

    conn = get_db()
    try:
        with conn.cursor() as cur:
            cur.execute(
                """SELECT id, filename FROM upload_batches
                   WHERE office_id = %s AND financial_year = %s AND month_name = %s
                     AND status = 'ACTIVE' AND filename NOT LIKE 'PDF_%%'""",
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
                   (office_id, financial_year, month_name, month_order, filename, uploaded_by, uploaded_at, status)
                   VALUES (%s, %s, %s, %s, %s, %s, %s, 'ACTIVE')
                   RETURNING id""",
                (office_id, financial_year, month_name, m_order, file.filename, user["username"], now_str),
            )
            batch_id = cur.fetchone()["id"]

            row_count = 0
            total_articles = 0
            total_amount = 0.0
            new_customers = 0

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

                if amount > 0 and base_tariff == 0:
                    base_tariff = round(amount / 1.18, 2)

                vals = {field: to_float(ws.cell(row=r, column=col_i).value) for field, col_i in gl_col_map.items()}

                cur.execute(
                    "SELECT contract_id FROM customers WHERE office_id = %s AND contract_id = %s",
                    (office_id, contract_id),
                )
                if not cur.fetchone():
                    new_customers += 1
                    cur.execute(
                        """INSERT INTO customers
                           (office_id, contract_id, customer_id, customer_name, category, account_type, first_seen_fy, first_seen_month, created_at)
                           VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s)""",
                        (office_id, contract_id, cust_id, cust_name, category, acc_type, financial_year, month_name, now_str),
                    )
                else:
                    cur.execute(
                        """UPDATE customers
                           SET customer_name = %s, category = %s, account_type = %s, customer_id = %s
                           WHERE office_id = %s AND contract_id = %s""",
                        (cust_name, category, acc_type, cust_id, office_id, contract_id),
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
                        office_id, batch_id, financial_year, month_name, m_order,
                        cust_name, category, cust_id, contract_id, acc_type, invoice_no,
                        articles, amount, base_tariff, vals["cgst"], vals["sgst"], vals["igst"],
                        vals["disc_business_parcel"], vals["disc_sp_inland_doc"], vals["disc_sp_inland_parcel"],
                        vals["rev_24_sp_doc"], vals["rev_24_sp_parcel"], vals["rev_24_spp_parspl"], vals["rev_48_sp_doc"],
                        vals["rev_business_parcel"], vals["rev_fgn_air_parcel"], vals["rev_fgn_sp_doc"], vals["rev_fgn_sp_merch"],
                        vals["rev_parcel"], vals["rev_sp_inland_doc"], vals["rev_sp_inland_parcel"],
                    ),
                )
                row_count += 1
                total_articles += articles
                total_amount += amount

            cur.execute(
                "UPDATE upload_batches SET row_count = %s, total_articles = %s, total_amount = %s WHERE id = %s AND office_id = %s",
                (row_count, total_articles, round(total_amount, 2), batch_id, office_id),
            )
        log_audit(
            conn,
            "EXCEL_UPLOAD",
            user,
            f"Uploaded {month_name} ({financial_year}) - {file.filename} | Rows: {row_count}, New Contracts: {new_customers}, Articles: {total_articles}, Revenue: {round(total_amount, 2)}",
            office_id=office_id,
        )
        conn.commit()
    finally:
        conn.close()

    return {
        "message": f"Successfully uploaded {month_name} ({financial_year})",
        "batch_id": batch_id,
        "row_count": row_count,
        "new_customers": new_customers,
        "total_articles": total_articles,
        "total_amount": round(total_amount, 2),
    }


@app.post("/api/upload-pdfs")
async def upload_pdf_bills(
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

    conn = get_db()
    try:
        batch_cache = {}
        with conn.cursor() as cur:
            for f in files:
                fname = f.filename or "bill.pdf"
                if not fname.lower().endswith(".pdf"):
                    failed_count += 1
                    results.append({"filename": fname, "status": "FAILED", "message": "Not a .pdf file"})
                    continue

                content = await f.read()
                try:
                    parsed = parse_bpc_bill_pdf(content)
                except Exception as e:
                    failed_count += 1
                    results.append({"filename": fname, "status": "FAILED", "message": str(e)})
                    continue
                finally:
                    del content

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
                             AND status = 'ACTIVE' AND filename LIKE 'PDF_%%'
                           ORDER BY id DESC LIMIT 1""",
                        (office_id, fy, m_name),
                    )
                    b_row = cur.fetchone()
                    if b_row:
                        batch_cache[b_key] = b_row["id"]
                    else:
                        cur.execute(
                            """INSERT INTO upload_batches
                               (office_id, financial_year, month_name, month_order, filename, uploaded_by, uploaded_at, status)
                               VALUES (%s, %s, %s, %s, %s, %s, %s, 'ACTIVE')
                               RETURNING id""",
                            (office_id, fy, m_name, m_order, f"PDF_BILLS_{m_name}_{fy}", user["username"], now_str),
                        )
                        batch_cache[b_key] = cur.fetchone()["id"]
                batch_id = batch_cache[b_key]

                cur.execute(
                    "SELECT contract_id FROM customers WHERE office_id = %s AND contract_id = %s",
                    (office_id, parsed["contract_id"]),
                )
                if not cur.fetchone():
                    cur.execute(
                        """INSERT INTO customers
                           (office_id, contract_id, customer_id, customer_name, category, account_type, first_seen_fy, first_seen_month, created_at)
                           VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s)""",
                        (
                            office_id, parsed["contract_id"], parsed["customer_id"], parsed["customer_name"],
                            parsed["category"], parsed["account_type"], fy, m_name, now_str,
                        ),
                    )
                else:
                    cur.execute(
                        """UPDATE customers
                           SET customer_name = %s, category = %s, account_type = %s, customer_id = %s
                           WHERE office_id = %s AND contract_id = %s""",
                        (
                            parsed["customer_name"], parsed["category"], parsed["account_type"],
                            parsed["customer_id"], office_id, parsed["contract_id"],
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
    finally:
        conn.close()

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

    conn = get_db()
    try:
        verify_supervisor_password(conn, user["username"], office_id, supervisor_password)
        with conn.cursor() as cur:
            cur.execute(
                "SELECT COUNT(*) AS cnt FROM monthly_records WHERE office_id = %s AND financial_year = %s AND month_name = %s AND is_deleted = 0",
                (office_id, financial_year, month_name),
            )
            cnt = cur.fetchone()["cnt"]
            if cnt == 0:
                raise HTTPException(status_code=404, detail=f"No active entries found for {month_name} ({financial_year})")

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
    finally:
        conn.close()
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

    conn = get_db()
    try:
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

        sql = f"""
        SELECT id, batch_id, financial_year, month_name, customer_name, category,
               customer_id, contract_id, account_type, invoice_number, articles, amount,
               is_deleted, deleted_by, deleted_at, delete_reason
        FROM monthly_records
        WHERE {' AND '.join(where)}
        ORDER BY month_order DESC, id DESC
        LIMIT 500
        """
        with conn.cursor() as cur:
            cur.execute(sql, params)
            rows = cur.fetchall()
        return [dict(r) for r in rows]
    finally:
        conn.close()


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
    conn = get_db()
    try:
        verify_supervisor_password(conn, user["username"], office_id, supervisor_password)
        with conn.cursor() as cur:
            cur.execute(
                "SELECT * FROM monthly_records WHERE id = %s AND office_id = %s AND is_deleted = 0",
                (record_id, office_id),
            )
            rec = cur.fetchone()
            if not rec:
                raise HTTPException(status_code=404, detail="Billing entry not found for your office")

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
        inv_txt = rec["invoice_number"] or "N/A"
        log_audit(
            conn,
            "ENTRY_DELETE",
            user,
            f"Deleted Entry #{record_id} ({rec['customer_name']} | {rec['contract_id']} | Inv: {inv_txt} | {rec['month_name']} {rec['financial_year']} | Rs. {rec['amount']}). Reason: {reason.strip()}",
            office_id=office_id,
        )
        conn.commit()
    finally:
        conn.close()
    return {"message": f"Billing Entry ({rec['customer_name']}) deleted successfully."}


# ---------------- CUSTOMERS & BNPL PAYMENTS (OFFICE ISOLATED) ----------------

@app.get("/api/customers")
def list_customers(account_type: Optional[str] = None, user: dict = Depends(require_office_user)):
    office_id = user["office_id"]
    conn = get_db()
    try:
        sql = "SELECT * FROM customers WHERE office_id = %s"
        params = [office_id]
        if account_type:
            sql += " AND account_type = %s"
            params.append(account_type)
        sql += " ORDER BY customer_name ASC, category ASC"
        with conn.cursor() as cur:
            cur.execute(sql, params)
            rows = cur.fetchall()
        return [dict(r) for r in rows]
    finally:
        conn.close()


@app.get("/api/payments")
def list_payments(
    financial_year: Optional[str] = None,
    contract_id: Optional[str] = None,
    user: dict = Depends(require_office_user),
):
    office_id = user["office_id"]
    conn = get_db()
    try:
        sql = "SELECT * FROM bnpl_payments WHERE office_id = %s AND is_deleted = 0"
        params = [office_id]
        if financial_year:
            sql += " AND financial_year = %s"
            params.append(financial_year)
        if contract_id:
            sql += " AND contract_id = %s"
            params.append(contract_id)
        sql += " ORDER BY payment_date DESC, id DESC"
        with conn.cursor() as cur:
            cur.execute(sql, params)
            rows = cur.fetchall()
        return [dict(r) for r in rows]
    finally:
        conn.close()


@app.get("/api/payments/template")
def download_payments_template(user: dict = Depends(require_office_user)):
    office_id = user["office_id"]
    office_name = user.get("office_name", office_id)
    conn = get_db()
    try:
        with conn.cursor() as cur:
            cur.execute(
                "SELECT contract_id, customer_id, customer_name, category FROM customers WHERE office_id = %s AND account_type = 'BNPL' ORDER BY customer_name ASC",
                (office_id,),
            )
            bnpl_custs = cur.fetchall()
    finally:
        conn.close()

    wb = Workbook()

    ws = wb.active
    ws.title = "BNPL Payments"
    headers = [
        ("Contract ID *", True),
        ("Customer Name (Optional)", False),
        ("Payment Date (YYYY-MM-DD) *", True),
        ("Amount *", True),
        ("Payment Mode *", True),
        ("Reference No (Optional)", False),
        ("Invoice No (Optional)", False),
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

    widths = [22, 32, 28, 16, 20, 24, 22, 28]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    dv = DataValidation(
        type="list",
        formula1='"NEFT/RTGS,Cheque,DD,Online/UPI,Cash,Adjustment"',
        allow_blank=False,
    )
    ws.add_data_validation(dv)
    dv.add("E2:E500")

    ws2 = wb.create_sheet("Active BNPL Customers")
    ws2.append(["Contract ID", "Customer ID", "Customer Name", "Category"])
    for col_idx in range(1, 5):
        cell = ws2.cell(row=1, column=col_idx)
        cell.fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
        cell.font = header_font
    for c in bnpl_custs:
        ws2.append([c["contract_id"], c["customer_id"], c["customer_name"], c["category"] or ""])
    for i, w in enumerate([22, 18, 36, 14], start=1):
        ws2.column_dimensions[get_column_letter(i)].width = w

    ws3 = wb.create_sheet("Instructions")
    instructions = [
        [f"BNPL Payments Bulk Upload Instructions — {office_name}"],
        ["RED headers marked with * are MANDATORY: Contract ID *, Payment Date *, Amount *, Payment Mode *."],
        ["SLATE headers marked (Optional) can be left blank."],
        ["1. Fill payment entries in 'BNPL Payments' sheet starting from Row 2."],
        ["2. Contract ID * must match an active customer (copy from 'Active BNPL Customers' sheet)."],
        ["3. Payment Date * formats supported: YYYY-MM-DD (e.g., 2026-12-16), DD-MM-YYYY, or DD/MM/YYYY."],
        ["4. Payment Mode * dropdown options: NEFT/RTGS, Cheque, DD, Online/UPI, Cash, Adjustment."],
        ["5. Do not rename or delete Row 1 headers in 'BNPL Payments'."],
    ]
    for row in instructions:
        ws3.append(row)
    ws3.cell(row=1, column=1).font = Font(bold=True, size=12)
    ws3.cell(row=2, column=1).font = Font(bold=True, color="B91C1C")
    ws3.column_dimensions["A"].width = 95

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    safe_oid = re.sub(r"[^A-Za-z0-9_-]", "", office_id)
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename=BNPL_Payments_Template_{safe_oid}.xlsx"},
    )


@app.post("/api/payments/upload")
async def upload_payments_excel(
    financial_year: str = Form(...),
    file: UploadFile = File(...),
    user: dict = Depends(require_office_user),
):
    office_id = user["office_id"]
    if not file.filename.lower().endswith((".xlsx", ".xlsm")):
        raise HTTPException(status_code=400, detail="Please upload an .xlsx or .xlsm Excel file")

    content = await file.read()
    try:
        wb = load_workbook(io.BytesIO(content), data_only=True)
    except Exception as e:
        raise HTTPException(status_code=400, detail=f"Could not read Excel file: {e}")

    ws = wb["BNPL Payments"] if "BNPL Payments" in wb.sheetnames else wb.active

    col_map = {}
    for c_idx in range(1, min(ws.max_column + 1, 20)):
        h = to_clean_str(ws.cell(row=1, column=c_idx).value).lower()
        if "contract" in h:
            col_map["contract_id"] = c_idx
        elif "date" in h:
            col_map["payment_date"] = c_idx
        elif "amount" in h:
            col_map["amount"] = c_idx
        elif "mode" in h:
            col_map["payment_mode"] = c_idx
        elif "ref" in h or "utr" in h or "cheque" in h:
            col_map["reference_no"] = c_idx
        elif "invoice" in h:
            col_map["invoice_number"] = c_idx
        elif "remark" in h:
            col_map["remarks"] = c_idx

    defaults = {
        "contract_id": 1,
        "payment_date": 3,
        "amount": 4,
        "payment_mode": 5,
        "reference_no": 6,
        "invoice_number": 7,
        "remarks": 8,
    }
    for k, idx in defaults.items():
        col_map.setdefault(k, idx)

    conn = get_db()
    try:
        with conn.cursor() as cur:
            cur.execute("SELECT contract_id, customer_id, customer_name FROM customers WHERE office_id = %s", (office_id,))
            cust_map = {row["contract_id"]: row for row in cur.fetchall()}

        errors = []
        valid_rows = []
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        for r in range(2, ws.max_row + 1):
            contract_id = to_clean_str(ws.cell(row=r, column=col_map["contract_id"]).value)
            raw_date = ws.cell(row=r, column=col_map["payment_date"]).value
            raw_amount = ws.cell(row=r, column=col_map["amount"]).value
            raw_mode = to_clean_str(ws.cell(row=r, column=col_map["payment_mode"]).value)
            ref_no = to_clean_str(ws.cell(row=r, column=col_map["reference_no"]).value)
            inv_no = to_clean_str(ws.cell(row=r, column=col_map["invoice_number"]).value)
            remarks = to_clean_str(ws.cell(row=r, column=col_map["remarks"]).value)

            if not contract_id and (raw_date is None or raw_date == "") and to_float(raw_amount) == 0:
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

            mode = VALID_PAYMENT_MODES.get(raw_mode.lower(), raw_mode or "NEFT/RTGS")

            if row_errs:
                errors.append(f"Row {r}: " + "; ".join(row_errs))
            else:
                cust = cust_map[contract_id]
                valid_rows.append((
                    office_id,
                    financial_year,
                    cust["customer_id"],
                    contract_id,
                    cust["customer_name"],
                    inv_no,
                    parsed_date,
                    amount,
                    mode,
                    ref_no,
                    remarks,
                    user["username"],
                    now_str,
                ))

        if errors:
            preview = "\n".join(errors[:15])
            if len(errors) > 15:
                preview += f"\n...and {len(errors) - 15} more error(s)."
            raise HTTPException(status_code=400, detail=f"Excel rejected (no rows saved). Fix these errors:\n{preview}")

        if not valid_rows:
            raise HTTPException(status_code=400, detail="No valid payment rows found in the uploaded Excel file.")

        total_amount = round(sum(row[7] for row in valid_rows), 2)
        with conn.cursor() as cur:
            cur.executemany(
                """INSERT INTO bnpl_payments
                   (office_id, financial_year, customer_id, contract_id, customer_name, invoice_number,
                    payment_date, amount, payment_mode, reference_no, remarks, entered_by, created_at)
                   VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)""",
                valid_rows,
            )

        log_audit(
            conn,
            "BNPL_PAYMENT_BULK_UPLOAD",
            user,
            f"Uploaded {len(valid_rows)} BNPL payments via Excel ({file.filename}) | FY {financial_year} | Total Rs. {total_amount}",
            office_id=office_id,
        )
        conn.commit()
    finally:
        conn.close()

    return {
        "message": f"Successfully uploaded {len(valid_rows)} BNPL payments (Total: Rs. {total_amount})",
        "count": len(valid_rows),
        "total_amount": total_amount,
    }


@app.post("/api/payments")
def add_payment(
    financial_year: str = Form(...),
    contract_id: str = Form(...),
    payment_date: str = Form(...),
    amount: float = Form(...),
    payment_mode: str = Form(...),
    reference_no: str = Form(""),
    invoice_number: str = Form(""),
    remarks: str = Form(""),
    user: dict = Depends(require_office_user),
):
    office_id = user["office_id"]
    if amount <= 0:
        raise HTTPException(status_code=400, detail="Payment amount must be greater than 0")
    conn = get_db()
    try:
        with conn.cursor() as cur:
            cur.execute(
                "SELECT * FROM customers WHERE office_id = %s AND contract_id = %s",
                (office_id, contract_id),
            )
            cust = cur.fetchone()
            if not cust:
                raise HTTPException(status_code=404, detail="Contract ID not found for your office")

            now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            cur.execute(
                """INSERT INTO bnpl_payments
                   (office_id, financial_year, customer_id, contract_id, customer_name, invoice_number,
                    payment_date, amount, payment_mode, reference_no, remarks, entered_by, created_at)
                   VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)""",
                (
                    office_id, financial_year, cust["customer_id"], contract_id, cust["customer_name"],
                    invoice_number.strip(), payment_date, round(amount, 2), payment_mode,
                    reference_no.strip(), remarks.strip(), user["username"], now_str,
                ),
            )
        log_audit(
            conn,
            "BNPL_PAYMENT",
            user,
            f"Payment Rs. {round(amount, 2)} for {cust['customer_name']} ({contract_id}) | FY {financial_year} | Mode: {payment_mode} | Ref: {reference_no}",
            office_id=office_id,
        )
        conn.commit()
    finally:
        conn.close()
    return {"message": "Payment recorded successfully"}


@app.post("/api/payments/{payment_id}/delete")
def delete_payment(
    payment_id: int,
    supervisor_password: str = Form(...),
    user: dict = Depends(require_supervisor),
):
    office_id = user["office_id"]
    conn = get_db()
    try:
        verify_supervisor_password(conn, user["username"], office_id, supervisor_password)
        with conn.cursor() as cur:
            cur.execute(
                "SELECT id FROM bnpl_payments WHERE id = %s AND office_id = %s AND is_deleted = 0",
                (payment_id, office_id),
            )
            if not cur.fetchone():
                raise HTTPException(status_code=404, detail="Payment record not found for your office")
            cur.execute(
                "DELETE FROM bnpl_payments WHERE id = %s AND office_id = %s",
                (payment_id, office_id),
            )
        conn.commit()
    finally:
        conn.close()
    return {"message": "Payment entry deleted"}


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

    type_filter = ""
    type_params = []
    if account_type and account_type != "ALL":
        type_filter = " AND c.account_type = %s"
        type_params.append(account_type)

    if group_by == "customer":
        sql = f"""
        SELECT
            c.customer_id,
            MAX(c.customer_name) AS customer_name,
            STRING_AGG(DISTINCT c.contract_id, ',') AS contract_id,
            STRING_AGG(DISTINCT c.category, ',') AS category,
            STRING_AGG(DISTINCT c.account_type, ',') AS account_type,
            COALESCE(MAX(b.total_articles), 0) AS total_articles,
            COALESCE(MAX(b.total_billed), 0) AS total_billed,
            COALESCE(MAX(p.total_paid), 0) AS total_paid,
            ROUND((COALESCE(MAX(b.total_billed), 0) - COALESCE(MAX(p.total_paid), 0))::NUMERIC, 2)::DOUBLE PRECISION AS dues
        FROM customers c
        LEFT JOIN (
            SELECT customer_id, SUM(articles) AS total_articles, SUM(amount) AS total_billed
            FROM monthly_records
            WHERE office_id = %s AND is_deleted = 0 AND financial_year = %s AND month_order <= %s
            GROUP BY customer_id
        ) b ON c.customer_id = b.customer_id
        LEFT JOIN (
            SELECT customer_id, SUM(amount) AS total_paid
            FROM bnpl_payments
            WHERE office_id = %s AND is_deleted = 0 AND financial_year = %s {pay_date_filter}
            GROUP BY customer_id
        ) p ON c.customer_id = p.customer_id
        WHERE c.office_id = %s {type_filter}
        GROUP BY c.customer_id
        ORDER BY dues DESC, customer_name ASC
        """
    else:
        sql = f"""
        SELECT
            c.customer_id,
            c.customer_name,
            c.contract_id,
            c.category,
            c.account_type,
            COALESCE(b.total_articles, 0) AS total_articles,
            COALESCE(b.total_billed, 0) AS total_billed,
            COALESCE(p.total_paid, 0) AS total_paid,
            ROUND((COALESCE(b.total_billed, 0) - COALESCE(p.total_paid, 0))::NUMERIC, 2)::DOUBLE PRECISION AS dues
        FROM customers c
        LEFT JOIN (
            SELECT contract_id, SUM(articles) AS total_articles, SUM(amount) AS total_billed
            FROM monthly_records
            WHERE office_id = %s AND is_deleted = 0 AND financial_year = %s AND month_order <= %s
            GROUP BY contract_id
        ) b ON c.contract_id = b.contract_id
        LEFT JOIN (
            SELECT contract_id, SUM(amount) AS total_paid
            FROM bnpl_payments
            WHERE office_id = %s AND is_deleted = 0 AND financial_year = %s {pay_date_filter}
            GROUP BY contract_id
        ) p ON c.contract_id = p.contract_id
        WHERE c.office_id = %s {type_filter}
        ORDER BY dues DESC, c.customer_name ASC
        """

    params = [office_id, financial_year, max_order] + pay_params + [office_id] + type_params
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
    conn = get_db()
    try:
        rows = compute_dues_data(
            conn, user["office_id"], financial_year, up_to_month, up_to_payment_date, account_type, group_by, only_dues
        )
    finally:
        conn.close()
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
    conn = get_db()
    try:
        rows = compute_dues_data(
            conn, user["office_id"], financial_year, up_to_month, up_to_payment_date, account_type, group_by, only_dues
        )
    finally:
        conn.close()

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
    conn = get_db()
    try:
        rows = compute_custom_report(
            conn, user["office_id"], financial_year, months, category, account_type, customer_query, mail_type, group_by, only_billed
        )
    finally:
        conn.close()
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
    conn = get_db()
    try:
        rows = compute_custom_report(
            conn, user["office_id"], financial_year, months, category, account_type, customer_query, mail_type, group_by, only_billed
        )
    finally:
        conn.close()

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
    conn = get_db()
    try:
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
    finally:
        conn.close()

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
```

---

### `static/index.html`

```html
<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>BPC Billing, BNPL Dues & Report Portal</title>
  <link rel="icon" type="image/svg+xml" href="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64'%3E%3Crect width='64' height='64' rx='14' fill='%23b91c1c'/%3E%3Crect x='10' y='13' width='44' height='5' rx='2.5' fill='%23facc15'/%3E%3Crect x='10' y='22' width='44' height='29' rx='4' fill='%23ffffff'/%3E%3Cpath d='M12 24 L32 39 L52 24' fill='none' stroke='%23b91c1c' stroke-width='3.5' stroke-linecap='round' stroke-linejoin='round'/%3E%3C/svg%3E" />
  <script src="https://cdn.tailwindcss.com"></script>
</head>
<body class="bg-slate-50 text-slate-800 min-h-screen antialiased">

<!-- LOGIN SCREEN -->
<div id="loginView" class="min-h-screen bg-gradient-to-br from-slate-100 via-red-50/60 to-amber-50/60 flex items-center justify-center p-4">
  <div class="bg-white rounded-2xl shadow-xl border border-slate-200/80 overflow-hidden w-full max-w-md">
    <div class="h-2 bg-gradient-to-r from-red-700 via-red-600 to-amber-400"></div>
    <div class="p-8">
      <div class="flex items-center gap-3.5 mb-7">
        <div class="bg-gradient-to-br from-red-700 to-red-800 p-2.5 rounded-xl shadow-md shrink-0">
          <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 36 36" class="w-8 h-8">
            <rect x="3" y="5" width="30" height="4" rx="2" fill="#facc15"/>
            <rect x="3" y="12" width="30" height="19" rx="3" fill="#ffffff"/>
            <path d="M5 14 L18 23.5 L31 14" fill="none" stroke="#b91c1c" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"/>
          </svg>
        </div>
        <div>
          <h1 class="text-xl font-bold text-slate-900 leading-tight">BPC Billing & BNPL Portal</h1>
          <p class="text-xs text-slate-500 mt-0.5">Monthly Billing, BNPL Dues & Analytics</p>
        </div>
      </div>
      <form id="loginForm" class="space-y-4">
        <div>
          <label class="block text-xs font-semibold uppercase tracking-wide text-slate-600 mb-1.5">Username</label>
          <input id="loginUser" type="text" required class="w-full border border-slate-300 rounded-xl px-3.5 py-2.5 text-sm focus:ring-2 focus:ring-red-600 focus:border-red-600 focus:outline-none transition" placeholder="Enter username" />
        </div>
        <div>
          <label class="block text-xs font-semibold uppercase tracking-wide text-slate-600 mb-1.5">Password</label>
          <input id="loginPass" type="password" required class="w-full border border-slate-300 rounded-xl px-3.5 py-2.5 text-sm focus:ring-2 focus:ring-red-600 focus:border-red-600 focus:outline-none transition" placeholder="••••••••" />
        </div>
        <button class="w-full bg-gradient-to-r from-red-700 to-red-800 hover:from-red-800 hover:to-red-900 text-white font-semibold py-2.5 rounded-xl shadow-md shadow-red-700/20 transition">Sign In</button>
        <p id="loginErr" class="text-red-600 text-sm text-center font-medium hidden"></p>
      </form>
    </div>
  </div>
</div>

<!-- SUPER ADMIN PORTAL -->
<div id="superAdminView" class="hidden">
  <header class="bg-slate-900 text-white shadow-md">
    <div class="max-w-7xl mx-auto px-4 py-3.5 flex flex-wrap items-center justify-between gap-3">
      <div class="flex items-center gap-3">
        <div class="bg-red-700 p-1.5 rounded-lg shrink-0">
          <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 36 36" class="w-7 h-7">
            <rect x="3" y="5" width="30" height="4" rx="2" fill="#facc15"/>
            <rect x="3" y="12" width="30" height="19" rx="3" fill="#ffffff"/>
            <path d="M5 14 L18 23.5 L31 14" fill="none" stroke="#b91c1c" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"/>
          </svg>
        </div>
        <div>
          <span class="font-bold text-lg">System Administration</span>
          <span id="saBadge" class="ml-2 text-xs bg-slate-700 px-2.5 py-0.5 rounded-full"></span>
        </div>
      </div>
      <div class="flex items-center gap-2">
        <button onclick="openChangePwdModal()" class="bg-slate-700 hover:bg-slate-600 text-xs px-3 py-1.5 rounded-lg">Change Password</button>
        <button onclick="logout()" class="bg-red-700 hover:bg-red-800 text-xs px-3 py-1.5 rounded-lg">Logout</button>
      </div>
    </div>
  </header>

  <main class="max-w-7xl mx-auto p-4 sm:p-6 space-y-6">
    <div class="grid grid-cols-1 lg:grid-cols-2 gap-6">
      <div class="bg-white rounded-2xl shadow-sm border border-slate-200 p-5">
        <h2 class="font-semibold text-lg mb-3">1. Add New Office</h2>
        <form id="saOfficeForm" class="space-y-3">
          <div>
            <label class="block text-xs font-medium mb-1">Office Name</label>
            <input id="saOffName" type="text" required placeholder="e.g. Kolkata BPC" class="w-full border rounded-lg px-3 py-2 text-sm" />
          </div>
          <div>
            <label class="block text-xs font-medium mb-1">Office Code (Optional)</label>
            <input id="saOffCode" type="text" placeholder="e.g. KOLKATA_BPC" class="w-full border rounded-lg px-3 py-2 text-sm uppercase" />
          </div>
          <button class="bg-red-700 hover:bg-red-800 text-white font-semibold py-2 px-4 rounded-lg text-sm">Create Office</button>
          <p id="saOffMsg" class="text-xs"></p>
        </form>
      </div>

      <div class="bg-white rounded-2xl shadow-sm border border-slate-200 p-5">
        <h2 class="font-semibold text-lg mb-3">2. Create Office User</h2>
        <form id="saUserForm" class="grid grid-cols-1 sm:grid-cols-2 gap-3">
          <div class="sm:col-span-2">
            <label class="block text-xs font-medium mb-1">Select Office</label>
            <select id="saUserOffice" required class="w-full border rounded-lg px-3 py-2 text-sm"></select>
          </div>
          <div>
            <label class="block text-xs font-medium mb-1">Username</label>
            <input id="saUsername" type="text" required placeholder="e.g. kol_supervisor" class="w-full border rounded-lg px-3 py-2 text-sm" />
          </div>
          <div>
            <label class="block text-xs font-medium mb-1">Role</label>
            <select id="saUserRole" class="w-full border rounded-lg px-3 py-2 text-sm">
              <option value="supervisor">Supervisor</option>
              <option value="operator">Operator</option>
            </select>
          </div>
          <div>
            <label class="block text-xs font-medium mb-1">Full Name / Designation</label>
            <input id="saUserFull" type="text" required placeholder="e.g. Supervisor Kolkata BPC" class="w-full border rounded-lg px-3 py-2 text-sm" />
          </div>
          <div>
            <label class="block text-xs font-medium mb-1">Default Password</label>
            <input id="saUserPass" type="text" value="Dop@1234" minlength="6" required class="w-full border rounded-lg px-3 py-2 text-sm font-mono bg-slate-50" />
          </div>
          <div class="sm:col-span-2">
            <button class="bg-slate-900 hover:bg-slate-800 text-white font-semibold py-2 px-4 rounded-lg text-sm">Create User</button>
            <p id="saUserMsg" class="text-xs mt-2"></p>
          </div>
        </form>
      </div>
    </div>

    <div class="bg-white rounded-2xl shadow-sm border border-slate-200 p-5">
      <h2 class="font-semibold text-lg mb-3">Registered Offices</h2>
      <div class="overflow-x-auto">
        <table class="w-full text-xs sm:text-sm text-left">
          <thead class="bg-slate-100 text-slate-600 uppercase text-[11px]">
            <tr>
              <th class="p-2.5">Office Code</th><th class="p-2.5">Office Name</th>
              <th class="p-2.5 text-right">Users</th><th class="p-2.5 text-right">Customers</th>
              <th class="p-2.5 text-right">Active Entries</th><th class="p-2.5">Status</th>
              <th class="p-2.5">Created</th><th class="p-2.5">Actions</th>
            </tr>
          </thead>
          <tbody id="saOfficeTable" class="divide-y divide-slate-100"></tbody>
        </table>
      </div>
    </div>

    <div class="bg-white rounded-2xl shadow-sm border border-slate-200 p-5">
      <h2 class="font-semibold text-lg mb-3">Office Users</h2>
      <div class="overflow-x-auto">
        <table class="w-full text-xs sm:text-sm text-left">
          <thead class="bg-slate-100 text-slate-600 uppercase text-[11px]">
            <tr>
              <th class="p-2.5">Office</th><th class="p-2.5">Username</th><th class="p-2.5">Full Name</th>
              <th class="p-2.5">Role</th><th class="p-2.5">Status</th><th class="p-2.5">Actions</th>
            </tr>
          </thead>
          <tbody id="saUserTable" class="divide-y divide-slate-100"></tbody>
        </table>
      </div>
    </div>
  </main>
</div>

<!-- EDIT OFFICE MODAL -->
<div id="saEditOfficeModal" class="hidden fixed inset-0 bg-black/50 flex items-center justify-center p-4 z-50">
  <div class="bg-white rounded-2xl shadow-xl p-6 w-full max-w-md">
    <div class="flex items-center justify-between mb-4">
      <h3 class="text-lg font-bold text-slate-800">Edit Office Code / Name</h3>
      <button type="button" onclick="closeEditOfficeModal()" class="text-slate-400 hover:text-slate-700 text-xl leading-none">&times;</button>
    </div>
    <form id="saEditOfficeForm" class="space-y-3">
      <div>
        <label class="block text-xs font-medium mb-1">Office Code</label>
        <input id="eoCode" type="text" required class="w-full border rounded-lg px-3 py-2 text-sm uppercase font-mono" />
      </div>
      <div>
        <label class="block text-xs font-medium mb-1">Office Name</label>
        <input id="eoName" type="text" required class="w-full border rounded-lg px-3 py-2 text-sm" />
      </div>
      <p class="text-xs text-slate-500">All existing users, customers, bills & payments of this office will automatically migrate to the new Office Code.</p>
      <p id="eoErr" class="text-xs text-red-600 font-medium hidden"></p>
      <div class="flex justify-end gap-2 pt-2">
        <button type="button" onclick="closeEditOfficeModal()" class="px-3 py-2 text-xs rounded-lg border hover:bg-slate-100">Cancel</button>
        <button type="submit" class="bg-slate-900 hover:bg-slate-800 text-white px-4 py-2 rounded-lg text-xs font-semibold">Save Changes</button>
      </div>
    </form>
  </div>
</div>

<!-- MAIN OFFICE PORTAL -->
<div id="appView" class="hidden">
  <header class="bg-gradient-to-r from-red-800 via-red-700 to-red-800 text-white shadow-md">
    <div class="max-w-7xl mx-auto px-4 py-3 flex flex-wrap items-center justify-between gap-3">
      <div class="flex items-center gap-3">
        <div class="bg-white/15 border border-yellow-400/70 p-1.5 rounded-xl shadow-sm shrink-0">
          <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 36 36" class="w-7 h-7">
            <rect x="3" y="5" width="30" height="4" rx="2" fill="#facc15"/>
            <rect x="3" y="12" width="30" height="19" rx="3" fill="#ffffff"/>
            <path d="M5 14 L18 23.5 L31 14" fill="none" stroke="#b91c1c" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"/>
          </svg>
        </div>
        <div>
          <span id="officeHeaderTitle" class="font-bold text-base sm:text-lg tracking-tight block leading-snug">BPC Revenue & BNPL Management</span>
          <span id="userBadge" class="inline-block text-[11px] bg-black/25 border border-white/15 px-2.5 py-0.5 rounded-full text-amber-200"></span>
        </div>
      </div>
      <div class="flex items-center gap-2">
        <div class="flex items-center bg-white rounded-lg px-2 py-1 shadow-sm">
          <span class="text-[11px] font-bold text-slate-500 mr-1.5">FY</span>
          <select id="globalFY" class="text-slate-900 text-xs sm:text-sm font-bold bg-transparent focus:outline-none">
            <option value="2024-25">2024-25</option>
            <option value="2025-26">2025-26</option>
            <option value="2026-27" selected>2026-27</option>
          </select>
        </div>
        <button onclick="openChangePwdModal()" class="bg-white/15 hover:bg-white/25 border border-white/25 text-xs font-medium px-3 py-1.5 rounded-lg transition">Change Password</button>
        <button onclick="logout()" class="bg-red-950/70 hover:bg-red-950 border border-red-900 text-xs font-medium px-3 py-1.5 rounded-lg transition">Logout</button>
      </div>
    </div>
  </header>

  <nav class="bg-white border-b border-slate-200 sticky top-0 z-30">
    <div class="max-w-7xl mx-auto px-4 flex flex-wrap gap-1.5 py-2.5 text-xs sm:text-sm font-medium">
      <button onclick="showTab('dashboard')" class="tab-btn flex items-center gap-1.5 px-3.5 py-2 rounded-xl transition" data-tab="dashboard">
        <svg class="w-4 h-4" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path d="M3 13h8V3H3v10zm0 8h8v-6H3v6zm10 0h8V11h-8v10zm0-18v6h8V3h-8z"/></svg>
        Dashboard
      </button>
      <button onclick="showTab('upload')" class="tab-btn flex items-center gap-1.5 px-3.5 py-2 rounded-xl transition" data-tab="upload">
        <svg class="w-4 h-4" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M4 16v2a2 2 0 002 2h12a2 2 0 002-2v-2M12 4v12m0-12l-4 4m4-4l4 4"/></svg>
        Monthly Bill Upload
      </button>
      <button onclick="showTab('entries')" class="tab-btn flex items-center gap-1.5 px-3.5 py-2 rounded-xl transition" data-tab="entries">
        <svg class="w-4 h-4" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M9 12h6m-6 4h6m2 5H7a2 2 0 01-2-2V5a2 2 0 012-2h5.586a1 1 0 01.707.293l5.414 5.414a1 1 0 01.293.707V19a2 2 0 01-2 2z"/></svg>
        Billing Entries / Invoices
      </button>
      <button onclick="showTab('payments')" class="tab-btn flex items-center gap-1.5 px-3.5 py-2 rounded-xl transition" data-tab="payments">
        <svg class="w-4 h-4" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M17 9V7a2 2 0 00-2-2H5a2 2 0 00-2 2v6a2 2 0 002 2h2m2 4h10a2 2 0 002-2v-6a2 2 0 00-2-2H9a2 2 0 00-2 2v6a2 2 0 002 2zm7-5a2 2 0 11-4 0 2 2 0 014 0z"/></svg>
        BNPL Payments
      </button>
      <button onclick="showTab('dues')" class="tab-btn flex items-center gap-1.5 px-3.5 py-2 rounded-xl transition" data-tab="dues">
        <svg class="w-4 h-4" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M9 17v-2m3 2v-4m3 4v-6m2 10H7a2 2 0 01-2-2V5a2 2 0 012-2h5.586a1 1 0 01.707.293l5.414 5.414a1 1 0 01.293.707V19a2 2 0 01-2 2z"/></svg>
        FY Dues Report
      </button>
      <button onclick="showTab('custom')" class="tab-btn flex items-center gap-1.5 px-3.5 py-2 rounded-xl transition" data-tab="custom">
        <svg class="w-4 h-4" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M3 4a1 1 0 011-1h16a1 1 0 011 1v2.586a1 1 0 01-.293.707l-6.414 6.414a1 1 0 00-.293.707V17l-4 4v-6.586a1 1 0 00-.293-.707L3.293 7.293A1 1 0 013 6.586V4z"/></svg>
        Custom Report Builder
      </button>
    </div>
  </nav>

  <main class="max-w-7xl mx-auto p-4 sm:p-6 space-y-6">

    <!-- DASHBOARD -->
    <section id="tab-dashboard" class="tab-panel space-y-6">
      <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4" id="dashCards"></div>
      <div class="bg-white rounded-2xl shadow-sm border border-slate-200 overflow-hidden">
        <div class="px-5 py-4 border-b border-slate-100">
          <h2 class="font-semibold text-slate-800">Month-wise Revenue & Articles Summary</h2>
        </div>
        <div class="overflow-x-auto">
          <table class="w-full text-sm text-left tabular-nums">
            <thead class="bg-slate-100/80 text-slate-600 uppercase text-[11px] tracking-wider">
              <tr><th class="px-5 py-3">Month</th><th class="px-5 py-3 text-right">Articles</th><th class="px-5 py-3 text-right">Revenue (Rs.)</th></tr>
            </thead>
            <tbody id="dashMonthly" class="divide-y divide-slate-100"></tbody>
          </table>
        </div>
      </div>
    </section>

    <!-- MONTHLY BILL UPLOAD -->
    <section id="tab-upload" class="tab-panel hidden space-y-6">
      <div class="bg-white rounded-2xl shadow-sm border border-slate-200 p-6">
        <div class="flex items-start gap-3 mb-4">
          <div class="bg-red-100 text-red-700 p-2.5 rounded-xl shrink-0">
            <svg class="w-6 h-6" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M7 21h10a2 2 0 002-2V9.414a1 1 0 00-.293-.707l-5.414-5.414A1 1 0 0012.586 3H7a2 2 0 00-2 2v14a2 2 0 002 2z"/></svg>
          </div>
          <div>
            <h2 class="font-bold text-lg text-slate-900">Upload Customer PDF Bills (.pdf)</h2>
            <p class="text-xs text-slate-500 mt-0.5">Automatically extracts Customer, Contract, Invoice, Month, Articles, Product-wise Revenue, Rounded Discounts & GST. PDFs are not saved on server.</p>
          </div>
        </div>
        <form id="pdfUploadForm" class="bg-slate-50/80 border-2 border-dashed border-slate-300 hover:border-red-400 rounded-xl p-4 grid grid-cols-1 md:grid-cols-4 gap-4 items-end transition">
          <div class="md:col-span-3">
            <label class="block text-xs font-semibold text-slate-600 mb-1.5">Select Customer Bill PDFs (single or multiple)</label>
            <input id="pdfFiles" type="file" accept=".pdf" multiple required class="w-full bg-white border border-slate-300 rounded-lg px-3 py-2 text-sm" />
          </div>
          <button id="pdfUploadBtn" class="bg-red-700 hover:bg-red-800 text-white font-semibold py-2.5 px-4 rounded-xl text-sm shadow-sm transition">Parse & Save PDFs</button>
        </form>
        <p id="pdfUploadSummary" class="mt-3 text-sm"></p>
        <div id="pdfResultsWrap" class="hidden mt-4 overflow-x-auto rounded-xl border border-slate-200">
          <table class="w-full text-xs text-left tabular-nums">
            <thead class="bg-slate-100 text-slate-600 uppercase text-[11px]">
              <tr>
                <th class="p-2.5">File</th><th class="p-2.5">Status</th><th class="p-2.5">Customer</th>
                <th class="p-2.5">Invoice</th><th class="p-2.5">Month</th>
                <th class="p-2.5 text-right">Articles</th><th class="p-2.5 text-right">Discount</th>
                <th class="p-2.5 text-right">Amount</th><th class="p-2.5">Info</th>
              </tr>
            </thead>
            <tbody id="pdfResultsTable" class="divide-y divide-slate-100"></tbody>
          </table>
        </div>
      </div>

      <div class="bg-white rounded-2xl shadow-sm border border-slate-200 p-6">
        <div class="flex flex-wrap items-start justify-between gap-3 mb-4">
          <div class="flex items-start gap-3">
            <div class="bg-emerald-100 text-emerald-700 p-2.5 rounded-xl shrink-0">
              <svg class="w-6 h-6" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M3 10h18M3 14h18m-9-4v8m-7 0h14a2 2 0 002-2V8a2 2 0 00-2-2H5a2 2 0 00-2 2v8a2 2 0 002 2z"/></svg>
            </div>
            <div>
              <h2 class="font-bold text-lg text-slate-900">Upload Monthly Consolidated Excel (.xlsx)</h2>
              <p class="text-xs text-slate-500 mt-0.5">Imports Customer, Mail-Type Base Tariffs, CGST/SGST/IGST, and Discounts.</p>
            </div>
          </div>
          <button type="button" onclick="downloadMonthlyTemplate()" class="bg-slate-800 hover:bg-slate-900 text-white text-xs font-semibold px-4 py-2 rounded-xl shadow-sm transition">
            Download Excel Template
          </button>
        </div>
        <form id="uploadForm" class="bg-slate-50/80 border border-slate-200 rounded-xl p-4 grid grid-cols-1 md:grid-cols-4 gap-4 items-end">
          <div>
            <label class="block text-xs font-semibold text-slate-600 mb-1">Financial Year</label>
            <select id="upFY" class="w-full bg-white border border-slate-300 rounded-lg px-3 py-2 text-sm">
              <option value="2024-25">2024-25</option>
              <option value="2025-26">2025-26</option>
              <option value="2026-27" selected>2026-27</option>
            </select>
          </div>
          <div>
            <label class="block text-xs font-semibold text-slate-600 mb-1">Month</label>
            <select id="upMonth" class="w-full bg-white border border-slate-300 rounded-lg px-3 py-2 text-sm">
              <option>April</option><option>May</option><option>June</option>
              <option>July</option><option>August</option><option>September</option>
              <option>October</option><option selected>November</option><option>December</option>
              <option>January</option><option>February</option><option>March</option>
            </select>
          </div>
          <div>
            <label class="block text-xs font-semibold text-slate-600 mb-1">Excel File</label>
            <input id="upFile" type="file" accept=".xlsx,.xlsm" required class="w-full bg-white border border-slate-300 rounded-lg px-2 py-1.5 text-sm" />
          </div>
          <button class="bg-slate-900 hover:bg-slate-800 text-white font-semibold py-2.5 px-4 rounded-xl text-sm shadow-sm transition">Upload Excel</button>
        </form>
        <p id="uploadMsg" class="mt-3 text-sm"></p>
      </div>

      <div id="supUploadMonthReset" class="hidden bg-red-50/70 rounded-2xl border border-red-200 p-5 flex flex-wrap items-center justify-between gap-4">
        <div>
          <h3 class="font-bold text-red-900 text-sm">Delete Entire Month Data</h3>
          <p class="text-xs text-red-700 mt-0.5">Clear and re-upload an entire month's billing records.</p>
        </div>
        <button type="button" onclick="openDeleteMonthModal('upload')" class="bg-red-700 hover:bg-red-800 text-white text-xs font-semibold px-4 py-2.5 rounded-xl shadow-sm transition">
          Delete Whole Month
        </button>
      </div>
    </section>

    <!-- BILLING ENTRIES / INVOICES (NO ID COLUMN) -->
    <section id="tab-entries" class="tab-panel hidden space-y-4">
      <div class="bg-white rounded-2xl shadow-sm border border-slate-200 p-5">
        <div class="flex flex-wrap items-center justify-between gap-2 mb-4">
          <div>
            <h2 class="font-bold text-lg text-slate-900">Individual Billing Entries / Invoices</h2>
            <p class="text-xs text-slate-500">Search entries or manage monthly billing records.</p>
          </div>
          <button id="delMonthBtn" type="button" onclick="openDeleteMonthModal('entries')" class="hidden bg-red-600 hover:bg-red-700 text-white text-xs font-semibold px-3.5 py-2 rounded-xl shadow-sm transition">
            Delete Whole Month
          </button>
        </div>
        <form onsubmit="event.preventDefault(); loadEntries();" class="grid grid-cols-1 md:grid-cols-4 gap-3 items-end">
          <div>
            <label class="block text-xs font-semibold text-slate-600 mb-1">Month</label>
            <select id="entMonth" class="w-full border border-slate-300 rounded-lg px-2.5 py-2 text-sm">
              <option value="ALL">All Months</option>
              <option>April</option><option>May</option><option>June</option>
              <option>July</option><option>August</option><option>September</option>
              <option>October</option><option>November</option><option>December</option>
              <option>January</option><option>February</option><option>March</option>
            </select>
          </div>
          <div>
            <label class="block text-xs font-semibold text-slate-600 mb-1">Search (Customer / Contract / Invoice)</label>
            <input id="entSearch" type="text" placeholder="Type name, ID or invoice no..." class="w-full border border-slate-300 rounded-lg px-2.5 py-2 text-sm" />
          </div>
          <div id="entDeletedWrap" class="hidden pb-2">
            <label class="flex items-center gap-2 text-sm text-slate-700">
              <input id="entIncludeDeleted" type="checkbox" onchange="loadEntries()" class="rounded text-red-700" /> Show Deleted Entries
            </label>
          </div>
          <div>
            <button type="submit" class="bg-red-700 hover:bg-red-800 text-white px-4 py-2 rounded-xl text-sm font-semibold shadow-sm transition">Search Entries</button>
          </div>
        </form>
      </div>

      <div class="bg-white rounded-2xl shadow-sm border border-slate-200 overflow-hidden">
        <div class="overflow-x-auto">
          <table class="w-full text-xs sm:text-sm text-left tabular-nums">
            <thead class="bg-slate-100/80 text-slate-600 uppercase text-[11px] tracking-wider">
              <tr>
                <th class="p-3">Month</th><th class="p-3">Customer</th>
                <th class="p-3">Contract ID</th><th class="p-3">Cat / Type</th><th class="p-3">Invoice No.</th>
                <th class="p-3 text-right">Articles</th><th class="p-3 text-right">Amount (Rs.)</th>
                <th class="p-3">Status</th><th class="p-3">Action</th>
              </tr>
            </thead>
            <tbody id="entriesTable" class="divide-y divide-slate-100"></tbody>
          </table>
        </div>
      </div>
    </section>

    <!-- BNPL PAYMENTS -->
    <section id="tab-payments" class="tab-panel hidden space-y-6">
      <div class="bg-white rounded-2xl shadow-sm border border-slate-200 p-6">
        <h2 class="font-bold text-lg text-slate-900 mb-4">Enter BNPL Customer Payment (Single Entry)</h2>
        <form id="payForm" class="grid grid-cols-1 md:grid-cols-3 gap-4">
          <div>
            <label class="block text-xs font-semibold text-slate-600 mb-1">BNPL Customer / Contract</label>
            <select id="payContract" required class="w-full border border-slate-300 rounded-lg px-3 py-2 text-sm" onchange="updateCustomerBalancePreview()"></select>
            <p id="payBalanceHint" class="text-xs text-blue-700 font-medium mt-1"></p>
          </div>
          <div>
            <label class="block text-xs font-semibold text-slate-600 mb-1">Payment Date</label>
            <input id="payDate" type="date" required class="w-full border border-slate-300 rounded-lg px-3 py-2 text-sm" />
          </div>
          <div>
            <label class="block text-xs font-semibold text-slate-600 mb-1">Amount Paid (Rs.)</label>
            <input id="payAmount" type="number" step="0.01" required class="w-full border border-slate-300 rounded-lg px-3 py-2 text-sm" />
          </div>
          <div>
            <label class="block text-xs font-semibold text-slate-600 mb-1">Payment Mode</label>
            <select id="payMode" class="w-full border border-slate-300 rounded-lg px-3 py-2 text-sm">
              <option>NEFT/RTGS</option><option>Cheque</option><option>DD</option>
              <option>Online/UPI</option><option>Cash</option><option>Adjustment</option>
            </select>
          </div>
          <div>
            <label class="block text-xs font-semibold text-slate-600 mb-1">UTR / Cheque / Receipt No.</label>
            <input id="payRef" type="text" class="w-full border border-slate-300 rounded-lg px-3 py-2 text-sm" />
          </div>
          <div>
            <label class="block text-xs font-semibold text-slate-600 mb-1">Invoice No. (Optional)</label>
            <input id="payInvoice" type="text" class="w-full border border-slate-300 rounded-lg px-3 py-2 text-sm" />
          </div>
          <div class="md:col-span-2">
            <label class="block text-xs font-semibold text-slate-600 mb-1">Remarks</label>
            <input id="payRemarks" type="text" class="w-full border border-slate-300 rounded-lg px-3 py-2 text-sm" />
          </div>
          <div class="flex items-end">
            <button class="w-full bg-emerald-700 hover:bg-emerald-800 text-white font-semibold py-2.5 px-4 rounded-xl text-sm shadow-sm transition">Save Payment</button>
          </div>
        </form>
        <p id="payMsg" class="mt-2 text-sm"></p>
      </div>

      <div class="bg-white rounded-2xl shadow-sm border border-slate-200 p-6">
        <div class="flex flex-wrap items-center justify-between gap-3 mb-4">
          <div>
            <h2 class="font-bold text-lg text-slate-900">Bulk Upload BNPL Payments via Excel (.xlsx)</h2>
            <p class="text-xs text-slate-500">Mandatory columns (<span class="text-red-700 font-semibold">*</span>) are highlighted in Red in the template, with active Contract IDs on Sheet 2.</p>
          </div>
          <button type="button" onclick="downloadPaymentTemplate()" class="bg-slate-800 hover:bg-slate-900 text-white text-xs font-semibold px-4 py-2 rounded-xl shadow-sm transition">
            Download Excel Template
          </button>
        </div>
        <form id="payUploadForm" class="bg-slate-50/80 border border-slate-200 rounded-xl p-4 grid grid-cols-1 md:grid-cols-3 gap-4 items-end">
          <div class="md:col-span-2">
            <label class="block text-xs font-semibold text-slate-600 mb-1">Filled BNPL Payments Excel File (.xlsx)</label>
            <input id="payExcelFile" type="file" accept=".xlsx,.xlsm" required class="w-full bg-white border border-slate-300 rounded-lg px-2 py-1.5 text-sm" />
          </div>
          <button class="bg-blue-700 hover:bg-blue-800 text-white font-semibold py-2.5 px-4 rounded-xl text-sm shadow-sm transition">Upload Payments Excel</button>
        </form>
        <p id="payUploadMsg" class="mt-3 text-sm whitespace-pre-line"></p>
      </div>

      <div class="bg-white rounded-2xl shadow-sm border border-slate-200 overflow-hidden">
        <div class="p-5 border-b border-slate-100">
          <h2 class="font-bold text-lg text-slate-900">Recorded BNPL Payments</h2>
        </div>
        <div class="overflow-x-auto">
          <table class="w-full text-xs sm:text-sm text-left tabular-nums">
            <thead class="bg-slate-100/80 text-slate-600 uppercase text-[11px] tracking-wider">
              <tr>
                <th class="p-3">Date</th><th class="p-3">Customer</th><th class="p-3">Contract</th>
                <th class="p-3">Invoice No.</th><th class="p-3">Mode</th><th class="p-3">Ref No.</th>
                <th class="p-3 text-right">Amount</th><th class="p-3">Entered By</th><th class="p-3">Action</th>
              </tr>
            </thead>
            <tbody id="payTable" class="divide-y divide-slate-100"></tbody>
          </table>
        </div>
      </div>
    </section>

    <!-- FY DUES REPORT -->
    <section id="tab-dues" class="tab-panel hidden space-y-4">
      <div class="bg-white rounded-2xl shadow-sm border border-slate-200 p-6">
        <h2 class="font-bold text-lg text-slate-900 mb-4">Financial Year Customer-wise Dues Report</h2>
        <div class="grid grid-cols-1 md:grid-cols-6 gap-3 items-end">
          <div>
            <label class="block text-xs font-semibold text-slate-600 mb-1">Up to Billing Month</label>
            <select id="duesMonth" class="w-full border border-slate-300 rounded-lg px-2.5 py-2 text-sm">
              <option>April</option><option>May</option><option>June</option>
              <option>July</option><option>August</option><option>September</option>
              <option>October</option><option>November</option><option>December</option>
              <option>January</option><option>February</option><option selected>March</option>
            </select>
          </div>
          <div>
            <label class="block text-xs font-semibold text-slate-600 mb-1">Payments Up To Date</label>
            <input id="duesPayDate" type="date" class="w-full border border-slate-300 rounded-lg px-2.5 py-2 text-sm" />
          </div>
          <div>
            <label class="block text-xs font-semibold text-slate-600 mb-1">Account Type</label>
            <select id="duesType" class="w-full border border-slate-300 rounded-lg px-2.5 py-2 text-sm">
              <option value="BNPL" selected>BNPL Only</option>
              <option value="ALL">All Types</option>
              <option value="Advance">Advance</option>
              <option value="Advance COD">Advance COD</option>
            </select>
          </div>
          <div>
            <label class="block text-xs font-semibold text-slate-600 mb-1">Group By</label>
            <select id="duesGroup" class="w-full border border-slate-300 rounded-lg px-2.5 py-2 text-sm">
              <option value="contract">Contract ID</option>
              <option value="customer">Customer ID (Merged)</option>
            </select>
          </div>
          <label class="flex items-center gap-2 text-sm pb-2 text-slate-700">
            <input id="duesOnlyPending" type="checkbox" /> Only Non-Zero Dues
          </label>
          <div class="flex gap-2">
            <button onclick="loadDues()" class="bg-red-700 hover:bg-red-800 text-white px-3.5 py-2 rounded-xl text-sm font-semibold shadow-sm transition">Generate</button>
            <button onclick="exportDues()" class="bg-emerald-700 hover:bg-emerald-800 text-white px-3.5 py-2 rounded-xl text-sm font-semibold shadow-sm transition">Excel</button>
          </div>
        </div>
        <div id="duesSummary" class="mt-4 grid grid-cols-1 sm:grid-cols-3 gap-3 text-sm"></div>
      </div>

      <div class="bg-white rounded-2xl shadow-sm border border-slate-200 overflow-hidden">
        <div class="overflow-x-auto">
          <table class="w-full text-xs sm:text-sm text-left tabular-nums">
            <thead class="bg-slate-100/80 text-slate-600 uppercase text-[11px] tracking-wider">
              <tr>
                <th class="p-3">Customer Name</th><th class="p-3">Customer ID</th><th class="p-3">Contract ID</th>
                <th class="p-3">Cat</th><th class="p-3">Type</th><th class="p-3 text-right">Articles</th>
                <th class="p-3 text-right">Billed (Rs.)</th><th class="p-3 text-right">Paid (Rs.)</th>
                <th class="p-3 text-right">Dues (Rs.)</th>
              </tr>
            </thead>
            <tbody id="duesTable" class="divide-y divide-slate-100"></tbody>
          </table>
        </div>
      </div>
    </section>

    <!-- CUSTOM REPORT BUILDER -->
    <section id="tab-custom" class="tab-panel hidden space-y-4">
      <div class="bg-white rounded-2xl shadow-sm border border-slate-200 p-6 space-y-5">
        <div class="flex flex-wrap items-center justify-between gap-2">
          <div>
            <h2 class="font-bold text-lg text-slate-900">Custom Report Builder</h2>
            <p class="text-xs text-slate-500">Filter by Month & choose columns to view month-wise reports, sort, and export with Grand Totals.</p>
          </div>
          <div class="flex gap-2">
            <button onclick="loadCustomReport()" class="bg-red-700 hover:bg-red-800 text-white px-4 py-2 rounded-xl text-sm font-semibold shadow-sm transition">Run Report</button>
            <button onclick="exportCustomReport()" class="bg-emerald-700 hover:bg-emerald-800 text-white px-4 py-2 rounded-xl text-sm font-semibold shadow-sm transition">Export Excel</button>
          </div>
        </div>

        <div class="grid grid-cols-1 md:grid-cols-3 gap-3">
          <div>
            <label class="block text-xs font-semibold text-slate-600 mb-1">Group By (Rows)</label>
            <select id="custGroup" onchange="onCustGroupChange()" class="w-full border border-slate-300 rounded-lg px-2.5 py-2 text-sm font-medium">
              <option value="customer" selected>Customer (Merged)</option>
              <option value="contract">Contract ID</option>
              <option value="month">Month</option>
              <option value="mail_type">Mail Type Summary</option>
            </select>
          </div>
          <div>
            <label class="block text-xs font-semibold text-slate-600 mb-1">Customer / Invoice Search</label>
            <input id="custSearch" type="text" placeholder="Name / ID / Contract / Inv" class="w-full border border-slate-300 rounded-lg px-2.5 py-2 text-sm" />
          </div>
          <div class="flex items-end pb-2">
            <label class="flex items-center gap-2 text-xs font-semibold text-slate-700 cursor-pointer">
              <input id="custOnlyBilled" type="checkbox" class="rounded text-red-700" /> Hide Zero-Billing Rows
            </label>
          </div>
        </div>

        <div class="bg-slate-50 rounded-xl border border-slate-200 p-3.5">
          <div class="flex flex-wrap items-center justify-between gap-2 mb-2">
            <span class="text-xs font-bold uppercase tracking-wide text-slate-600">Select Month(s)</span>
            <div class="space-x-2 text-xs">
              <button type="button" onclick="toggleAllCustomMonths(true)" class="text-red-700 font-semibold hover:underline">All</button>
              <button type="button" onclick="toggleAllCustomMonths(false)" class="text-slate-600 hover:underline">Clear</button>
            </div>
          </div>
          <div id="customMonthsBox" class="flex flex-wrap gap-2"></div>
        </div>

        <div id="customColPickerWrap" class="bg-slate-50 rounded-xl border border-slate-200 p-3.5">
          <div class="flex flex-wrap items-center justify-between gap-2 mb-2.5">
            <span class="text-xs font-bold uppercase tracking-wide text-slate-600">Columns to Display & Export</span>
            <div class="flex flex-wrap gap-2 text-[11px]">
              <button type="button" onclick="applyColPreset('all')" class="px-2.5 py-1 rounded-lg bg-slate-800 text-white font-medium">Select All</button>
              <button type="button" onclick="applyColPreset('summary')" class="px-2.5 py-1 rounded-lg bg-white border border-slate-300 hover:bg-slate-100 font-medium">Summary Only</button>
              <button type="button" onclick="applyColPreset('mail')" class="px-2.5 py-1 rounded-lg bg-white border border-slate-300 hover:bg-slate-100 font-medium">Mail Types</button>
              <button type="button" onclick="applyColPreset('taxdisc')" class="px-2.5 py-1 rounded-lg bg-white border border-slate-300 hover:bg-slate-100 font-medium">GST & Discounts</button>
            </div>
          </div>
          <div id="customColsBox" class="grid grid-cols-2 sm:grid-cols-3 md:grid-cols-5 lg:grid-cols-6 gap-1.5 text-xs"></div>
        </div>

        <div id="mailTypeNote" class="hidden bg-slate-50 rounded-xl border border-slate-200 p-3.5 text-xs text-slate-600">
          Mail Type Summary displays <b>Month</b>, <b>Mail Type</b>, <b>Bills / Entries</b>, and <b>Base Revenue (Rs.)</b> month-wise for the selected month(s).
        </div>
      </div>

      <div class="bg-white rounded-2xl shadow-sm border border-slate-200 overflow-hidden">
        <div class="px-4 py-2.5 bg-slate-50 border-b border-slate-100 flex items-center justify-between text-xs text-slate-500">
          <span id="customRowCount">Click "Run Report" to load data.</span>
          <span>Tip: Click any column header to sort</span>
        </div>
        <div class="overflow-x-auto max-h-[65vh]">
          <table class="w-full text-xs text-left tabular-nums whitespace-nowrap" id="customTable"></table>
        </div>
      </div>
    </section>

  </main>
</div>

<!-- CHANGE PASSWORD MODAL -->
<div id="changePwdModal" class="hidden fixed inset-0 bg-black/50 flex items-center justify-center p-4 z-50">
  <div class="bg-white rounded-2xl shadow-xl p-6 w-full max-w-sm">
    <div class="flex items-center justify-between mb-4">
      <h3 class="text-lg font-bold text-slate-800">Change Password</h3>
      <button type="button" onclick="closeChangePwdModal()" class="text-slate-400 hover:text-slate-700 text-xl leading-none">&times;</button>
    </div>
    <form id="changePwdForm" class="space-y-3">
      <div>
        <label class="block text-xs font-medium mb-1">Current Password</label>
        <input id="cpOld" type="password" required class="w-full border rounded-lg px-3 py-2 text-sm" />
      </div>
      <div>
        <label class="block text-xs font-medium mb-1">New Password (min 6 characters)</label>
        <input id="cpNew" type="password" minlength="6" required class="w-full border rounded-lg px-3 py-2 text-sm" />
      </div>
      <div>
        <label class="block text-xs font-medium mb-1">Confirm New Password</label>
        <input id="cpConfirm" type="password" minlength="6" required class="w-full border rounded-lg px-3 py-2 text-sm" />
      </div>
      <p id="cpMsg" class="text-xs hidden"></p>
      <div class="flex justify-end gap-2 pt-2">
        <button type="button" onclick="closeChangePwdModal()" class="px-3 py-2 text-xs rounded-lg border hover:bg-slate-100">Cancel</button>
        <button type="submit" class="bg-red-700 hover:bg-red-800 text-white px-4 py-2 rounded-lg text-xs font-semibold">Update Password</button>
      </div>
    </form>
  </div>
</div>

<!-- DELETE CONFIRMATION MODAL -->
<div id="supDeleteModal" class="hidden fixed inset-0 bg-black/50 flex items-center justify-center p-4 z-50">
  <div class="bg-white rounded-2xl shadow-xl p-6 w-full max-w-md border-t-4 border-red-700">
    <div class="flex items-center justify-between mb-3">
      <h3 class="text-lg font-bold text-slate-800">Confirm Deletion</h3>
      <button type="button" onclick="closeSupDeleteModal()" class="text-slate-400 hover:text-slate-700 text-xl leading-none">&times;</button>
    </div>
    <p id="sdSummary" class="text-xs text-slate-600 bg-slate-50 border rounded-lg p-2.5 mb-3"></p>
    <div id="sdMonthSelectWrap" class="hidden grid grid-cols-2 gap-3 mb-3">
      <div>
        <label class="block text-xs font-semibold text-slate-600 mb-1">Financial Year</label>
        <select id="sdFYSelect" class="w-full border border-slate-300 rounded-lg px-3 py-2 text-sm">
          <option value="2024-25">2024-25</option>
          <option value="2025-26">2025-26</option>
          <option value="2026-27" selected>2026-27</option>
        </select>
      </div>
      <div>
        <label class="block text-xs font-semibold text-slate-600 mb-1">Month to Delete</label>
        <select id="sdMonthSelect" class="w-full border border-slate-300 rounded-lg px-3 py-2 text-sm">
          <option>April</option><option>May</option><option>June</option>
          <option>July</option><option>August</option><option>September</option>
          <option>October</option><option>November</option><option>December</option>
          <option>January</option><option>February</option><option>March</option>
        </select>
      </div>
    </div>
    <form id="supDeleteForm" class="space-y-3">
      <div id="sdReasonWrap">
        <label class="block text-xs font-medium mb-1">Deletion Reason</label>
        <input id="sdReason" type="text" required minlength="3" placeholder="e.g. Wrong invoice / duplicate entry" class="w-full border rounded-lg px-3 py-2 text-sm" />
      </div>
      <div>
        <label class="block text-xs font-medium mb-1">Confirm Password</label>
        <input id="sdPassword" type="password" required placeholder="Enter your password" class="w-full border rounded-lg px-3 py-2 text-sm" />
      </div>
      <p id="sdErr" class="text-xs text-red-600 font-medium hidden"></p>
      <div class="flex justify-end gap-2 pt-2">
        <button type="button" onclick="closeSupDeleteModal()" class="px-3 py-2 text-xs rounded-lg border hover:bg-slate-100">Cancel</button>
        <button type="submit" class="bg-red-700 hover:bg-red-800 text-white px-4 py-2 rounded-lg text-xs font-semibold">Confirm Delete</button>
      </div>
    </form>
  </div>
</div>

<script>
let token = localStorage.getItem("bpc_token");
let currentUser = JSON.parse(localStorage.getItem("bpc_user") || "null");

const fmt = (n) => Number(n || 0).toLocaleString("en-IN", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const fmtInt = (n) => Number(n || 0).toLocaleString("en-IN");

const FY_MONTHS = ["April","May","June","July","August","September","October","November","December","January","February","March"];
const MONTH_HIDDEN_COLS = new Set(["customer_name", "category", "customer_id", "contract_id", "account_type", "invoice_number"]);

const CUSTOM_COL_DEFS = [
  { key: "month_name", label: "Month", num: false, def: true },
  { key: "customer_name", label: "Customer Name", num: false, def: true },
  { key: "category", label: "Category", num: false, def: true },
  { key: "customer_id", label: "Customer ID", num: false, def: true },
  { key: "contract_id", label: "Contract ID", num: false, def: true },
  { key: "account_type", label: "Type", num: false, def: true },
  { key: "invoice_number", label: "Invoice Number", num: false, def: true },
  { key: "invoice_count", label: "Invoices", num: true, def: false },
  { key: "articles", label: "Articles", num: true, def: true },
  { key: "total_amount", label: "Amount (Rs.)", num: true, def: true },
  { key: "base_tariff", label: "Base Tariff (Rs.)", num: true, def: true },
  { key: "rev_24_sp_doc", label: "24 SPEEDPOST DOC", num: true, def: true },
  { key: "rev_24_sp_parcel", label: "24 SPEEDPOST PARCEL", num: true, def: true },
  { key: "rev_24_spp_parspl", label: "24 SPP PARSPL", num: true, def: true },
  { key: "rev_48_sp_doc", label: "48 SPEEDPOST DOC", num: true, def: true },
  { key: "rev_business_parcel", label: "BUSINESS PARCEL", num: true, def: true },
  { key: "rev_fgn_air_parcel", label: "FGN AIR PARCEL", num: true, def: true },
  { key: "rev_fgn_sp_doc", label: "FGN SP DOCUMENT", num: true, def: true },
  { key: "rev_fgn_sp_merch", label: "FGN SP MERCHANDISE", num: true, def: true },
  { key: "rev_parcel", label: "PARCEL", num: true, def: true },
  { key: "rev_sp_inland_doc", label: "SP INLAND DOC", num: true, def: true },
  { key: "rev_sp_inland_parcel", label: "SP INLAND PARCEL", num: true, def: true },
  { key: "cgst", label: "CGST", num: true, def: true },
  { key: "sgst", label: "SGST", num: true, def: true },
  { key: "igst", label: "IGST", num: true, def: true },
  { key: "total_gst", label: "Total GST", num: true, def: false },
  { key: "disc_business_parcel", label: "DISC BUSINESS PARCEL", num: true, def: true },
  { key: "disc_sp_inland_doc", label: "DISC SP INLAND DOC", num: true, def: true },
  { key: "disc_sp_inland_parcel", label: "DISC SP INLAND PARCEL", num: true, def: true },
  { key: "total_discount", label: "Total Discount", num: true, def: false },
];

function onCustGroupChange() {
  const grp = document.getElementById("custGroup").value;
  const isMail = grp === "mail_type";
  const isMonth = grp === "month";

  document.getElementById("customColPickerWrap").classList.toggle("hidden", isMail);
  document.getElementById("mailTypeNote").classList.toggle("hidden", !isMail);

  document.querySelectorAll(".pc-wrap").forEach(el => {
    const key = el.dataset.colkey;
    el.classList.toggle("hidden", isMonth && MONTH_HIDDEN_COLS.has(key));
  });

  if (isMonth) {
    const invChk = document.querySelector('.pc-chk[value="invoice_count"]');
    if (invChk) invChk.checked = true;
  }
}

function initCustomControls() {
  document.getElementById("customMonthsBox").innerHTML = FY_MONTHS.map(m => `
    <label class="inline-flex items-center gap-1.5 bg-white border border-slate-200 px-2.5 py-1 rounded-lg text-xs cursor-pointer hover:border-red-400">
      <input type="checkbox" class="pm-chk rounded text-red-700" value="${m}" checked /> ${m.slice(0, 3)}
    </label>
  `).join("");

  document.getElementById("customColsBox").innerHTML = CUSTOM_COL_DEFS.map(c => `
    <label data-colkey="${c.key}" class="pc-wrap inline-flex items-center gap-1.5 bg-white border border-slate-200 px-2 py-1 rounded-lg cursor-pointer hover:border-red-400 truncate">
      <input type="checkbox" class="pc-chk rounded text-red-700" value="${c.key}" ${c.def ? "checked" : ""} onchange="renderCustomTable()" />
      <span class="truncate" title="${c.label}">${c.label}</span>
    </label>
  `).join("");

  onCustGroupChange();
}

function toggleAllCustomMonths(checked) {
  document.querySelectorAll(".pm-chk").forEach(cb => cb.checked = checked);
}

function applyColPreset(preset) {
  const summaryKeys = new Set(["month_name","customer_name","category","customer_id","contract_id","account_type","invoice_count","articles","total_amount","base_tariff","total_gst","total_discount"]);
  const mailKeys = new Set(["month_name","customer_name","category","articles","total_amount","base_tariff","rev_24_sp_doc","rev_24_sp_parcel","rev_24_spp_parspl","rev_48_sp_doc","rev_business_parcel","rev_fgn_air_parcel","rev_fgn_sp_doc","rev_fgn_sp_merch","rev_parcel","rev_sp_inland_doc","rev_sp_inland_parcel"]);
  const taxDiscKeys = new Set(["month_name","customer_name","category","contract_id","invoice_number","articles","total_amount","base_tariff","cgst","sgst","igst","total_gst","disc_business_parcel","disc_sp_inland_doc","disc_sp_inland_parcel","total_discount"]);

  document.querySelectorAll(".pc-chk").forEach(cb => {
    if (preset === "all") cb.checked = true;
    else if (preset === "summary") cb.checked = summaryKeys.has(cb.value);
    else if (preset === "mail") cb.checked = mailKeys.has(cb.value);
    else if (preset === "taxdisc") cb.checked = taxDiscKeys.has(cb.value);
  });
  renderCustomTable();
}

async function api(url, opts = {}) {
  opts.headers = opts.headers || {};
  if (token) opts.headers["Authorization"] = "Bearer " + token;
  const res = await fetch(url, opts);
  if (res.status === 401) { logout(); throw new Error("Session expired"); }
  if (!res.ok) {
    const err = await res.json().catch(() => ({ detail: res.statusText }));
    throw new Error(err.detail || "Request failed");
  }
  return res;
}

document.getElementById("loginForm").onsubmit = async (e) => {
  e.preventDefault();
  const fd = new FormData();
  fd.append("username", document.getElementById("loginUser").value);
  fd.append("password", document.getElementById("loginPass").value);
  try {
    const res = await fetch("/api/login", { method: "POST", body: fd });
    const data = await res.json();
    if (!res.ok) throw new Error(data.detail);
    token = data.token;
    currentUser = data.user;
    localStorage.setItem("bpc_token", token);
    localStorage.setItem("bpc_user", JSON.stringify(currentUser));
    initApp();
  } catch (err) {
    const el = document.getElementById("loginErr");
    el.textContent = err.message;
    el.classList.remove("hidden");
  }
};

function logout() {
  localStorage.removeItem("bpc_token");
  localStorage.removeItem("bpc_user");
  location.reload();
}

function openChangePwdModal() {
  document.getElementById("changePwdForm").reset();
  const msg = document.getElementById("cpMsg");
  msg.classList.add("hidden");
  msg.textContent = "";
  document.getElementById("changePwdModal").classList.remove("hidden");
}

function closeChangePwdModal() {
  document.getElementById("changePwdModal").classList.add("hidden");
}

document.getElementById("changePwdForm").onsubmit = async (e) => {
  e.preventDefault();
  const oldPwd = document.getElementById("cpOld").value;
  const newPwd = document.getElementById("cpNew").value;
  const confirmPwd = document.getElementById("cpConfirm").value;
  const msg = document.getElementById("cpMsg");

  if (newPwd !== confirmPwd) {
    msg.textContent = "New password and Confirm password do not match.";
    msg.className = "text-xs text-red-600 font-medium";
    msg.classList.remove("hidden");
    return;
  }

  const fd = new FormData();
  fd.append("old_password", oldPwd);
  fd.append("new_password", newPwd);

  try {
    const res = await (await api("/api/change-password", { method: "POST", body: fd })).json();
    msg.textContent = res.message || "Password updated successfully!";
    msg.className = "text-xs text-green-700 font-medium";
    msg.classList.remove("hidden");
    document.getElementById("changePwdForm").reset();
    setTimeout(() => closeChangePwdModal(), 1200);
  } catch (err) {
    msg.textContent = err.message;
    msg.className = "text-xs text-red-600 font-medium";
    msg.classList.remove("hidden");
  }
};

// ---------------- SUPER ADMIN LOGIC ----------------
const saOfficeCache = {};
const saUserCache = {};
let editingOfficeId = null;

async function loadSuperAdmin() {
  const [offices, users] = await Promise.all([
    (await api("/api/admin/offices")).json(),
    (await api("/api/admin/users")).json(),
  ]);

  document.getElementById("saUserOffice").innerHTML = offices
    .filter(o => o.is_active === 1)
    .map(o => `<option value="${o.office_id}">${o.office_name} (${o.office_id})</option>`)
    .join("");

  document.getElementById("saOfficeTable").innerHTML = offices.map((o, idx) => {
    saOfficeCache[idx] = o;
    return `
    <tr class="hover:bg-slate-50 ${o.is_active ? '' : 'bg-red-50 text-slate-400'}">
      <td class="p-2.5 font-mono font-semibold">${o.office_id}</td>
      <td class="p-2.5 font-medium">${o.office_name}</td>
      <td class="p-2.5 text-right">${o.user_count}</td>
      <td class="p-2.5 text-right">${o.customer_count}</td>
      <td class="p-2.5 text-right">${o.active_records}</td>
      <td class="p-2.5"><span class="px-2 py-0.5 rounded-full text-xs ${o.is_active ? 'bg-green-100 text-green-800' : 'bg-red-200 text-red-900'}">${o.is_active ? 'ACTIVE' : 'DISABLED'}</span></td>
      <td class="p-2.5 text-xs">${o.created_at}</td>
      <td class="p-2.5 space-x-3 whitespace-nowrap">
        <button onclick="openEditOfficeModal(${idx})" class="text-xs underline text-slate-800 font-medium">Edit</button>
        <button onclick="toggleOffice(${idx})" class="text-xs underline text-blue-700">${o.is_active ? 'Disable' : 'Enable'}</button>
      </td>
    </tr>`;
  }).join("");

  document.getElementById("saUserTable").innerHTML = users.map(u => {
    saUserCache[u.id] = u;
    return `
    <tr class="hover:bg-slate-50 ${u.is_active ? '' : 'bg-red-50 text-slate-400'}">
      <td class="p-2.5 font-medium">${u.office_name || u.office_id}</td>
      <td class="p-2.5 font-mono">${u.username}</td>
      <td class="p-2.5">${u.full_name}</td>
      <td class="p-2.5 uppercase text-xs font-semibold">${u.role}</td>
      <td class="p-2.5"><span class="px-2 py-0.5 rounded-full text-xs ${u.is_active ? 'bg-green-100 text-green-800' : 'bg-red-200 text-red-900'}">${u.is_active ? 'ACTIVE' : 'DISABLED'}</span></td>
      <td class="p-2.5 space-x-3 whitespace-nowrap">
        <button onclick="resetOfficeUserPwd(${u.id})" class="text-xs underline text-amber-700">Reset Password</button>
        <button onclick="toggleOfficeUser(${u.id})" class="text-xs underline text-blue-700">${u.is_active ? 'Disable' : 'Enable'}</button>
        <button onclick="deleteOfficeUser(${u.id})" class="text-xs underline text-red-700 font-medium">Delete</button>
      </td>
    </tr>`;
  }).join("") || `<tr><td colspan="6" class="p-4 text-center text-slate-400">No office users created yet.</td></tr>`;
}

function openEditOfficeModal(idx) {
  const o = saOfficeCache[idx];
  if (!o) return;
  editingOfficeId = o.office_id;
  document.getElementById("eoCode").value = o.office_id;
  document.getElementById("eoName").value = o.office_name;
  const errEl = document.getElementById("eoErr");
  errEl.classList.add("hidden");
  errEl.textContent = "";
  document.getElementById("saEditOfficeModal").classList.remove("hidden");
}

function closeEditOfficeModal() {
  editingOfficeId = null;
  document.getElementById("saEditOfficeModal").classList.add("hidden");
}

document.getElementById("saEditOfficeForm").onsubmit = async (e) => {
  e.preventDefault();
  if (!editingOfficeId) return;
  const errEl = document.getElementById("eoErr");
  errEl.classList.add("hidden");

  const fd = new FormData();
  fd.append("office_code", document.getElementById("eoCode").value);
  fd.append("office_name", document.getElementById("eoName").value);

  try {
    const res = await (await api(`/api/admin/offices/${encodeURIComponent(editingOfficeId)}/update`, { method: "POST", body: fd })).json();
    closeEditOfficeModal();
    alert(res.message);
    loadSuperAdmin();
  } catch (err) {
    errEl.textContent = err.message;
    errEl.classList.remove("hidden");
  }
};

document.getElementById("saOfficeForm").onsubmit = async (e) => {
  e.preventDefault();
  const msg = document.getElementById("saOffMsg");
  const fd = new FormData();
  fd.append("office_name", document.getElementById("saOffName").value);
  fd.append("office_code", document.getElementById("saOffCode").value);
  try {
    const res = await (await api("/api/admin/offices", { method: "POST", body: fd })).json();
    msg.textContent = res.message;
    msg.className = "text-xs text-green-700 font-medium";
    document.getElementById("saOfficeForm").reset();
    loadSuperAdmin();
  } catch (err) {
    msg.textContent = err.message;
    msg.className = "text-xs text-red-600 font-medium";
  }
};

document.getElementById("saUserForm").onsubmit = async (e) => {
  e.preventDefault();
  const msg = document.getElementById("saUserMsg");
  const fd = new FormData();
  fd.append("office_id", document.getElementById("saUserOffice").value);
  fd.append("username", document.getElementById("saUsername").value);
  fd.append("role", document.getElementById("saUserRole").value);
  fd.append("full_name", document.getElementById("saUserFull").value);
  fd.append("password", document.getElementById("saUserPass").value);
  try {
    const res = await (await api("/api/admin/users", { method: "POST", body: fd })).json();
    msg.textContent = res.message;
    msg.className = "text-xs text-green-700 font-medium";
    document.getElementById("saUserForm").reset();
    document.getElementById("saUserPass").value = "Dop@1234";
    loadSuperAdmin();
  } catch (err) {
    msg.textContent = err.message;
    msg.className = "text-xs text-red-600 font-medium";
  }
};

async function toggleOffice(idx) {
  const o = saOfficeCache[idx];
  if (!o) return;
  await api(`/api/admin/offices/${encodeURIComponent(o.office_id)}/toggle`, { method: "POST" });
  loadSuperAdmin();
}

async function toggleOfficeUser(userId) {
  await api(`/api/admin/users/${userId}/toggle`, { method: "POST" });
  loadSuperAdmin();
}

async function resetOfficeUserPwd(userId) {
  const u = saUserCache[userId];
  const pwd = prompt(`Enter new password for '${u ? u.username : userId}' (min 6 characters):`, "Dop@1234");
  if (!pwd) return;
  const fd = new FormData();
  fd.append("new_password", pwd);
  try {
    const res = await (await api(`/api/admin/users/${userId}/reset-password`, { method: "POST", body: fd })).json();
    alert(res.message);
  } catch (err) {
    alert(err.message);
  }
}

async function deleteOfficeUser(userId) {
  const u = saUserCache[userId];
  const label = u ? `${u.username} (${u.role}, ${u.office_name || u.office_id})` : `#${userId}`;
  if (!confirm(`Are you sure you want to permanently DELETE user ${label}?`)) return;
  try {
    const res = await (await api(`/api/admin/users/${userId}/delete`, { method: "POST" })).json();
    alert(res.message);
    loadSuperAdmin();
  } catch (err) {
    alert(err.message);
  }
}

// ---------------- DELETE MODAL LOGIC ----------------
const deleteSummaryCache = {};
let pendingDeleteAction = null;

function openDeleteByKey(type, id) {
  openSupDeleteModal(type, id, deleteSummaryCache[`${type}_${id}`] || `${type} #${id}`);
}

function openDeleteMonthModal(sourceTab) {
  const fy = sourceTab === "upload"
    ? document.getElementById("upFY").value
    : document.getElementById("globalFY").value;
  pendingDeleteAction = { type: "month", id: fy };
  document.getElementById("sdSummary").textContent = "Delete ALL billing entries (PDF & Excel) for the selected Financial Year & Month.";
  document.getElementById("sdMonthSelectWrap").classList.remove("hidden");
  document.getElementById("sdReasonWrap").classList.remove("hidden");
  document.getElementById("sdReason").required = true;
  document.getElementById("sdFYSelect").value = fy;

  const curMonth = sourceTab === "upload"
    ? document.getElementById("upMonth").value
    : document.getElementById("entMonth").value;
  if (curMonth && curMonth !== "ALL") {
    document.getElementById("sdMonthSelect").value = curMonth;
  }
  document.getElementById("supDeleteForm").reset();
  const errEl = document.getElementById("sdErr");
  errEl.classList.add("hidden");
  errEl.textContent = "";
  document.getElementById("supDeleteModal").classList.remove("hidden");
}

function openSupDeleteModal(type, id, summaryText) {
  pendingDeleteAction = { type, id };
  const isPay = type === "payment";
  document.getElementById("sdMonthSelectWrap").classList.add("hidden");
  document.getElementById("sdReasonWrap").classList.toggle("hidden", isPay);
  document.getElementById("sdReason").required = !isPay;
  document.getElementById("sdSummary").textContent = summaryText;
  document.getElementById("supDeleteForm").reset();
  const errEl = document.getElementById("sdErr");
  errEl.classList.add("hidden");
  errEl.textContent = "";
  document.getElementById("supDeleteModal").classList.remove("hidden");
}

function closeSupDeleteModal() {
  pendingDeleteAction = null;
  document.getElementById("supDeleteModal").classList.add("hidden");
}

document.getElementById("supDeleteForm").onsubmit = async (e) => {
  e.preventDefault();
  if (!pendingDeleteAction) return;
  const { type, id } = pendingDeleteAction;
  const errEl = document.getElementById("sdErr");
  errEl.classList.add("hidden");

  const fd = new FormData();
  if (type !== "payment") {
    fd.append("reason", document.getElementById("sdReason").value);
  }
  fd.append("supervisor_password", document.getElementById("sdPassword").value);

  let url = "";
  if (type === "record") url = `/api/records/${id}/delete`;
  else if (type === "payment") url = `/api/payments/${id}/delete`;
  else if (type === "month") {
    url = "/api/months/delete";
    fd.append("financial_year", document.getElementById("sdFYSelect").value);
    fd.append("month_name", document.getElementById("sdMonthSelect").value);
  }

  try {
    const res = await (await api(url, { method: "POST", body: fd })).json();
    closeSupDeleteModal();
    alert(res.message);
    if (type === "record" || type === "month") {
      if (activeTab === "entries") loadEntries();
      if (activeTab === "dashboard") loadDashboard();
    }
    if (type === "payment") loadPaymentsView();
  } catch (err) {
    errEl.textContent = err.message;
    errEl.classList.remove("hidden");
  }
};

function initApp() {
  document.getElementById("loginView").classList.add("hidden");
  if (currentUser.role === "superadmin") {
    document.getElementById("appView").classList.add("hidden");
    document.getElementById("superAdminView").classList.remove("hidden");
    document.getElementById("saBadge").textContent = currentUser.username;
    loadSuperAdmin();
    return;
  }

  document.getElementById("superAdminView").classList.add("hidden");
  document.getElementById("appView").classList.remove("hidden");
  const offName = currentUser.office_name || "BPC";
  document.getElementById("officeHeaderTitle").textContent = `${offName} — BPC Revenue & BNPL Management`;
  document.getElementById("userBadge").textContent = currentUser.full_name;
  if (currentUser.role === "supervisor") {
    document.getElementById("entDeletedWrap").classList.remove("hidden");
    document.getElementById("delMonthBtn").classList.remove("hidden");
    document.getElementById("supUploadMonthReset").classList.remove("hidden");
  }
  initCustomControls();
  document.getElementById("payDate").valueAsDate = new Date();
  document.getElementById("globalFY").onchange = () => showTab(activeTab);
  showTab("dashboard");
}

let activeTab = "dashboard";
function showTab(name) {
  activeTab = name;
  document.querySelectorAll(".tab-panel").forEach(p => p.classList.add("hidden"));
  document.getElementById("tab-" + name).classList.remove("hidden");
  document.querySelectorAll(".tab-btn").forEach(b => {
    b.className = b.dataset.tab === name
      ? "tab-btn flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-red-700 text-white shadow-sm transition"
      : "tab-btn flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-slate-600 hover:bg-slate-100 hover:text-slate-900 transition";
  });
  if (name === "dashboard") loadDashboard();
  if (name === "entries") loadEntries();
  if (name === "payments") loadPaymentsView();
  if (name === "dues") loadDues();
  if (name === "custom") loadCustomReport();
}

async function loadDashboard() {
  const fy = document.getElementById("globalFY").value;
  const data = await (await api(`/api/dashboard?financial_year=${fy}`)).json();
  document.getElementById("dashCards").innerHTML = `
    <div class="bg-white p-5 rounded-2xl shadow-sm border border-slate-200 border-l-4 border-l-slate-700">
      <div class="text-xs font-semibold uppercase tracking-wide text-slate-500">Total Revenue (FY ${fy})</div>
      <div class="text-2xl font-bold text-slate-900 mt-1.5 tabular-nums">₹ ${fmt(data.total_revenue)}</div>
    </div>
    <div class="bg-white p-5 rounded-2xl shadow-sm border border-slate-200 border-l-4 border-l-amber-500">
      <div class="text-xs font-semibold uppercase tracking-wide text-slate-500">Total Articles</div>
      <div class="text-2xl font-bold text-slate-900 mt-1.5 tabular-nums">${fmtInt(data.total_articles)}</div>
    </div>
    <div class="bg-white p-5 rounded-2xl shadow-sm border border-slate-200 border-l-4 border-l-blue-600">
      <div class="text-xs font-semibold uppercase tracking-wide text-slate-500">BNPL Billed / Paid</div>
      <div class="text-lg font-bold text-blue-700 mt-1.5 tabular-nums">₹ ${fmt(data.bnpl_billed)} / ₹ ${fmt(data.bnpl_paid)}</div>
    </div>
    <div class="bg-white p-5 rounded-2xl shadow-sm border border-slate-200 border-l-4 border-l-red-600">
      <div class="text-xs font-semibold uppercase tracking-wide text-slate-500">BNPL Outstanding Dues</div>
      <div class="text-2xl font-bold text-red-700 mt-1.5 tabular-nums">₹ ${fmt(data.bnpl_dues)}</div>
    </div>
  `;
  document.getElementById("dashMonthly").innerHTML = data.monthly.map(m => `
    <tr class="hover:bg-slate-50">
      <td class="px-5 py-3 font-medium text-slate-800">${m.month_name}</td>
      <td class="px-5 py-3 text-right">${fmtInt(m.articles)}</td>
      <td class="px-5 py-3 text-right font-semibold text-slate-900">₹ ${fmt(m.revenue)}</td>
    </tr>
  `).join("") || `<tr><td colspan="3" class="p-6 text-center text-slate-400">No data uploaded for FY ${fy} yet.</td></tr>`;
}

// BULK PDF UPLOAD
document.getElementById("pdfUploadForm").onsubmit = async (e) => {
  e.preventDefault();
  const files = document.getElementById("pdfFiles").files;
  if (!files.length) return;
  const summaryEl = document.getElementById("pdfUploadSummary");
  const wrap = document.getElementById("pdfResultsWrap");
  const btn = document.getElementById("pdfUploadBtn");

  btn.disabled = true;
  btn.textContent = "Reading PDFs...";
  summaryEl.textContent = `Parsing ${files.length} PDF bill(s) in memory...`;
  summaryEl.className = "mt-3 text-sm text-blue-700 font-medium";
  wrap.classList.add("hidden");

  const fd = new FormData();
  for (let i = 0; i < files.length; i++) {
    fd.append("files", files[i]);
  }

  try {
    const res = await (await api("/api/upload-pdfs", { method: "POST", body: fd })).json();
    summaryEl.textContent = `Done! Saved: ${res.saved} | Skipped (Duplicate): ${res.skipped} | Failed: ${res.failed} | Total Saved Amount: ₹ ${fmt(res.total_amount)}`;
    summaryEl.className = `mt-3 text-sm font-semibold ${res.failed > 0 ? 'text-amber-700' : 'text-emerald-700'}`;

    document.getElementById("pdfResultsTable").innerHTML = res.results.map(r => {
      const badge = r.status === "SAVED"
        ? "bg-emerald-100 text-emerald-800"
        : (r.status === "SKIPPED" ? "bg-amber-100 text-amber-800" : "bg-red-100 text-red-800");
      return `
      <tr class="hover:bg-slate-50">
        <td class="p-2.5">${r.filename}</td>
        <td class="p-2.5"><span class="px-2 py-0.5 rounded-full font-semibold ${badge}">${r.status}</span></td>
        <td class="p-2.5 font-medium">${r.customer || '-'}</td>
        <td class="p-2.5">${r.invoice || '-'}</td>
        <td class="p-2.5">${r.month || '-'}</td>
        <td class="p-2.5 text-right">${r.articles != null ? fmtInt(r.articles) : '-'}</td>
        <td class="p-2.5 text-right">${r.discount != null ? '₹ ' + fmtInt(r.discount) : '-'}</td>
        <td class="p-2.5 text-right font-semibold">${r.amount != null ? '₹ ' + fmt(r.amount) : '-'}</td>
        <td class="p-2.5">${r.message}</td>
      </tr>`;
    }).join("");
    wrap.classList.remove("hidden");
    document.getElementById("pdfUploadForm").reset();
  } catch (err) {
    summaryEl.textContent = err.message;
    summaryEl.className = "mt-3 text-sm text-red-600 font-medium";
  } finally {
    btn.disabled = false;
    btn.textContent = "Parse & Save PDFs";
  }
};

function downloadMonthlyTemplate() {
  downloadExcel("/api/upload/template", "Monthly_Billing_Template.xlsx");
}

document.getElementById("uploadForm").onsubmit = async (e) => {
  e.preventDefault();
  const msg = document.getElementById("uploadMsg");
  msg.textContent = "Processing Excel...";
  msg.className = "mt-3 text-sm text-blue-700";
  const fd = new FormData();
  fd.append("financial_year", document.getElementById("upFY").value);
  fd.append("month_name", document.getElementById("upMonth").value);
  fd.append("file", document.getElementById("upFile").files[0]);
  try {
    const res = await (await api("/api/upload", { method: "POST", body: fd })).json();
    msg.textContent = `${res.message} — Rows: ${res.row_count}, New Contracts: ${res.new_customers}, Revenue: ₹ ${fmt(res.total_amount)}`;
    msg.className = "mt-3 text-sm text-emerald-700 font-medium";
    document.getElementById("uploadForm").reset();
  } catch (err) {
    msg.textContent = err.message;
    msg.className = "mt-3 text-sm text-red-600 font-medium";
  }
};

async function loadEntries() {
  const fy = document.getElementById("globalFY").value;
  const m = document.getElementById("entMonth").value;
  const q = encodeURIComponent(document.getElementById("entSearch").value);
  const incDel = document.getElementById("entIncludeDeleted").checked;
  const rows = await (await api(`/api/records?financial_year=${fy}&month_name=${m}&search=${q}&include_deleted=${incDel}`)).json();
  const isSup = currentUser.role === "supervisor";

  document.getElementById("entriesTable").innerHTML = rows.map(r => {
    deleteSummaryCache[`record_${r.id}`] = `${r.customer_name} (${r.contract_id}) | ${r.month_name} ${r.financial_year} | Inv: ${r.invoice_number || 'N/A'} | ₹ ${fmt(r.amount)}`;
    return `
    <tr class="hover:bg-slate-50 ${r.is_deleted ? 'bg-red-50/70 text-slate-400' : ''}">
      <td class="p-3">${r.month_name}</td>
      <td class="p-3 font-medium text-slate-900">${r.customer_name}</td>
      <td class="p-3 font-mono text-xs">${r.contract_id}</td>
      <td class="p-3">${r.category || '-'} / ${r.account_type || '-'}</td>
      <td class="p-3">${r.invoice_number || '-'}</td>
      <td class="p-3 text-right">${fmtInt(r.articles)}</td>
      <td class="p-3 text-right font-semibold">₹ ${fmt(r.amount)}</td>
      <td class="p-3"><span class="px-2 py-0.5 rounded-full text-xs font-medium ${r.is_deleted ? 'bg-red-200 text-red-900' : 'bg-emerald-100 text-emerald-800'}">${r.is_deleted ? 'DELETED' : 'ACTIVE'}</span></td>
      <td class="p-3">${!r.is_deleted && isSup ? `<button onclick="openDeleteByKey('record', ${r.id})" class="text-red-700 hover:text-red-900 underline text-xs font-medium">Delete</button>` : (r.delete_reason || '-')}</td>
    </tr>`;
  }).join("") || `<tr><td colspan="9" class="p-6 text-center text-slate-400">No entries found for FY ${fy}.</td></tr>`;
}

let duesCache = {};
async function loadPaymentsView() {
  const fy = document.getElementById("globalFY").value;
  const [custs, pays, duesRes] = await Promise.all([
    (await api("/api/customers?account_type=BNPL")).json(),
    (await api(`/api/payments?financial_year=${fy}`)).json(),
    (await api(`/api/reports/dues?financial_year=${fy}&account_type=BNPL&group_by=contract`)).json()
  ]);
  duesCache = {};
  duesRes.rows.forEach(r => duesCache[r.contract_id] = r);
  document.getElementById("payContract").innerHTML = custs.map(c =>
    `<option value="${c.contract_id}">${c.customer_name} [${c.category}] — ${c.contract_id}</option>`
  ).join("");
  updateCustomerBalancePreview();

  const isSup = currentUser.role === "supervisor";
  document.getElementById("payTable").innerHTML = pays.map(p => {
    deleteSummaryCache[`payment_${p.id}`] = `${p.customer_name} (${p.contract_id}) | Date: ${p.payment_date} | ₹ ${fmt(p.amount)}`;
    return `
    <tr class="hover:bg-slate-50">
      <td class="p-3">${p.payment_date}</td><td class="p-3 font-medium text-slate-900">${p.customer_name}</td>
      <td class="p-3 font-mono text-xs">${p.contract_id}</td><td class="p-3">${p.invoice_number || '-'}</td>
      <td class="p-3">${p.payment_mode}</td><td class="p-3">${p.reference_no || '-'}</td>
      <td class="p-3 text-right font-semibold text-emerald-700">₹ ${fmt(p.amount)}</td>
      <td class="p-3">${p.entered_by}</td>
      <td class="p-3">${isSup ? `<button onclick="openDeleteByKey('payment', ${p.id})" class="text-red-700 hover:text-red-900 underline text-xs font-medium">Delete</button>` : '-'}</td>
    </tr>`;
  }).join("") || `<tr><td colspan="9" class="p-6 text-center text-slate-400">No payments recorded for FY ${fy}</td></tr>`;
}

function updateCustomerBalancePreview() {
  const cid = document.getElementById("payContract").value;
  const d = duesCache[cid];
  document.getElementById("payBalanceHint").textContent = d
    ? `FY Billed: ₹ ${fmt(d.total_billed)} | Paid: ₹ ${fmt(d.total_paid)} | Current Dues: ₹ ${fmt(d.dues)}`
    : "";
}

document.getElementById("payForm").onsubmit = async (e) => {
  e.preventDefault();
  const fd = new FormData();
  fd.append("financial_year", document.getElementById("globalFY").value);
  fd.append("contract_id", document.getElementById("payContract").value);
  fd.append("payment_date", document.getElementById("payDate").value);
  fd.append("amount", document.getElementById("payAmount").value);
  fd.append("payment_mode", document.getElementById("payMode").value);
  fd.append("reference_no", document.getElementById("payRef").value);
  fd.append("invoice_number", document.getElementById("payInvoice").value);
  fd.append("remarks", document.getElementById("payRemarks").value);
  try {
    await api("/api/payments", { method: "POST", body: fd });
    document.getElementById("payMsg").textContent = "Payment saved successfully!";
    document.getElementById("payMsg").className = "mt-2 text-sm text-emerald-700 font-medium";
    document.getElementById("payAmount").value = "";
    document.getElementById("payRef").value = "";
    loadPaymentsView();
  } catch (err) {
    document.getElementById("payMsg").textContent = err.message;
    document.getElementById("payMsg").className = "mt-2 text-sm text-red-600";
  }
};

function downloadPaymentTemplate() {
  downloadExcel("/api/payments/template", "BNPL_Payments_Upload_Template.xlsx");
}

document.getElementById("payUploadForm").onsubmit = async (e) => {
  e.preventDefault();
  const msg = document.getElementById("payUploadMsg");
  msg.textContent = "Validating & uploading BNPL payments Excel...";
  msg.className = "mt-3 text-sm text-blue-700 whitespace-pre-line";

  const fd = new FormData();
  fd.append("financial_year", document.getElementById("globalFY").value);
  fd.append("file", document.getElementById("payExcelFile").files[0]);

  try {
    const res = await (await api("/api/payments/upload", { method: "POST", body: fd })).json();
    msg.textContent = res.message;
    msg.className = "mt-3 text-sm text-emerald-700 font-medium whitespace-pre-line";
    document.getElementById("payUploadForm").reset();
    loadPaymentsView();
  } catch (err) {
    msg.textContent = err.message;
    msg.className = "mt-3 text-sm text-red-600 font-medium whitespace-pre-line";
  }
};

function duesQueryStr() {
  const fy = document.getElementById("globalFY").value;
  const m = document.getElementById("duesMonth").value;
  const pd = document.getElementById("duesPayDate").value;
  const t = document.getElementById("duesType").value;
  const g = document.getElementById("duesGroup").value;
  const o = document.getElementById("duesOnlyPending").checked;
  return `financial_year=${fy}&up_to_month=${m}&up_to_payment_date=${pd}&account_type=${t}&group_by=${g}&only_dues=${o}`;
}

async function loadDues() {
  const data = await (await api("/api/reports/dues?" + duesQueryStr())).json();
  document.getElementById("duesSummary").innerHTML = `
    <div class="bg-slate-50 p-3.5 rounded-xl border border-slate-200">Total Billed: <b class="text-slate-900">₹ ${fmt(data.summary.total_billed)}</b></div>
    <div class="bg-emerald-50 p-3.5 rounded-xl border border-emerald-200 text-emerald-900">Total Paid: <b>₹ ${fmt(data.summary.total_paid)}</b></div>
    <div class="bg-red-50 p-3.5 rounded-xl border border-red-200 text-red-800">Net Dues: <b>₹ ${fmt(data.summary.total_dues)}</b></div>
  `;
  document.getElementById("duesTable").innerHTML = data.rows.map(r => `
    <tr class="hover:bg-slate-50">
      <td class="p-3 font-medium text-slate-900">${r.customer_name}</td><td class="p-3">${r.customer_id}</td>
      <td class="p-3 font-mono text-xs">${r.contract_id}</td><td class="p-3">${r.category || '-'}</td><td class="p-3">${r.account_type || '-'}</td>
      <td class="p-3 text-right">${fmtInt(r.total_articles)}</td>
      <td class="p-3 text-right">₹ ${fmt(r.total_billed)}</td>
      <td class="p-3 text-right text-emerald-700 font-medium">₹ ${fmt(r.total_paid)}</td>
      <td class="p-3 text-right font-bold ${r.dues > 0 ? 'text-red-700' : 'text-slate-700'}">₹ ${fmt(r.dues)}</td>
    </tr>
  `).join("");
}

function exportDues() {
  downloadExcel(`/api/reports/dues/export?${duesQueryStr()}`, "Dues_Report.xlsx");
}

// ---------------- CUSTOM REPORT BUILDER ----------------
let lastCustomData = null;
let customSortCol = null;
let customSortAsc = false;

function getSelectedMonths() {
  const checked = Array.from(document.querySelectorAll(".pm-chk:checked")).map(c => c.value);
  return checked.length === FY_MONTHS.length ? "" : checked.join(",");
}

function getSelectedColumns() {
  const grp = document.getElementById("custGroup").value;
  return Array.from(document.querySelectorAll(".pc-chk:checked"))
    .map(c => c.value)
    .filter(k => !(grp === "month" && MONTH_HIDDEN_COLS.has(k)));
}

function customQueryStr() {
  const fy = document.getElementById("globalFY").value;
  const g = document.getElementById("custGroup").value;
  const q = encodeURIComponent(document.getElementById("custSearch").value);
  const ms = encodeURIComponent(getSelectedMonths());
  const ob = document.getElementById("custOnlyBilled").checked;
  const cols = encodeURIComponent(getSelectedColumns().join(","));
  return `financial_year=${fy}&group_by=${g}&customer_query=${q}&months=${ms}&only_billed=${ob}&columns=${cols}`;
}

async function loadCustomReport() {
  const checkedMonths = Array.from(document.querySelectorAll(".pm-chk:checked"));
  if (checkedMonths.length === 0) {
    alert("Please select at least one month.");
    return;
  }
  const data = await (await api("/api/reports/custom?" + customQueryStr())).json();
  lastCustomData = data;
  customSortCol = null;
  onCustGroupChange();
  renderCustomTable();
}

function sortCustomBy(colKey) {
  if (!lastCustomData || !lastCustomData.rows) return;
  if (customSortCol === colKey) customSortAsc = !customSortAsc;
  else { customSortCol = colKey; customSortAsc = false; }

  const isNum = colKey === "revenue" || colKey === "bill_count" || colKey === "month_order" || CUSTOM_COL_DEFS.find(c => c.key === colKey)?.num;
  lastCustomData.rows.sort((a, b) => {
    const va = a[colKey] ?? (isNum ? 0 : "");
    const vb = b[colKey] ?? (isNum ? 0 : "");
    if (isNum) return customSortAsc ? Number(va) - Number(vb) : Number(vb) - Number(va);
    return customSortAsc ? String(va).localeCompare(String(vb)) : String(vb).localeCompare(String(va));
  });
  renderCustomTable();
}

function renderCustomTable() {
  if (!lastCustomData) return;
  const tbl = document.getElementById("customTable");
  const rows = lastCustomData.rows || [];
  document.getElementById("customRowCount").textContent = `Showing ${rows.length} row(s)`;

  if (lastCustomData.group_by === "mail_type") {
    const totRev = rows.reduce((s, r) => s + Number(r.revenue || 0), 0);
    const arrow = (k) => customSortCol === k ? (customSortAsc ? " ▲" : " ▼") : "";
    tbl.innerHTML = `
      <thead class="bg-slate-100 text-slate-600 uppercase text-[11px] tracking-wider sticky top-0">
        <tr>
          <th class="p-3 cursor-pointer hover:bg-slate-200 select-none" onclick="sortCustomBy('month_order')">Month${arrow('month_order')}</th>
          <th class="p-3 cursor-pointer hover:bg-slate-200 select-none" onclick="sortCustomBy('group_label')">Mail Type${arrow('group_label')}</th>
          <th class="p-3 text-right cursor-pointer hover:bg-slate-200 select-none" onclick="sortCustomBy('bill_count')">Bills / Entries${arrow('bill_count')}</th>
          <th class="p-3 text-right cursor-pointer hover:bg-slate-200 select-none" onclick="sortCustomBy('revenue')">Base Revenue (Rs.)${arrow('revenue')}</th>
        </tr>
      </thead>
      <tbody class="divide-y divide-slate-100">
        ${rows.map(r => `<tr class="hover:bg-slate-50"><td class="p-3 font-medium text-slate-900">${r.month_name || '-'}</td><td class="p-3 font-medium text-slate-900">${r.group_label}</td><td class="p-3 text-right">${fmtInt(r.bill_count)}</td><td class="p-3 text-right font-semibold">₹ ${fmt(r.revenue)}</td></tr>`).join("") || `<tr><td colspan="4" class="p-6 text-center text-slate-400">No matching records found.</td></tr>`}
      </tbody>
      <tfoot class="bg-slate-100 font-bold text-slate-900 border-t-2 border-slate-300 sticky bottom-0">
        ${rows.length ? `<tr><td class="p-3">GRAND TOTAL</td><td class="p-3"></td><td class="p-3"></td><td class="p-3 text-right">₹ ${fmt(totRev)}</td></tr>` : ""}
      </tfoot>`;
    return;
  }

  const isMonth = lastCustomData.group_by === "month";
  const selectedKeys = getSelectedColumns();
  const cols = CUSTOM_COL_DEFS.filter(c => selectedKeys.includes(c.key) && !(isMonth && MONTH_HIDDEN_COLS.has(c.key)));
  if (cols.length === 0) {
    tbl.innerHTML = `<tbody><tr><td class="p-6 text-center text-slate-400">Select at least one column above.</td></tr></tbody>`;
    return;
  }

  const showGroupCol = (isMonth && !selectedKeys.includes("month_name"));
  const headHtml = (showGroupCol ? `<th class="p-3 cursor-pointer hover:bg-slate-200" onclick="sortCustomBy('group_label')">Group</th>` : "")
    + cols.map(c => {
      const arrow = customSortCol === c.key ? (customSortAsc ? " ▲" : " ▼") : "";
      return `<th class="p-3 ${c.num ? 'text-right' : ''} cursor-pointer hover:bg-slate-200 select-none" onclick="sortCustomBy('${c.key}')">${c.label}${arrow}</th>`;
    }).join("");

  const bodyHtml = rows.map(r => {
    const tds = (showGroupCol ? `<td class="p-3 font-semibold text-slate-900">${r.group_label || '-'}</td>` : "")
      + cols.map(c => {
        if (c.num) {
          const val = Number(r[c.key] || 0);
          const txt = (c.key === "articles" || c.key === "invoice_count") ? fmtInt(val) : fmt(val);
          const cls = c.key === "total_amount" ? "font-bold text-slate-900" : "";
          return `<td class="p-3 text-right ${cls}">${txt}</td>`;
        }
        const txt = r[c.key] ? String(r[c.key]) : "-";
        const cls = (c.key === "customer_name" || (isMonth && c.key === "month_name")) ? "font-medium text-slate-900" : "";
        return `<td class="p-3 ${cls}">${txt}</td>`;
      }).join("");
    return `<tr class="hover:bg-slate-50">${tds}</tr>`;
  }).join("") || `<tr><td colspan="${cols.length + (showGroupCol ? 1 : 0)}" class="p-6 text-center text-slate-400">No matching records found.</td></tr>`;

  const footTds = (showGroupCol ? `<td class="p-3">GRAND TOTAL</td>` : "")
    + cols.map((c, idx) => {
      if (idx === 0 && !showGroupCol) return `<td class="p-3">GRAND TOTAL</td>`;
      if (!c.num) return `<td class="p-3"></td>`;
      const sum = rows.reduce((s, r) => s + Number(r[c.key] || 0), 0);
      const txt = (c.key === "articles" || c.key === "invoice_count") ? fmtInt(sum) : "₹ " + fmt(sum);
      return `<td class="p-3 text-right">${txt}</td>`;
    }).join("");

  tbl.innerHTML = `
    <thead class="bg-slate-100 text-slate-600 uppercase text-[11px] tracking-wider sticky top-0 z-10">
      <tr>${headHtml}</tr>
    </thead>
    <tbody class="divide-y divide-slate-100">${bodyHtml}</tbody>
    <tfoot class="bg-slate-100 font-bold text-slate-900 border-t-2 border-slate-300 sticky bottom-0">${rows.length ? `<tr>${footTds}</tr>` : ""}</tfoot>`;
}

function exportCustomReport() {
  const checkedMonths = Array.from(document.querySelectorAll(".pm-chk:checked"));
  if (checkedMonths.length === 0) {
    alert("Please select at least one month.");
    return;
  }
  downloadExcel(`/api/reports/custom/export?${customQueryStr()}`, "Custom_Report.xlsx");
}

async function downloadExcel(url, filename) {
  try {
    const res = await api(url);
    const blob = await res.blob();
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = filename;
    document.createElementById("loginView");
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(a.href);
  } catch (err) {
    alert("Excel export failed: " + err.message);
  }
}

if (token && currentUser) initApp();
</script>
</body>
</html>
```
