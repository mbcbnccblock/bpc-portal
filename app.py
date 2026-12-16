import hashlib
import hmac
import io
import os
from datetime import datetime
from typing import Optional

import psycopg2
from psycopg2.extras import RealDictCursor
from fastapi import Depends, FastAPI, File, Form, Header, HTTPException, UploadFile
from fastapi.responses import HTMLResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles
from itsdangerous import BadSignature, URLSafeTimedSerializer
from openpyxl import Workbook, load_workbook

APP_SECRET = os.environ.get("APP_SECRET", "change-this-secret-key-in-production")
DATABASE_URL = os.environ.get("DATABASE_URL", "")
if DATABASE_URL.startswith("postgres://"):
    DATABASE_URL = DATABASE_URL.replace("postgres://", "postgresql://", 1)

if not DATABASE_URL:
    raise RuntimeError("DATABASE_URL environment variable is not set! Add Neon PostgreSQL URL in Render Environment.")

serializer = URLSafeTimedSerializer(APP_SECRET)

FY_MONTHS = [
    "April", "May", "June", "July", "August", "September",
    "October", "November", "December", "January", "February", "March"
]
MONTH_ORDER = {m: i + 1 for i, m in enumerate(FY_MONTHS)}

# GL Code in Row 3 -> DB Column mapping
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

app = FastAPI(title="BPC Billing, BNPL Dues & Analytics Portal")


def get_db():
    return psycopg2.connect(DATABASE_URL, cursor_factory=RealDictCursor)


def hash_password(password: str) -> str:
    return hashlib.sha256(f"{APP_SECRET}:{password}".encode()).hexdigest()


def init_db():
    conn = get_db()
    try:
        with conn.cursor() as cur:
            cur.execute("""
            CREATE TABLE IF NOT EXISTS users (
                id SERIAL PRIMARY KEY,
                username TEXT UNIQUE NOT NULL,
                password_hash TEXT NOT NULL,
                role TEXT NOT NULL CHECK(role IN ('supervisor', 'operator')),
                full_name TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS customers (
                contract_id TEXT PRIMARY KEY,
                customer_id TEXT NOT NULL,
                customer_name TEXT NOT NULL,
                category TEXT,
                account_type TEXT,
                first_seen_fy TEXT,
                first_seen_month TEXT,
                created_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS upload_batches (
                id SERIAL PRIMARY KEY,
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

            CREATE TABLE IF NOT EXISTS monthly_records (
                id SERIAL PRIMARY KEY,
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
                rev_sp_inland_parcel DOUBLE PRECISION NOT NULL DEFAULT 0
            );

            CREATE INDEX IF NOT EXISTS idx_records_fy_month ON monthly_records(financial_year, month_order);
            CREATE INDEX IF NOT EXISTS idx_records_contract ON monthly_records(contract_id);
            CREATE INDEX IF NOT EXISTS idx_records_customer ON monthly_records(customer_id);

            CREATE TABLE IF NOT EXISTS bnpl_payments (
                id SERIAL PRIMARY KEY,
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

            CREATE TABLE IF NOT EXISTS audit_logs (
                id SERIAL PRIMARY KEY,
                action TEXT NOT NULL,
                username TEXT NOT NULL,
                role TEXT NOT NULL,
                details TEXT NOT NULL,
                created_at TEXT NOT NULL
            );
            """)

            cur.execute("SELECT COUNT(*) AS cnt FROM users")
            if cur.fetchone()["cnt"] == 0:
                cur.execute(
                    "INSERT INTO users (username, password_hash, role, full_name) VALUES (%s, %s, %s, %s)",
                    ("supervisor", hash_password("admin123"), "supervisor", "Supervisory Officer"),
                )
                cur.execute(
                    "INSERT INTO users (username, password_hash, role, full_name) VALUES (%s, %s, %s, %s)",
                    ("operator", hash_password("user123"), "operator", "Data Entry Operator"),
                )
        conn.commit()
    finally:
        conn.close()


init_db()


def log_audit(conn, action: str, user: dict, details: str):
    with conn.cursor() as cur:
        cur.execute(
            "INSERT INTO audit_logs (action, username, role, details, created_at) VALUES (%s, %s, %s, %s, %s)",
            (action, user["username"], user["role"], details, datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        )


def get_current_user(authorization: Optional[str] = Header(None)):
    if not authorization or not authorization.startswith("Bearer "):
        raise HTTPException(status_code=401, detail="Authentication required")
    token = authorization.split(" ", 1)[1]
    try:
        data = serializer.loads(token, max_age=60 * 60 * 12)
        return data
    except BadSignature:
        raise HTTPException(status_code=401, detail="Invalid or expired session")


def require_supervisor(user: dict = Depends(get_current_user)):
    if user.get("role") != "supervisor":
        raise HTTPException(status_code=403, detail="Supervisor authorization required for this action")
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


def to_clean_str(val) -> str:
    if val is None:
        return ""
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    return str(val).strip()


# ---------------- AUTH ----------------

@app.post("/api/login")
def login(username: str = Form(...), password: str = Form(...)):
    conn = get_db()
    try:
        with conn.cursor() as cur:
            cur.execute("SELECT * FROM users WHERE username = %s", (username.strip(),))
            user = cur.fetchone()
    finally:
        conn.close()
    if not user or not hmac.compare_digest(user["password_hash"], hash_password(password)):
        raise HTTPException(status_code=401, detail="Invalid username or password")
    payload = {"username": user["username"], "role": user["role"], "full_name": user["full_name"]}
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
        log_audit(conn, "PASSWORD_CHANGE", user, "Changed account password")
        conn.commit()
    finally:
        conn.close()
    return {"message": "Password updated successfully"}


# ---------------- UPLOAD & SUPERVISOR DELETE ----------------

@app.get("/api/batches")
def list_batches(user: dict = Depends(get_current_user)):
    conn = get_db()
    try:
        with conn.cursor() as cur:
            cur.execute("SELECT * FROM upload_batches ORDER BY financial_year DESC, month_order DESC, id DESC")
            rows = cur.fetchall()
        return [dict(r) for r in rows]
    finally:
        conn.close()


@app.post("/api/upload")
async def upload_excel(
    financial_year: str = Form(...),
    month_name: str = Form(...),
    file: UploadFile = File(...),
    user: dict = Depends(get_current_user),
):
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
                "SELECT id, filename FROM upload_batches WHERE financial_year = %s AND month_name = %s AND status = 'ACTIVE'",
                (financial_year, month_name),
            )
            existing = cur.fetchone()
            if existing:
                raise HTTPException(
                    status_code=409,
                    detail=f"{month_name} ({financial_year}) is already uploaded (Batch #{existing['id']} - {existing['filename']}). Supervisor must delete it before re-uploading."
                )

            cur.execute(
                """INSERT INTO upload_batches
                   (financial_year, month_name, month_order, filename, uploaded_by, uploaded_at, status)
                   VALUES (%s, %s, %s, %s, %s, %s, 'ACTIVE')
                   RETURNING id""",
                (financial_year, month_name, m_order, file.filename, user["username"], now_str),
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

                cur.execute("SELECT contract_id FROM customers WHERE contract_id = %s", (contract_id,))
                exists_c = cur.fetchone()
                if not exists_c:
                    new_customers += 1
                    cur.execute(
                        """INSERT INTO customers
                           (contract_id, customer_id, customer_name, category, account_type, first_seen_fy, first_seen_month, created_at)
                           VALUES (%s, %s, %s, %s, %s, %s, %s, %s)""",
                        (contract_id, cust_id, cust_name, category, acc_type, financial_year, month_name, now_str),
                    )
                else:
                    cur.execute(
                        """UPDATE customers
                           SET customer_name = %s, category = %s, account_type = %s, customer_id = %s
                           WHERE contract_id = %s""",
                        (cust_name, category, acc_type, cust_id, contract_id),
                    )

                cur.execute(
                    """INSERT INTO monthly_records (
                        batch_id, financial_year, month_name, month_order,
                        customer_name, category, customer_id, contract_id, account_type, invoice_number,
                        articles, amount, base_tariff, cgst, sgst, igst,
                        disc_business_parcel, disc_sp_inland_doc, disc_sp_inland_parcel,
                        rev_24_sp_doc, rev_24_sp_parcel, rev_24_spp_parspl, rev_48_sp_doc,
                        rev_business_parcel, rev_fgn_air_parcel, rev_fgn_sp_doc, rev_fgn_sp_merch,
                        rev_parcel, rev_sp_inland_doc, rev_sp_inland_parcel
                    ) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)""",
                    (
                        batch_id, financial_year, month_name, m_order,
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
                "UPDATE upload_batches SET row_count = %s, total_articles = %s, total_amount = %s WHERE id = %s",
                (row_count, total_articles, round(total_amount, 2), batch_id),
            )
        log_audit(
            conn,
            "EXCEL_UPLOAD",
            user,
            f"Uploaded {month_name} ({financial_year}) - {file.filename} | Rows: {row_count}, New Contracts: {new_customers}, Articles: {total_articles}, Revenue: {round(total_amount, 2)}",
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


@app.post("/api/batches/{batch_id}/delete")
def delete_batch(
    batch_id: int,
    reason: str = Form(...),
    user: dict = Depends(require_supervisor),
):
    if not reason.strip():
        raise HTTPException(status_code=400, detail="Deletion reason is required")
    conn = get_db()
    try:
        with conn.cursor() as cur:
            cur.execute("SELECT * FROM upload_batches WHERE id = %s", (batch_id,))
            batch = cur.fetchone()
            if not batch:
                raise HTTPException(status_code=404, detail="Batch not found")
            if batch["status"] == "DELETED":
                raise HTTPException(status_code=400, detail="Batch is already deleted")

            now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            cur.execute("DELETE FROM monthly_records WHERE batch_id = %s", (batch_id,))
            cur.execute(
                "UPDATE upload_batches SET status = 'DELETED', deleted_by = %s, deleted_at = %s, delete_reason = %s WHERE id = %s",
                (user["username"], now_str, reason.strip(), batch_id),
            )
        log_audit(
            conn,
            "BATCH_DELETE",
            user,
            f"Deleted Batch #{batch_id} ({batch['month_name']} {batch['financial_year']} - {batch['filename']}). Reason: {reason.strip()}",
        )
        conn.commit()
    finally:
        conn.close()
    return {"message": f"Batch #{batch_id} deleted. You can now re-upload {batch['month_name']} ({batch['financial_year']})."}


# ---------------- CUSTOMERS & BNPL PAYMENTS ----------------

@app.get("/api/customers")
def list_customers(account_type: Optional[str] = None, user: dict = Depends(get_current_user)):
    conn = get_db()
    try:
        sql = "SELECT * FROM customers"
        params = []
        if account_type:
            sql += " WHERE account_type = %s"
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
    user: dict = Depends(get_current_user),
):
    conn = get_db()
    try:
        sql = "SELECT * FROM bnpl_payments WHERE is_deleted = 0"
        params = []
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
    user: dict = Depends(get_current_user),
):
    if amount <= 0:
        raise HTTPException(status_code=400, detail="Payment amount must be greater than 0")
    conn = get_db()
    try:
        with conn.cursor() as cur:
            cur.execute("SELECT * FROM customers WHERE contract_id = %s", (contract_id,))
            cust = cur.fetchone()
            if not cust:
                raise HTTPException(status_code=404, detail="Contract ID not found")

            now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            cur.execute(
                """INSERT INTO bnpl_payments
                   (financial_year, customer_id, contract_id, customer_name, invoice_number,
                    payment_date, amount, payment_mode, reference_no, remarks, entered_by, created_at)
                   VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)""",
                (
                    financial_year, cust["customer_id"], contract_id, cust["customer_name"],
                    invoice_number.strip(), payment_date, round(amount, 2), payment_mode,
                    reference_no.strip(), remarks.strip(), user["username"], now_str,
                ),
            )
        log_audit(
            conn,
            "BNPL_PAYMENT",
            user,
            f"Payment Rs. {round(amount, 2)} for {cust['customer_name']} ({contract_id}) | FY {financial_year} | Mode: {payment_mode} | Ref: {reference_no}",
        )
        conn.commit()
    finally:
        conn.close()
    return {"message": "Payment recorded successfully"}


@app.post("/api/payments/{payment_id}/delete")
def delete_payment(
    payment_id: int,
    reason: str = Form(...),
    user: dict = Depends(require_supervisor),
):
    if not reason.strip():
        raise HTTPException(status_code=400, detail="Reason is required")
    conn = get_db()
    try:
        with conn.cursor() as cur:
            cur.execute("SELECT * FROM bnpl_payments WHERE id = %s AND is_deleted = 0", (payment_id,))
            p = cur.fetchone()
            if not p:
                raise HTTPException(status_code=404, detail="Payment record not found")
            now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            cur.execute(
                "UPDATE bnpl_payments SET is_deleted = 1, deleted_by = %s, deleted_at = %s, delete_reason = %s WHERE id = %s",
                (user["username"], now_str, reason.strip(), payment_id),
            )
        log_audit(
            conn,
            "PAYMENT_DELETE",
            user,
            f"Deleted Payment #{payment_id} (Rs. {p['amount']} for {p['customer_name']} - {p['contract_id']}). Reason: {reason.strip()}",
        )
        conn.commit()
    finally:
        conn.close()
    return {"message": "Payment entry deleted"}


# ---------------- FY DUES REPORT ----------------

def compute_dues_data(
    conn,
    financial_year: str,
    up_to_month: str = "March",
    up_to_payment_date: Optional[str] = None,
    account_type: str = "BNPL",
    group_by: str = "contract",
    only_dues: bool = False,
):
    max_order = MONTH_ORDER.get(up_to_month, 12)
    pay_date_filter = ""
    pay_params = [financial_year]
    if up_to_payment_date:
        pay_date_filter = " AND payment_date <= %s"
        pay_params.append(up_to_payment_date)

    type_filter = ""
    bill_params = [financial_year, max_order]
    if account_type and account_type != "ALL":
        type_filter = " AND c.account_type = %s"
        bill_params.append(account_type)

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
            WHERE financial_year = %s AND month_order <= %s
            GROUP BY customer_id
        ) b ON c.customer_id = b.customer_id
        LEFT JOIN (
            SELECT customer_id, SUM(amount) AS total_paid
            FROM bnpl_payments
            WHERE is_deleted = 0 AND financial_year = %s {pay_date_filter}
            GROUP BY customer_id
        ) p ON c.customer_id = p.customer_id
        WHERE 1=1 {type_filter}
        GROUP BY c.customer_id
        ORDER BY dues DESC, customer_name ASC
        """
        params = bill_params[:2] + pay_params + bill_params[2:]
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
            WHERE financial_year = %s AND month_order <= %s
            GROUP BY contract_id
        ) b ON c.contract_id = b.contract_id
        LEFT JOIN (
            SELECT contract_id, SUM(amount) AS total_paid
            FROM bnpl_payments
            WHERE is_deleted = 0 AND financial_year = %s {pay_date_filter}
            GROUP BY contract_id
        ) p ON c.contract_id = p.contract_id
        WHERE 1=1 {type_filter}
        ORDER BY dues DESC, c.customer_name ASC
        """
        params = bill_params[:2] + pay_params + bill_params[2:]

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
    user: dict = Depends(get_current_user),
):
    conn = get_db()
    try:
        rows = compute_dues_data(conn, financial_year, up_to_month, up_to_payment_date, account_type, group_by, only_dues)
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
    user: dict = Depends(get_current_user),
):
    conn = get_db()
    try:
        rows = compute_dues_data(conn, financial_year, up_to_month, up_to_payment_date, account_type, group_by, only_dues)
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
    financial_year: str,
    months: Optional[str] = None,
    category: Optional[str] = None,
    account_type: Optional[str] = None,
    customer_query: Optional[str] = None,
    mail_type: Optional[str] = None,
    group_by: str = "customer",
):
    where = ["financial_year = %s"]
    params = [financial_year]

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
        where.append("(customer_name ILIKE %s OR customer_id ILIKE %s OR contract_id ILIKE %s)")
        q = f"%{customer_query.strip()}%"
        params.extend([q, q, q])
    if mail_type and mail_type in MAIL_TYPE_LABELS:
        where.append(f"{mail_type} > 0")

    where_sql = " AND ".join(where)

    if group_by == "mail_type":
        select_parts = []
        for col, label in MAIL_TYPE_LABELS.items():
            if mail_type and mail_type != "ALL" and col != mail_type:
                continue
            select_parts.append(
                f"SELECT '{label}' AS group_label, '{col}' AS group_key, "
                f"SUM(CASE WHEN {col} > 0 THEN articles ELSE 0 END) AS row_articles_hint, "
                f"ROUND(SUM({col})::NUMERIC, 2)::DOUBLE PRECISION AS revenue FROM monthly_records WHERE {where_sql}"
            )
        sql = " UNION ALL ".join(select_parts)
        with conn.cursor() as cur:
            cur.execute(sql, params * len(select_parts))
            rows = [dict(r) for r in cur.fetchall()]
        rows.sort(key=lambda x: x["revenue"] or 0, reverse=True)
        return rows

    group_map = {
        "customer": ("customer_id", "MAX(customer_name)"),
        "contract": ("contract_id", "MAX(customer_name) || ' (' || contract_id || ')'"),
        "month": ("month_order", "MAX(month_name)"),
        "category": ("category", "COALESCE(category, 'N/A')"),
        "account_type": ("account_type", "COALESCE(account_type, 'N/A')"),
    }
    g_col, g_label = group_map.get(group_by, group_map["customer"])

    mail_sums = ", ".join([f"ROUND(SUM({c})::NUMERIC, 2)::DOUBLE PRECISION AS {c}" for c in MAIL_TYPE_LABELS.keys()])
    sql = f"""
    SELECT
        {g_col} AS group_key,
        {g_label} AS group_label,
        COUNT(CASE
            WHEN UPPER(TRIM(COALESCE(invoice_number, ''))) NOT IN ('', '-', '0', 'NA', 'N/A', 'NIL', 'NONE')
            THEN 1
        END) AS invoice_count,
        SUM(articles) AS articles,
        ROUND(SUM(amount)::NUMERIC, 2)::DOUBLE PRECISION AS total_amount,
        ROUND(SUM(base_tariff)::NUMERIC, 2)::DOUBLE PRECISION AS base_tariff,
        ROUND(SUM(cgst + sgst + igst)::NUMERIC, 2)::DOUBLE PRECISION AS total_gst,
        ROUND(SUM(disc_business_parcel + disc_sp_inland_doc + disc_sp_inland_parcel)::NUMERIC, 2)::DOUBLE PRECISION AS total_discount,
        {mail_sums}
    FROM monthly_records
    WHERE {where_sql}
    GROUP BY {g_col}
    ORDER BY {"month_order ASC" if group_by == "month" else "total_amount DESC"}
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
    user: dict = Depends(get_current_user),
):
    conn = get_db()
    try:
        rows = compute_custom_report(conn, financial_year, months, category, account_type, customer_query, mail_type, group_by)
    finally:
        conn.close()
    return {"group_by": group_by, "mail_type_labels": MAIL_TYPE_LABELS, "rows": rows}


@app.get("/api/reports/custom/export")
def export_custom_report(
    financial_year: str,
    months: Optional[str] = None,
    category: Optional[str] = None,
    account_type: Optional[str] = None,
    customer_query: Optional[str] = None,
    mail_type: Optional[str] = None,
    group_by: str = "customer",
    user: dict = Depends(get_current_user),
):
    conn = get_db()
    try:
        rows = compute_custom_report(conn, financial_year, months, category, account_type, customer_query, mail_type, group_by)
    finally:
        conn.close()

    wb = Workbook()
    ws = wb.active
    ws.title = "Custom Report"

    if group_by == "mail_type":
        ws.append(["Mail Type", "Base Revenue"])
        for r in rows:
            ws.append([r["group_label"], r["revenue"]])
    else:
        headers = ["Group", "Key", "Invoices", "Articles", "Total Amount", "Base Tariff", "Total GST", "Total Discount"] + list(MAIL_TYPE_LABELS.values())
        ws.append(headers)
        for r in rows:
            ws.append([
                r["group_label"], r["group_key"], r["invoice_count"], r["articles"],
                r["total_amount"], r["base_tariff"], r["total_gst"], r["total_discount"],
                *[r[c] for c in MAIL_TYPE_LABELS.keys()]
            ])

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename=Custom_Report_{financial_year}_{group_by}.xlsx"},
    )


# ---------------- AUDIT LOGS & DASHBOARD ----------------

@app.get("/api/audit-logs")
def get_audit_logs(user: dict = Depends(require_supervisor)):
    conn = get_db()
    try:
        with conn.cursor() as cur:
            cur.execute("SELECT * FROM audit_logs ORDER BY id DESC LIMIT 200")
            rows = cur.fetchall()
        return [dict(r) for r in rows]
    finally:
        conn.close()


@app.get("/api/dashboard")
def get_dashboard(financial_year: str, user: dict = Depends(get_current_user)):
    conn = get_db()
    try:
        with conn.cursor() as cur:
            cur.execute(
                """SELECT
                    COUNT(DISTINCT contract_id) AS active_contracts,
                    COALESCE(SUM(articles), 0) AS total_articles,
                    ROUND(COALESCE(SUM(amount), 0)::NUMERIC, 2)::DOUBLE PRECISION AS total_revenue
                   FROM monthly_records WHERE financial_year = %s""",
                (financial_year,),
            )
            totals = cur.fetchone()

            cur.execute(
                "SELECT ROUND(COALESCE(SUM(amount), 0)::NUMERIC, 2)::DOUBLE PRECISION AS total FROM monthly_records WHERE financial_year = %s AND account_type = 'BNPL'",
                (financial_year,),
            )
            bnpl_billed = cur.fetchone()["total"]

            cur.execute(
                "SELECT ROUND(COALESCE(SUM(amount), 0)::NUMERIC, 2)::DOUBLE PRECISION AS total FROM bnpl_payments WHERE financial_year = %s AND is_deleted = 0",
                (financial_year,),
            )
            bnpl_paid = cur.fetchone()["total"]

            cur.execute(
                """SELECT MAX(month_name) AS month_name, SUM(articles) AS articles,
                          ROUND(SUM(amount)::NUMERIC, 2)::DOUBLE PRECISION AS revenue
                   FROM monthly_records WHERE financial_year = %s
                   GROUP BY month_order ORDER BY month_order ASC""",
                (financial_year,),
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
