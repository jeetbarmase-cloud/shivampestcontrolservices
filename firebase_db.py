import io
import json
import os
from datetime import datetime

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

COLLECTION_NAME = os.environ.get("FIREBASE_COLLECTION", "service_records")

HEADERS = [
    "Record ID",
    "Customer Name",
    "Customer Phone",
    "Service Type",
    "Service Date",
    "Payment Amount",
    "Payment Status",
    "Who Gave Service",
    "Logged Date",
]

DEFAULT_INITIAL_RECORDS = [
    {
        "id": "SP-101",
        "customerName": "Rajesh Sharma",
        "customerPhone": "9876543210",
        "serviceType": "Termite Treatment",
        "serviceDate": "15-09-2026",
        "paymentAmount": "3500",
        "paymentStatus": "Paid",
        "serviceProvider": "Shivam Patel",
        "loggedDate": "15-09-2026 10:30 AM",
    },
    {
        "id": "SP-102",
        "customerName": "Pooja Verma",
        "customerPhone": "9425123456",
        "serviceType": "Bed Bug Control",
        "serviceDate": "14-09-2026",
        "paymentAmount": "2200",
        "paymentStatus": "Paid",
        "serviceProvider": "Amit Kumar",
        "loggedDate": "14-09-2026 02:15 PM",
    },
    {
        "id": "SP-103",
        "customerName": "Anil Deshmukh",
        "customerPhone": "7898717067",
        "serviceType": "Cockroach Control",
        "serviceDate": "13-09-2026",
        "paymentAmount": "1500",
        "paymentStatus": "Pending",
        "serviceProvider": "Rajesh",
        "loggedDate": "13-09-2026 11:00 AM",
    },
    {
        "id": "SP-104",
        "customerName": "Sunil Kumar",
        "customerPhone": "9685591545",
        "serviceType": "Sanitization & Disinfection",
        "serviceDate": "12-09-2026",
        "paymentAmount": "1800",
        "paymentStatus": "Paid",
        "serviceProvider": "Shivam Patel",
        "loggedDate": "12-09-2026 04:45 PM",
    },
]

_db_client = None


def is_configured():
    """Return True if Firebase Admin credentials are present in environment variables."""
    if os.environ.get("FIREBASE_SERVICE_ACCOUNT"):
        return True
    return bool(
        os.environ.get("FIREBASE_PROJECT_ID")
        and os.environ.get("FIREBASE_CLIENT_EMAIL")
        and os.environ.get("FIREBASE_PRIVATE_KEY")
    )


def _load_service_account_dict():
    """Build the service account credential dict from Vercel/system environment variables."""
    raw_json = os.environ.get("FIREBASE_SERVICE_ACCOUNT")
    if raw_json:
        info = json.loads(raw_json)
        if "private_key" in info and isinstance(info["private_key"], str):
            info["private_key"] = info["private_key"].replace("\\n", "\n")
        return info

    private_key = os.environ.get("FIREBASE_PRIVATE_KEY", "")
    # Strip accidental surrounding quotes from dashboard paste and restore real newlines
    if (private_key.startswith('"') and private_key.endswith('"')) or (
        private_key.startswith("'") and private_key.endswith("'")
    ):
        private_key = private_key[1:-1]
    private_key = private_key.replace("\\n", "\n")

    project_id = os.environ.get("FIREBASE_PROJECT_ID", "")
    client_email = os.environ.get("FIREBASE_CLIENT_EMAIL", "")

    if not (project_id and client_email and private_key):
        raise RuntimeError(
            "Firebase credentials are missing. Set FIREBASE_SERVICE_ACCOUNT or "
            "FIREBASE_PROJECT_ID, FIREBASE_CLIENT_EMAIL, and FIREBASE_PRIVATE_KEY "
            "in Vercel Environment Variables."
        )

    info = {
        "type": "service_account",
        "project_id": project_id,
        "private_key": private_key,
        "client_email": client_email,
        "token_uri": os.environ.get("FIREBASE_TOKEN_URI", "https://oauth2.googleapis.com/token"),
    }
    if os.environ.get("FIREBASE_PRIVATE_KEY_ID"):
        info["private_key_id"] = os.environ["FIREBASE_PRIVATE_KEY_ID"]
    if os.environ.get("FIREBASE_CLIENT_ID"):
        info["client_id"] = os.environ["FIREBASE_CLIENT_ID"]
    return info


def get_db():
    """Initialize firebase-admin once and return the Firestore client."""
    global _db_client
    if _db_client is not None:
        return _db_client

    import firebase_admin
    from firebase_admin import credentials, firestore

    if not firebase_admin._apps:
        cred_info = _load_service_account_dict()
        cred = credentials.Certificate(cred_info)
        firebase_admin.initialize_app(cred)

    _db_client = firestore.client()
    return _db_client


def _record_sort_key(rec):
    rec_id = str(rec.get("id", ""))
    if rec_id.startswith("SP-"):
        try:
            return (1, int(rec_id.replace("SP-", "")))
        except ValueError:
            pass
    return (0, rec_id)


def _normalize_record(doc_id, data):
    return {
        "id": str(data.get("id") or doc_id).strip(),
        "customerName": str(data.get("customerName", "")).strip(),
        "customerPhone": str(data.get("customerPhone", "")).strip(),
        "serviceType": str(data.get("serviceType", "")).strip(),
        "serviceDate": str(data.get("serviceDate", "")).strip(),
        "paymentAmount": str(data.get("paymentAmount", "0")).strip(),
        "paymentStatus": str(data.get("paymentStatus", "Pending")).strip(),
        "serviceProvider": str(data.get("serviceProvider", "Shivam Patel")).strip(),
        "loggedDate": str(data.get("loggedDate", "")).strip(),
    }


def init_firebase_db(seed_defaults=False):
    """Optionally seed initial records if the Firestore collection is empty."""
    db = get_db()
    col = db.collection(COLLECTION_NAME)
    if seed_defaults:
        existing = list(col.limit(1).stream())
        if not existing:
            batch = db.batch()
            for rec in DEFAULT_INITIAL_RECORDS:
                batch.set(col.document(rec["id"]), rec)
            batch.commit()
    return col


def get_all_records():
    """Retrieve all service records from Firestore."""
    col = get_db().collection(COLLECTION_NAME)
    records = []
    for doc in col.stream():
        data = doc.to_dict() or {}
        records.append(_normalize_record(doc.id, data))
    records.sort(key=_record_sort_key, reverse=True)
    return records


def add_record(record_data):
    """Add a new service record to Firestore."""
    col = get_db().collection(COLLECTION_NAME)
    record_id = (record_data.get("id") or "").strip()

    if not record_id:
        existing = get_all_records()
        nums = []
        for r in existing:
            rid = r.get("id", "")
            if rid.startswith("SP-"):
                try:
                    nums.append(int(rid.replace("SP-", "")))
                except ValueError:
                    pass
        next_num = max(nums) + 1 if nums else 101
        record_id = f"SP-{next_num}"

    logged_date = record_data.get("loggedDate") or datetime.now().strftime("%d-%m-%Y %I:%M %p")
    doc_data = _normalize_record(
        record_id,
        {
            "id": record_id,
            "customerName": record_data.get("customerName", ""),
            "customerPhone": record_data.get("customerPhone", ""),
            "serviceType": record_data.get("serviceType", ""),
            "serviceDate": record_data.get("serviceDate", ""),
            "paymentAmount": record_data.get("paymentAmount", "0"),
            "paymentStatus": record_data.get("paymentStatus", "Pending"),
            "serviceProvider": record_data.get("serviceProvider", "Shivam Patel"),
            "loggedDate": logged_date,
        },
    )
    col.document(record_id).set(doc_data)
    return doc_data


def update_record(record_id, record_data):
    """Update an existing service record in Firestore."""
    doc_ref = get_db().collection(COLLECTION_NAME).document(str(record_id).strip())
    snap = doc_ref.get()
    if not snap.exists:
        return False

    current = snap.to_dict() or {}
    updated = {
        "customerName": record_data.get("customerName", current.get("customerName", "")),
        "customerPhone": record_data.get("customerPhone", current.get("customerPhone", "")),
        "serviceType": record_data.get("serviceType", current.get("serviceType", "")),
        "serviceDate": record_data.get("serviceDate", current.get("serviceDate", "")),
        "paymentAmount": str(record_data.get("paymentAmount", current.get("paymentAmount", "0"))),
        "paymentStatus": record_data.get("paymentStatus", current.get("paymentStatus", "Pending")),
        "serviceProvider": record_data.get("serviceProvider", current.get("serviceProvider", "")),
    }
    doc_ref.update(updated)
    return True


def delete_record(record_id):
    """Delete a service record from Firestore."""
    doc_ref = get_db().collection(COLLECTION_NAME).document(str(record_id).strip())
    snap = doc_ref.get()
    if not snap.exists:
        return False
    doc_ref.delete()
    return True


def replace_all_from_excel(file_stream):
    """Parse an uploaded .xlsx file stream in memory and replace records in Firestore."""
    wb = openpyxl.load_workbook(file_stream, data_only=True)
    ws = wb.active

    new_records = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or not any(row):
            continue
        rec_id = str(row[0] or "").strip()
        cust_name = str(row[1] or "").strip()
        if not (rec_id or cust_name):
            continue
        if not rec_id:
            rec_id = f"SP-{101 + len(new_records)}"
        new_records.append(
            _normalize_record(
                rec_id,
                {
                    "id": rec_id,
                    "customerName": cust_name,
                    "customerPhone": row[2] or "",
                    "serviceType": row[3] or "",
                    "serviceDate": row[4] or "",
                    "paymentAmount": row[5] if row[5] is not None else "0",
                    "paymentStatus": row[6] or "Pending",
                    "serviceProvider": row[7] or "",
                    "loggedDate": row[8] if len(row) > 8 and row[8] else "",
                },
            )
        )
    wb.close()

    db = get_db()
    col = db.collection(COLLECTION_NAME)

    # Delete existing documents in batches of <= 450
    existing_docs = list(col.stream())
    for i in range(0, len(existing_docs), 450):
        batch = db.batch()
        for doc in existing_docs[i : i + 450]:
            batch.delete(doc.reference)
        batch.commit()

    # Insert new documents in batches of <= 450
    for i in range(0, len(new_records), 450):
        batch = db.batch()
        for rec in new_records[i : i + 450]:
            batch.set(col.document(rec["id"]), rec)
        batch.commit()

    return new_records


def build_excel_bytes():
    """Generate a styled Excel (.xlsx) file in memory from current Firestore records."""
    records = get_all_records()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Service Records"

    ws.append(HEADERS)
    for col_idx in range(1, len(HEADERS) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color="1B5E20", end_color="1B5E20", fill_type="solid")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 28

    thin_border = Border(
        left=Side(style="thin", color="DDDDDD"),
        right=Side(style="thin", color="DDDDDD"),
        top=Side(style="thin", color="DDDDDD"),
        bottom=Side(style="thin", color="DDDDDD"),
    )

    for rec in records:
        ws.append(
            [
                rec.get("id", ""),
                rec.get("customerName", ""),
                rec.get("customerPhone", ""),
                rec.get("serviceType", ""),
                rec.get("serviceDate", ""),
                rec.get("paymentAmount", ""),
                rec.get("paymentStatus", ""),
                rec.get("serviceProvider", ""),
                rec.get("loggedDate", ""),
            ]
        )
        row_idx = ws.max_row
        ws.row_dimensions[row_idx].height = 22
        for col_idx in range(1, len(HEADERS) + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.font = Font(name="Segoe UI", size=10)
            cell.border = thin_border
            if col_idx in (1, 5, 7, 9):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif col_idx == 6:
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    for col in ws.columns:
        max_len = max((len(str(c.value or "")) for c in col), default=0)
        ws.column_dimensions[get_column_letter(col[0].column)].width = max(max_len + 5, 14)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf
