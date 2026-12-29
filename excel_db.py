import os
from datetime import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

EXCEL_FILE_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "service_database.xlsx")

HEADERS = [
    "Record ID",
    "Customer Name",
    "Customer Phone",
    "Service Type",
    "Service Date",
    "Payment Amount",
    "Payment Status",
    "Who Gave Service",
    "Logged Date"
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
        "loggedDate": "15-09-2026 10:30 AM"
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
        "loggedDate": "14-09-2026 02:15 PM"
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
        "loggedDate": "13-09-2026 11:00 AM"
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
        "loggedDate": "12-09-2026 04:45 PM"
    }
]

def style_header_cell(cell):
    cell.font = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")
    cell.fill = PatternFill(start_color="1B5E20", end_color="1B5E20", fill_type="solid")
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

def style_data_cell(cell, col_idx):
    cell.font = Font(name="Segoe UI", size=10)
    thin_border = Border(
        left=Side(style='thin', color='DDDDDD'),
        right=Side(style='thin', color='DDDDDD'),
        top=Side(style='thin', color='DDDDDD'),
        bottom=Side(style='thin', color='DDDDDD')
    )
    cell.border = thin_border
    if col_idx in [1, 5, 7, 9]:  # ID, Date, Status, Logged Date
        cell.alignment = Alignment(horizontal="center", vertical="center")
    elif col_idx == 6:  # Payment Amount
        cell.alignment = Alignment(horizontal="right", vertical="center")
    else:
        cell.alignment = Alignment(horizontal="left", vertical="center")

def autofit_columns(ws):
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            val_str = str(cell.value or '')
            if len(val_str) > max_len:
                max_len = len(val_str)
        ws.column_dimensions[col_letter].width = max(max_len + 5, 14)

def init_excel_db():
    """Creates the database Excel file if it doesn't exist."""
    if not os.path.exists(EXCEL_FILE_PATH):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Service Records"
        
        # Write headers
        ws.append(HEADERS)
        for col_idx in range(1, len(HEADERS) + 1):
            style_header_cell(ws.cell(row=1, column=col_idx))
        ws.row_dimensions[1].height = 28
        
        # Add default records
        for rec in DEFAULT_INITIAL_RECORDS:
            row_data = [
                rec.get("id", ""),
                rec.get("customerName", ""),
                rec.get("customerPhone", ""),
                rec.get("serviceType", ""),
                rec.get("serviceDate", ""),
                rec.get("paymentAmount", ""),
                rec.get("paymentStatus", ""),
                rec.get("serviceProvider", ""),
                rec.get("loggedDate", "")
            ]
            ws.append(row_data)
            row_idx = ws.max_row
            ws.row_dimensions[row_idx].height = 22
            for col_idx in range(1, len(HEADERS) + 1):
                style_data_cell(ws.cell(row=row_idx, column=col_idx), col_idx)

        autofit_columns(ws)
        wb.save(EXCEL_FILE_PATH)
        print(f"[Excel DB] Initialized new database at {EXCEL_FILE_PATH}")
    return EXCEL_FILE_PATH

def get_all_records():
    """Reads all service records from the Excel file database."""
    init_excel_db()
    records = []
    wb = openpyxl.load_workbook(EXCEL_FILE_PATH, data_only=True)
    ws = wb.active

    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or not any(row):
            continue
        record = {
            "id": str(row[0] or "").strip(),
            "customerName": str(row[1] or "").strip(),
            "customerPhone": str(row[2] or "").strip(),
            "serviceType": str(row[3] or "").strip(),
            "serviceDate": str(row[4] or "").strip(),
            "paymentAmount": str(row[5] or "").strip(),
            "paymentStatus": str(row[6] or "").strip(),
            "serviceProvider": str(row[7] or "").strip(),
            "loggedDate": str(row[8] or "").strip() if len(row) > 8 else ""
        }
        if record["id"] or record["customerName"]:
            records.append(record)

    wb.close()
    return records

def add_record(record_data):
    """Appends a new record to the Excel file database."""
    init_excel_db()
    wb = openpyxl.load_workbook(EXCEL_FILE_PATH)
    ws = wb.active

    record_id = record_data.get("id")
    if not record_id:
        existing = get_all_records()
        nums = []
        for r in existing:
            if r.get("id", "").startswith("SP-"):
                try:
                    nums.append(int(r["id"].replace("SP-", "")))
                except:
                    pass
        next_num = max(nums) + 1 if nums else 101
        record_id = f"SP-{next_num}"
        record_data["id"] = record_id

    logged_date = record_data.get("loggedDate") or datetime.now().strftime("%d-%m-%Y %I:%M %p")

    row_data = [
        record_id,
        record_data.get("customerName", ""),
        record_data.get("customerPhone", ""),
        record_data.get("serviceType", ""),
        record_data.get("serviceDate", ""),
        record_data.get("paymentAmount", "0"),
        record_data.get("paymentStatus", "Pending"),
        record_data.get("serviceProvider", "Shivam Patel"),
        logged_date
    ]

    ws.append(row_data)
    row_idx = ws.max_row
    ws.row_dimensions[row_idx].height = 22
    for col_idx in range(1, len(HEADERS) + 1):
        style_data_cell(ws.cell(row=row_idx, column=col_idx), col_idx)

    autofit_columns(ws)
    wb.save(EXCEL_FILE_PATH)
    wb.close()
    return record_data

def update_record(record_id, record_data):
    """Updates an existing record matching record_id in the Excel file."""
    init_excel_db()
    wb = openpyxl.load_workbook(EXCEL_FILE_PATH)
    ws = wb.active

    found = False
    for row in range(2, ws.max_row + 1):
        cell_id = str(ws.cell(row=row, column=1).value or "").strip()
        if cell_id == str(record_id).strip():
            ws.cell(row=row, column=2, value=record_data.get("customerName", ws.cell(row=row, column=2).value))
            ws.cell(row=row, column=3, value=record_data.get("customerPhone", ws.cell(row=row, column=3).value))
            ws.cell(row=row, column=4, value=record_data.get("serviceType", ws.cell(row=row, column=4).value))
            ws.cell(row=row, column=5, value=record_data.get("serviceDate", ws.cell(row=row, column=5).value))
            ws.cell(row=row, column=6, value=record_data.get("paymentAmount", ws.cell(row=row, column=6).value))
            ws.cell(row=row, column=7, value=record_data.get("paymentStatus", ws.cell(row=row, column=7).value))
            ws.cell(row=row, column=8, value=record_data.get("serviceProvider", ws.cell(row=row, column=8).value))
            found = True
            break

    if found:
        autofit_columns(ws)
        wb.save(EXCEL_FILE_PATH)
    wb.close()
    return found

def delete_record(record_id):
    """Deletes the row matching record_id in the Excel file database."""
    init_excel_db()
    wb = openpyxl.load_workbook(EXCEL_FILE_PATH)
    ws = wb.active

    target_row = None
    for row in range(2, ws.max_row + 1):
        cell_id = str(ws.cell(row=row, column=1).value or "").strip()
        if cell_id == str(record_id).strip():
            target_row = row
            break

    if target_row:
        ws.delete_rows(target_row, 1)
        wb.save(EXCEL_FILE_PATH)
        wb.close()
        return True

    wb.close()
    return False
