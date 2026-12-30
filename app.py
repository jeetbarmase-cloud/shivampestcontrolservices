import json
import os
import re
import smtplib
import urllib.request
from datetime import datetime
from email.mime.text import MIMEText
from flask import Flask, request, jsonify, send_file
import excel_db
import firebase_db

app = Flask(__name__, static_folder='.', static_url_path='')

# Email configuration (Vercel blocks raw SMTP; set GAS_EMAIL_URL for reliable HTTPS delivery via Google Apps Script)
GAS_EMAIL_URL = os.environ.get('GAS_EMAIL_URL', "").strip()
SMTP_SERVER = "smtp.gmail.com"
SMTP_PORT = 465
SMTP_USERNAME = os.environ.get('SMTP_USERNAME', "shivampestcontrolservices@gmail.com").strip()
SMTP_PASSWORD = os.environ.get('SMTP_PASSWORD', "").replace(" ", "").strip()

# Use Firebase Firestore on Vercel / whenever Firebase env vars are configured
USE_FIREBASE = firebase_db.is_configured()
DB_SOURCE = "firebase_firestore" if USE_FIREBASE else "service_database.xlsx"
IS_VERCEL = bool(os.environ.get("VERCEL"))

if not USE_FIREBASE and not IS_VERCEL:
    # Ensure local Excel Database exists on startup (only outside Vercel's read-only fs)
    excel_db.init_excel_db()

def _require_db():
    """Return active database backend module; raise clear error on Vercel without Firebase."""
    if USE_FIREBASE:
        return firebase_db
    if IS_VERCEL:
        raise RuntimeError(
            "Firebase is not configured. Set FIREBASE_SERVICE_ACCOUNT (or "
            "FIREBASE_PROJECT_ID, FIREBASE_CLIENT_EMAIL, FIREBASE_PRIVATE_KEY) "
            "in Vercel Environment Variables."
        )
    return excel_db

@app.route('/')
def index():
    return app.send_static_file('index.html')

@app.route('/<path:path>')
def serve_static(path):
    if os.path.exists(os.path.join(app.static_folder, path)):
        return app.send_static_file(path)
    if os.path.exists(os.path.join(app.static_folder, path + '.html')):
        return app.send_static_file(path + '.html')
    return app.send_static_file('404.html')

# ==========================================
# EXCEL DATABASE REST APIS
# ==========================================

@app.route('/api/records', methods=['GET'])
def get_records():
    """Retrieve all service records from Firebase Firestore (Vercel) or Excel (local)."""
    try:
        db = _require_db()
        records = db.get_all_records()
        return jsonify({
            "status": "success",
            "count": len(records),
            "data": records,
            "source": DB_SOURCE
        })
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500

@app.route('/api/records', methods=['POST'])
def create_record():
    """Add a new service record to Firebase Firestore (Vercel) or Excel (local)."""
    try:
        data = request.json or {}
        if not data.get("customerName") or not data.get("serviceType"):
            return jsonify({"status": "error", "message": "Customer Name and Service Type are required."}), 400

        db = _require_db()
        added = db.add_record(data)
        return jsonify({
            "status": "success",
            "message": f"Record successfully saved to {DB_SOURCE}!",
            "data": added,
            "source": DB_SOURCE
        })
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500

@app.route('/api/records/<record_id>', methods=['PUT'])
def update_record(record_id):
    """Update a service record in Firebase Firestore (Vercel) or Excel (local)."""
    try:
        data = request.json or {}
        db = _require_db()
        success = db.update_record(record_id, data)
        if success:
            return jsonify({
                "status": "success",
                "message": f"Record {record_id} successfully updated."
            })
        return jsonify({"status": "error", "message": f"Record {record_id} not found."}), 404
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500

@app.route('/api/records/<record_id>', methods=['DELETE'])
def delete_record(record_id):
    """Delete a service record from Firebase Firestore (Vercel) or Excel (local)."""
    try:
        db = _require_db()
        success = db.delete_record(record_id)
        if success:
            return jsonify({
                "status": "success",
                "message": f"Record {record_id} successfully deleted."
            })
        return jsonify({"status": "error", "message": f"Record {record_id} not found."}), 404
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500

@app.route('/api/download_database', methods=['GET'])
def download_database():
    """Download all records as an Excel (.xlsx) file."""
    try:
        if USE_FIREBASE:
            buf = firebase_db.build_excel_bytes()
            return send_file(
                buf,
                as_attachment=True,
                download_name="service_database.xlsx",
                mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
        if IS_VERCEL:
            return jsonify({"status": "error", "message": "Firebase is not configured on Vercel."}), 500
        file_path = excel_db.EXCEL_FILE_PATH
        return send_file(
            file_path,
            as_attachment=True,
            download_name="service_database.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500

@app.route('/api/upload_database', methods=['POST'])
def upload_database():
    """Import an uploaded Excel file into Firebase Firestore (Vercel) or replace local Excel file."""
    try:
        if 'file' not in request.files:
            return jsonify({"status": "error", "message": "No file uploaded."}), 400
        file = request.files['file']
        if file.filename == '':
            return jsonify({"status": "error", "message": "No selected file."}), 400
        if not file.filename.endswith(('.xlsx', '.xls')):
            return jsonify({"status": "error", "message": "Only Excel files (.xlsx, .xls) are supported."}), 400

        if USE_FIREBASE:
            records = firebase_db.replace_all_from_excel(file.stream)
            return jsonify({
                "status": "success",
                "message": "Excel records successfully imported to Firebase Firestore!",
                "count": len(records),
                "data": records,
                "source": DB_SOURCE
            })

        if IS_VERCEL:
            return jsonify({"status": "error", "message": "Firebase is not configured on Vercel."}), 500

        file.save(excel_db.EXCEL_FILE_PATH)
        records = excel_db.get_all_records()
        return jsonify({
            "status": "success",
            "message": "Excel database successfully replaced and loaded!",
            "count": len(records),
            "data": records,
            "source": DB_SOURCE
        })
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500

# ==========================================
# EMAIL & WEBSITE FORM AUTOMATION
# ==========================================

def extract_form_field(pattern, text):
    match = re.search(pattern, text, re.IGNORECASE)
    return match.group(1).strip() if match else ""

@app.route('/api/email_status', methods=['GET'])
def email_status():
    """Safe diagnostic endpoint showing whether email and Firebase env vars are configured (no secrets exposed)."""
    return jsonify({
        "smtp_username": SMTP_USERNAME,
        "smtp_username_set": bool(os.environ.get('SMTP_USERNAME')),
        "smtp_password_set": bool(SMTP_PASSWORD),
        "gas_email_url_set": bool(GAS_EMAIL_URL),
        "firebase_configured": USE_FIREBASE,
        "db_source": DB_SOURCE
    })

@app.route('/api/send_email', methods=['POST'])
def send_email():
    data = request.json or {}
    subject = data.get('subject', '')
    body = data.get('body', '')
    
    if not subject or not body:
        return jsonify({"status": "error", "message": "Missing subject or body"}), 400

    # Automatically save website service requests/inquiries to active database (Firestore on Vercel, Excel locally)
    saved_to_db = False
    db_error = None
    cust_email = extract_form_field(r"<b>Email:<\/b>\s*([^<\n\r]+)", body) or (data.get('replyTo') or '').strip()
    try:
        cust_name = extract_form_field(r"<b>Name:<\/b>\s*([^<\n\r]+)", body) or "Website Customer"
        cust_phone = extract_form_field(r"<b>Phone:<\/b>\s*([^<\n\r]+)", body)
        cust_subject = extract_form_field(r"<b>Subject:<\/b>\s*([^<\n\r]+)", body)
        cust_service = extract_form_field(r"<b>Service Type:<\/b>\s*([^<\n\r]+)", body) or cust_subject or "General Inquiry"

        if any(k in subject for k in ("Service Request", "Contact Form", "Inquiry", "Enquiry", "Newsletter")):
            db = _require_db()
            phone_or_contact = cust_phone if cust_phone else (f"Email: {cust_email}" if cust_email else "N/A")
            provider_label = "Newsletter Signup" if "Newsletter" in subject else "Website Inquiry"
            db.add_record({
                "customerName": cust_name,
                "customerPhone": phone_or_contact,
                "serviceType": cust_service,
                "serviceDate": datetime.now().strftime("%d-%m-%Y"),
                "paymentAmount": "0",
                "paymentStatus": "Pending",
                "serviceProvider": provider_label
            })
            saved_to_db = True
            print(f"[DB Auto-Save] Saved customer inquiry from {cust_name} to {DB_SOURCE}")
    except Exception as db_err:
        db_error = str(db_err)
        print(f"[DB Warning] Could not auto-save inquiry: {db_err}")

    # Send Notification Email:
    # 1. Preferred on Vercel: Google Apps Script HTTPS Web App (port 443, never blocked by serverless hosts)
    # 2. Fallback: Gmail SMTP SSL port 465 / STARTTLS port 587
    email_sent = False
    email_error = None

    if GAS_EMAIL_URL:
        try:
            payload = json.dumps({
                "subject": subject,
                "body": body,
                "replyTo": cust_email if (cust_email and '@' in cust_email) else ""
            }).encode('utf-8')
            req = urllib.request.Request(
                GAS_EMAIL_URL,
                data=payload,
                headers={"Content-Type": "application/json"},
                method="POST"
            )
            with urllib.request.urlopen(req, timeout=15) as resp:
                resp_status = getattr(resp, 'status', 200)
                if 200 <= resp_status < 400:
                    email_sent = True
                else:
                    email_error = f"GAS HTTP {resp_status}"
        except Exception as gas_err:
            email_error = f"GAS: {gas_err}"
            print(f"Failed to send email via GAS: {gas_err}")

    if not email_sent:
        msg = MIMEText(body, 'html')
        msg['Subject'] = subject
        msg['From'] = SMTP_USERNAME
        msg['To'] = SMTP_USERNAME
        if cust_email and '@' in cust_email:
            msg['Reply-To'] = cust_email

        if not SMTP_PASSWORD:
            if not email_error:
                email_error = "Neither GAS_EMAIL_URL nor SMTP_PASSWORD is set."
        else:
            try:
                with smtplib.SMTP_SSL(SMTP_SERVER, 465, timeout=10) as server:
                    server.login(SMTP_USERNAME, SMTP_PASSWORD)
                    server.sendmail(SMTP_USERNAME, [SMTP_USERNAME], msg.as_string())
                email_sent = True
            except Exception as ssl_err:
                try:
                    with smtplib.SMTP(SMTP_SERVER, 587, timeout=10) as server:
                        server.ehlo()
                        server.starttls()
                        server.ehlo()
                        server.login(SMTP_USERNAME, SMTP_PASSWORD)
                        server.sendmail(SMTP_USERNAME, [SMTP_USERNAME], msg.as_string())
                    email_sent = True
                except Exception as tls_err:
                    smtp_err = f"SSL: {ssl_err} | TLS: {tls_err}"
                    email_error = f"{email_error} | {smtp_err}" if email_error else smtp_err
                    print(f"Failed to send email: {email_error}")

    if saved_to_db and email_sent:
        return jsonify({
            "status": "success",
            "saved_to_db": True,
            "email_sent": True,
            "source": DB_SOURCE,
            "message": "Email sent and inquiry recorded in database successfully!"
        })
    if saved_to_db:
        return jsonify({
            "status": "success",
            "saved_to_db": True,
            "email_sent": False,
            "source": DB_SOURCE,
            "message": "Inquiry recorded in database successfully! (Email notice: " + (email_error or "unavailable") + ")"
        })
    if email_sent:
        return jsonify({
            "status": "success",
            "saved_to_db": False,
            "email_sent": True,
            "source": DB_SOURCE,
            "message": "Email sent successfully! (DB notice: " + (db_error or "not saved") + ")"
        })
    return jsonify({
        "status": "error",
        "saved_to_db": False,
        "email_sent": False,
        "source": DB_SOURCE,
        "message": f"Could not save or send email. DB: {db_error} | Email: {email_error}"
    }), 500

if __name__ == '__main__':
    print(f"Starting Shivam Pest Control Server on http://127.0.0.1:5000 ...")
    print(f"Excel Database active at: {excel_db.EXCEL_FILE_PATH}")
    app.run(debug=True, port=5000)
