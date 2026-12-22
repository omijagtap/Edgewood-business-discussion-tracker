import os
import io
import re
import gzip
import json
import time
import uuid
import threading
import builtins
import urllib.parse
from datetime import datetime
import openpyxl
from flask import Flask, render_template, request, send_file, jsonify, redirect, url_for
import Disussion_Automate as da
import sheets_helper

BASE_DIR = os.path.abspath(os.path.dirname(__file__))
app = Flask(
    __name__,
    template_folder=os.path.join(BASE_DIR, 'templates'),
    static_folder=os.path.join(BASE_DIR, 'static')
)
app.secret_key = os.getenv('FLASK_SECRET_KEY', 'edgewood_secret_key_123')

class VercelPathFix:
    def __init__(self, wsgi_app):
        self.wsgi_app = wsgi_app

    def __call__(self, environ, start_response):
        # 1. Check if Vercel rewrite forwarded the original path via query string
        qs = environ.get('QUERY_STRING', '')
        if '__path__' in qs:
            params = urllib.parse.parse_qs(qs, keep_blank_values=True)
            if '__path__' in params:
                raw_path = params.pop('__path__')[0]
                clean_path = ('/' + raw_path.lstrip('/')) if raw_path else '/'
                environ['PATH_INFO'] = clean_path
                environ['QUERY_STRING'] = urllib.parse.urlencode(params, doseq=True)

        # 2. Check RAW_URI / REQUEST_URI / HTTP_X_MATCHED_PATH
        raw_uri = environ.get('RAW_URI') or environ.get('REQUEST_URI') or ''
        clean_uri = raw_uri.split('?')[0] if raw_uri else ''
        if clean_uri and not clean_uri.startswith('/api/index') and not clean_uri.startswith('/app.py'):
            environ['PATH_INFO'] = clean_uri
        else:
            path = environ.get('PATH_INFO', '')
            if path in ('/api/index', '/api/index.py', '/app.py', '/app'):
                environ['PATH_INFO'] = '/'
            elif path.startswith('/api/index/'):
                environ['PATH_INFO'] = '/' + path[11:]
            elif path.startswith('/app.py/'):
                environ['PATH_INFO'] = '/' + path[8:]

        return self.wsgi_app(environ, start_response)

app.wsgi_app = VercelPathFix(app.wsgi_app)

# Global state for live updates
task_progress = {}
task_results = {}
current_task_id = None

def update_task_progress(task_id, message):
    if not task_id:
        return
    task_progress[task_id] = message
    try:
        with open(os.path.join('/tmp', f"task_{task_id}.txt"), 'w') as f:
            f.write(message)
    except Exception:
        pass

# Intercept print to stream live updates natively
original_print = builtins.print

def custom_print(*args, **kwargs):
    global current_task_id
    text = " ".join(str(a) for a in args)
    if current_task_id and text.strip():
        clean_text = text.strip()
        # Make the prints look cooler and more readable for the UI
        if "Processing thread" in clean_text:
            clean_text = clean_text.replace("Processing thread:", "Analyzing Topic:")
        elif "Fetching" in clean_text:
            clean_text = f"Connecting to Canvas: {clean_text}"
            
        # Ignore empty lines or simple separators
        if not set(clean_text).issubset({'-', '=', ' '}):
            update_task_progress(current_task_id, clean_text)
            
    original_print(*args, **kwargs)

builtins.print = custom_print

def _parse_and_filter_sis_ids(course_codes_input):
    """Parse comma/whitespace-separated SIS IDs, deduplicate preserving order, and filter for Business (BUS) courses."""
    if "," in course_codes_input:
        raw_ids = [s.strip() for s in course_codes_input.split(",") if s.strip()]
    else:
        raw_ids = [s.strip() for s in course_codes_input.split() if s.strip()]

    valid_ids = []
    skipped = []
    seen = set()
    for s in raw_ids:
        clean_sis = s.strip()
        key = clean_sis.lower()
        if key in seen:
            continue
        seen.add(key)
        if not clean_sis.upper().startswith("BUS"):
            skipped.append({"sis_id": clean_sis, "reason": "Not a Business course"})
            continue
        valid_ids.append(clean_sis)
    return raw_ids, valid_ids, skipped


def _push_sheet_with_retry(flat_rows, sis_id, course_name):
    """Push audited rows to Google Sheets with single retry on 429 rate-limit."""
    try:
        sheets_helper.push_to_google_sheet(flat_rows, sis_id, course_name)
        sheets_helper._dashboard_cache["data"] = None
        return True, None
    except Exception as e:
        if "429" in str(e) or "Quota exceeded" in str(e):
            time.sleep(2.0)
            try:
                sheets_helper.push_to_google_sheet(flat_rows, sis_id, course_name)
                sheets_helper._dashboard_cache["data"] = None
                return True, None
            except Exception as e2:
                return False, str(e2)
        return False, str(e)


def run_audit(task_id, course_codes_input, excluded_modules=None):
    global current_task_id
    current_task_id = task_id
    update_task_progress(task_id, "Initializing Canvas API Connection...")
    
    try:
        raw_ids, valid_ids, skipped = _parse_and_filter_sis_ids(course_codes_input)
        excluded_list = da.parse_excluded_modules(excluded_modules)

        if not raw_ids:
            update_task_progress(task_id, "ERROR: No valid SIS IDs found in input.")
            return

        if not da.check_connection():
            update_task_progress(task_id, "ERROR: API connection failed. Check your token.")
            return

        # Fetch latest TA directory from Google Sheet to ensure new TAs are immediately active
        update_task_progress(task_id, "Syncing Active TA Directory from Google Sheet...")
        sheets_helper.get_import_data_ta(force_refresh=True)

        wb = openpyxl.Workbook()
        course_summaries = []

        for sk in skipped:
            update_task_progress(task_id, f"Skipping {sk['sis_id']} ({sk['reason']}).")
            time.sleep(0.5)

        if excluded_list:
            update_task_progress(task_id, f"Applying {len(excluded_list)} excluded module/topic rule(s)...")

        for sis_id in valid_ids:
            update_task_progress(task_id, f"Locating Course: {sis_id}...")
            course = da.find_course(sis_id)
            if not course:
                update_task_progress(task_id, f"Could not find Course: {sis_id}. Skipping...")
                time.sleep(0.5)
                continue
                
            course_id = course["id"]
            course_name = course.get("name", "Unknown Course")
            
            audit_res = da.collect_course_audit(course_id, sis_id, course_name, excluded_modules=excluded_list)
            flat_rows = audit_res["flat_rows"]
            if audit_res.get("excluded_topic_count"):
                update_task_progress(task_id, f"Excluded {audit_res['excluded_topic_count']} topic(s) in {sis_id}.")
            has_real_data = any(r.get("Learner Name") not in ("(No student posts yet)", "N/A", "Unknown", "User#None", "") for r in flat_rows)

            update_task_progress(task_id, f"Compiling {sis_id} into Excel Structure...")
            da.build_excel_sheet(wb, flat_rows, sis_id, course_name)
            course_summaries.append({
                "sis_id": sis_id,
                "course_name": course_name,
                "active_learner_count": audit_res["active_learner_count"],
                "mapped_tas": audit_res["mapped_tas"],
                "ta_learner_counts": audit_res["ta_learner_counts"],
                "canvas_ta_names": audit_res["canvas_ta_names"],
                "flat_rows": flat_rows,
            })

            if has_real_data:
                update_task_progress(task_id, f"Syncing {sis_id} to Google Sheet Database...")
                ok, err = _push_sheet_with_retry(flat_rows, sis_id, course_name)
                if not ok:
                    original_print(f"Error pushing to Google Sheets: {err}")

        if not course_summaries:
            update_task_progress(task_id, "ERROR: No matching courses found in Canvas.")
            return

        if "Sheet" in wb.sheetnames and len(wb.sheetnames) > 1:
            del wb["Sheet"]

        update_task_progress(task_id, "Building Consolidated Summary Tab...")
        da.build_summary_sheet(wb, course_summaries)

        update_task_progress(task_id, "Finalizing Output File...")
        output = io.BytesIO()
        wb.save(output)
        output.seek(0)
        
        first_sis = course_summaries[0]["sis_id"].replace(' ', '_')
        task_results[task_id] = {
            "file": output,
            "filename": f"MultiCourse_Discussion_Audit_{first_sis}.xlsx"
        }
        try:
            with open(os.path.join('/tmp', f"task_{task_id}.xlsx"), 'wb') as f:
                f.write(output.getvalue())
        except Exception:
            pass
        
        time.sleep(0.5) # Slight pause to let UI catch up
        update_task_progress(task_id, "COMPLETE")
    except Exception as e:
        update_task_progress(task_id, f"ERROR: {str(e)}")
    finally:
        current_task_id = None

@app.route('/', methods=['GET', 'POST'])
@app.route('/app.py', methods=['GET', 'POST'])
@app.route('/app', methods=['GET', 'POST'])
@app.route('/api/index', methods=['GET', 'POST'])
@app.route('/api/index.py', methods=['GET', 'POST'])
def index():
    if request.method == 'POST':
        data = request.get_json(silent=True) or {}
        if 'course_codes' in data:
            return start_audit()
        if 'course_shell' in data:
            return scan_pending_ta_emails()
        if 'sender_email' in data and 'to_email' in data:
            return send_ta_email()
        if 'sender_email' in data and 'app_password' in data:
            return verify_credentials()
    return render_template('index.html')

@app.route('/start', methods=['GET', 'POST'])
@app.route('/api/start', methods=['GET', 'POST'])
@app.route('/api/index/start', methods=['GET', 'POST'])
def start_audit():
    data = request.get_json(silent=True) or {}
    course_codes_input = data.get('course_codes', '')
    excluded_modules = data.get('excluded_modules', '')
    if not course_codes_input:
        return jsonify({"error": "Please enter at least one course code."}), 400
        
    task_id = str(uuid.uuid4())
    update_task_progress(task_id, "Warming up Audit Engine...")
    
    # Run the scraping in a background thread
    thread = threading.Thread(target=run_audit, args=(task_id, course_codes_input, excluded_modules))
    thread.start()
    
    return jsonify({"task_id": task_id})

@app.route('/status/<task_id>')
@app.route('/api/status/<task_id>')
@app.route('/api/index/status/<task_id>')
def status(task_id):
    state = task_progress.get(task_id)
    if not state:
        tmp_status = os.path.join('/tmp', f"task_{task_id}.txt")
        if os.path.exists(tmp_status):
            try:
                with open(tmp_status, 'r') as f:
                    state = f.read().strip()
            except Exception:
                pass
    if not state:
        state = "Warming up Audit Engine..."
    return jsonify({"status": state})

@app.route('/download/<task_id>')
@app.route('/api/download/<task_id>')
@app.route('/api/index/download/<task_id>')
def download(task_id):
    if task_id in task_results:
        res = task_results[task_id]
        res["file"].seek(0)
        return send_file(
            res["file"],
            as_attachment=True,
            download_name=res["filename"],
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    tmp_path = os.path.join('/tmp', f"task_{task_id}.xlsx")
    if os.path.exists(tmp_path):
        return send_file(
            tmp_path,
            as_attachment=True,
            download_name=f"Discussion_Audit_{task_id[:8]}.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    return "File not found or expired.", 404


@app.route('/api/audit/init', methods=['POST'])
@app.route('/api/index/audit/init', methods=['POST'])
@app.route('/api/index/api/audit/init', methods=['POST'])
def api_audit_init():
    """Stateless step 1: validate Canvas connection, refresh TA directory, parse course list."""
    data = request.get_json(silent=True) or {}
    course_codes_input = (data.get('course_codes') or '').strip()
    excluded_list = da.parse_excluded_modules(data.get('excluded_modules'))
    if not course_codes_input:
        return jsonify({"ok": False, "error": "Please enter at least one course code."}), 400

    raw_ids, valid_ids, skipped = _parse_and_filter_sis_ids(course_codes_input)
    if not raw_ids:
        return jsonify({"ok": False, "error": "No valid SIS IDs found in input."}), 400
    if not valid_ids:
        return jsonify({"ok": False, "error": "No Business (BUS) courses found in input.", "skipped": skipped}), 400

    if not da.check_connection():
        return jsonify({"ok": False, "error": "Canvas API connection failed. Check your access token."}), 500

    try:
        sheets_helper.get_import_data_ta(force_refresh=True)
    except Exception as e:
        original_print(f"Warning: ImportData_TA refresh failed: {e}")

    return jsonify({
        "ok": True,
        "courses": valid_ids,
        "skipped": skipped,
        "excluded_modules": excluded_list
    })


@app.route('/api/audit/course', methods=['POST'])
@app.route('/api/index/audit/course', methods=['POST'])
@app.route('/api/index/api/audit/course', methods=['POST'])
def api_audit_course():
    """Stateless step 2: audit a single course shell and sync to Google Sheets (safe within Vercel timeout)."""
    data = request.get_json(silent=True) or {}
    sis_id = (data.get('sis_id') or '').strip()
    excluded_list = da.parse_excluded_modules(data.get('excluded_modules'))
    if not sis_id:
        return jsonify({"ok": False, "error": "sis_id is required."}), 400

    try:
        course = da.find_course(sis_id)
        if not course:
            return jsonify({"ok": True, "found": False, "sis_id": sis_id})

        course_id = course["id"]
        course_name = course.get("name", "Unknown Course")

        audit_res = da.collect_course_audit(course_id, sis_id, course_name, excluded_modules=excluded_list)
        flat_rows = audit_res["flat_rows"]
        has_real_data = any(
            r.get("Learner Name") not in ("(No student posts yet)", "N/A", "Unknown", "User#None", "")
            for r in flat_rows
        )

        sheet_synced = False
        sheet_error = None
        if has_real_data:
            sheet_synced, sheet_error = _push_sheet_with_retry(flat_rows, sis_id, course_name)
            if not sheet_synced:
                original_print(f"Error pushing {sis_id} to Google Sheets: {sheet_error}")

        return jsonify({
            "ok": True,
            "found": True,
            "sis_id": sis_id,
            "course_name": course_name,
            "active_learner_count": audit_res["active_learner_count"],
            "mapped_tas": audit_res["mapped_tas"],
            "ta_learner_counts": audit_res["ta_learner_counts"],
            "canvas_ta_names": audit_res["canvas_ta_names"],
            "has_real_data": has_real_data,
            "flat_rows": flat_rows,
            "sheet_synced": sheet_synced,
            "sheet_error": sheet_error,
            "excluded_topic_count": audit_res.get("excluded_topic_count", 0),
            "excluded_modules_matched": audit_res.get("excluded_modules_matched", [])
        })
    except Exception as e:
        original_print(f"Error auditing course {sis_id}: {e}")
        return jsonify({"ok": False, "sis_id": sis_id, "error": str(e)}), 500


@app.route('/api/audit/build-excel', methods=['POST'])
@app.route('/api/index/audit/build-excel', methods=['POST'])
@app.route('/api/index/api/audit/build-excel', methods=['POST'])
def api_audit_build_excel():
    """Stateless step 3: assemble consolidated Excel workbook (Summary tab + per-course tabs) and stream download."""
    try:
        if request.headers.get('Content-Encoding', '').lower() == 'gzip':
            raw_bytes = gzip.decompress(request.get_data())
            data = json.loads(raw_bytes.decode('utf-8'))
        else:
            data = request.get_json(silent=True) or {}

        courses = data.get("courses") or []
        if not courses:
            return jsonify({"ok": False, "error": "No audited courses provided."}), 400

        wb = openpyxl.Workbook()
        for c in courses:
            da.build_excel_sheet(wb, c.get("flat_rows") or [], c.get("sis_id", "Course"), c.get("course_name", "Unknown Course"))

        if "Sheet" in wb.sheetnames and len(wb.sheetnames) > 1:
            del wb["Sheet"]

        da.build_summary_sheet(wb, courses)

        output = io.BytesIO()
        wb.save(output)
        output.seek(0)

        first_sis = re.sub(r'[^A-Za-z0-9_\-]+', '_', str(courses[0].get("sis_id", "Audit")))
        filename = f"MultiCourse_Discussion_Audit_{first_sis}.xlsx"

        return send_file(
            output,
            as_attachment=True,
            download_name=filename,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    except Exception as e:
        original_print(f"Error building consolidated Excel: {e}")
        return jsonify({"ok": False, "error": str(e)}), 500

@app.route('/api/dashboard')
@app.route('/dashboard')
@app.route('/api/index/api/dashboard')
@app.route('/api/index/dashboard')
def api_dashboard():
    try:
        force_refresh = request.args.get('refresh', 'false').lower() == 'true'
        data = sheets_helper.get_dashboard_data(force_refresh=force_refresh)
        return jsonify(data)
    except Exception as e:
        original_print(f"Dashboard data fetch failed: {e}")
        return jsonify({"error": str(e)}), 500

import socket
import smtplib
import ssl

class IPv4SMTP_SSL(smtplib.SMTP_SSL):
    """SMTP_SSL client forcing IPv4 (AF_INET) to prevent IPv6 ENETUNREACH [Errno 101] errors in cloud containers."""
    def _get_socket(self, host, port, timeout):
        infos = socket.getaddrinfo(host, port, socket.AF_INET, socket.SOCK_STREAM)
        if not infos:
            raise OSError(f"Could not resolve IPv4 address for {host}")
        last_err = None
        for res in infos:
            af, socktype, proto, canonname, sa = res
            s = socket.socket(af, socktype, proto)
            s.settimeout(timeout)
            try:
                s.connect(sa)
                return self.context.wrap_socket(s, server_hostname=self._host)
            except OSError as e:
                last_err = e
                s.close()
        if last_err:
            raise last_err
        raise OSError(f"Failed to connect to {host}:{port}")

class IPv4SMTP(smtplib.SMTP):
    """SMTP client forcing IPv4 (AF_INET) for port 587 STARTTLS."""
    def _get_socket(self, host, port, timeout):
        infos = socket.getaddrinfo(host, port, socket.AF_INET, socket.SOCK_STREAM)
        if not infos:
            raise OSError(f"Could not resolve IPv4 address for {host}")
        last_err = None
        for res in infos:
            af, socktype, proto, canonname, sa = res
            s = socket.socket(af, socktype, proto)
            s.settimeout(timeout)
            try:
                s.connect(sa)
                return s
            except OSError as e:
                last_err = e
                s.close()
        if last_err:
            raise last_err
        raise OSError(f"Failed to connect to {host}:{port}")

def get_google_smtp_session(sender_email, app_password, timeout=12):
    """
    Connects and logs into Google SMTP with multiple fallback strategies:
    1. Forces IPv4 (AF_INET) to bypass container IPv6 network unreachable bugs.
    2. Tries SSL on Port 465 first.
    3. If Port 465 fails, falls back to Port 587 with STARTTLS.
    4. Diagnoses cloud firewall blocks (e.g., Render Free Tier blocking outbound SMTP ports 465/587).
    """
    context = ssl.create_default_context()
    first_err = None

    # Strategy 1: Port 465 (SSL)
    try:
        server = IPv4SMTP_SSL("smtp.gmail.com", 465, context=context, timeout=timeout)
        server.login(sender_email, app_password)
        return server
    except (smtplib.SMTPAuthenticationError, smtplib.SMTPServerDisconnected):
        raise
    except Exception as e:
        first_err = e

    # Strategy 2: Port 587 (STARTTLS)
    try:
        server = IPv4SMTP("smtp.gmail.com", 587, timeout=timeout)
        server.ehlo()
        server.starttls(context=context)
        server.ehlo()
        server.login(sender_email, app_password)
        return server
    except (smtplib.SMTPAuthenticationError, smtplib.SMTPServerDisconnected):
        raise
    except Exception as e:
        err_msg = str(e) or str(first_err) or ""
        # Check if error is network unreachable or timeout (typical Render free tier block)
        if any(keyword in err_msg.lower() for keyword in ["101", "unreachable", "timed out", "timeout", "refused", "connection reset"]):
            raise RuntimeError(
                "Render Free Tier blocks outbound SMTP ports (465/587) to prevent spam. "
                "To fix: Upgrade your Render service to 'Starter' ($7/mo) to unlock SMTP, "
                "or run the tracker locally on your PC (python app.py) where SMTP is fully supported."
            )
        raise RuntimeError(f"SMTP connection error: {err_msg}")

@app.route('/api/verify-credentials', methods=['POST'])
@app.route('/api/index/api/verify-credentials', methods=['POST'])
@app.route('/api/index/verify-credentials', methods=['POST'])
def verify_credentials():
    data = request.json or {}
    sender_email = (data.get('sender_email') or '').strip()
    app_password = (data.get('app_password') or '').strip().replace(' ', '')
    if not sender_email or not app_password:
        return jsonify({"valid": False, "error": "Email and App Password are required."}), 400

    try:
        server = get_google_smtp_session(sender_email, app_password, timeout=10)
        try:
            server.quit()
        except Exception:
            pass
        return jsonify({"valid": True, "message": "Credentials verified via Google SMTP."})
    except (smtplib.SMTPAuthenticationError, smtplib.SMTPServerDisconnected):
        return jsonify({"valid": False, "error": "Authentication failed. Check your email or 16-character Google App Password."}), 401
    except Exception as e:
        err_str = str(e)
        is_cloud_block = "Render" in err_str or "unreachable" in err_str.lower()
        return jsonify({
            "valid": False,
            "error": err_str,
            "is_cloud_block": is_cloud_block
        }), 500

@app.route('/api/course-shells', methods=['GET'])
@app.route('/api/index/api/course-shells', methods=['GET'])
@app.route('/api/index/course-shells', methods=['GET'])
def get_course_shells():
    try:
        titles = sheets_helper.get_audited_sheet_titles()
        return jsonify({"success": True, "course_shells": titles})
    except Exception as e:
        return jsonify({"success": False, "error": str(e), "course_shells": []})

@app.route('/api/scan-pending-ta-emails', methods=['POST'])
@app.route('/api/index/api/scan-pending-ta-emails', methods=['POST'])
@app.route('/api/index/scan-pending-ta-emails', methods=['POST'])
def scan_pending_ta_emails():
    data = request.json or {}
    course_shell = (data.get('course_shell') or '').strip()
    cohort_filter = (data.get('cohort') or '').strip()
    date_from_str = (data.get('date_from') or '').strip()
    date_to_str = (data.get('date_to') or '').strip()

    if not course_shell:
        return jsonify({"error": "Please provide a valid Course Shell ID."}), 400

    date_from = sheets_helper.parse_date_string(date_from_str) if date_from_str else None
    date_to = sheets_helper.parse_date_string(date_to_str) if date_to_str else None

    try:
        summary = sheets_helper.get_pending_ta_summary(
            course_shell,
            cohort_filter=cohort_filter,
            date_from=date_from,
            date_to=date_to
        )
        return jsonify(summary)
    except Exception as e:
        original_print(f"Error scanning pending TA emails: {e}")
        return jsonify({"error": str(e)}), 500

@app.route('/api/send-ta-email', methods=['POST'])
@app.route('/api/index/api/send-ta-email', methods=['POST'])
@app.route('/api/index/send-ta-email', methods=['POST'])
def send_ta_email():
    data = request.json or {}
    sender_email  = (data.get('sender_email') or '').strip()
    app_password  = (data.get('app_password') or '').strip().replace(' ', '')
    to_email      = (data.get('to_email') or '').strip()
    cc_emails_raw = (data.get('cc_emails') or '').strip()
    subject       = (data.get('subject') or '').strip()
    body_html     = data.get('body_html', '')
    body_text     = data.get('body_text', '')
    ta_name       = (data.get('ta_name') or 'TA').strip()
    is_test       = bool(data.get('is_test', False))

    if not sender_email or not app_password:
        return jsonify({"success": False, "error": "Sender email and App Password must be configured in Settings."}), 400
    if not to_email:
        return jsonify({"success": False, "error": "Recipient TA email is required."}), 400

    from email.mime.multipart import MIMEMultipart
    from email.mime.text import MIMEText
    from email.utils import formataddr

    # ── Test Mode: redirect to sender's own inbox without altering email body ──
    actual_to = sender_email if is_test else to_email
    actual_cc = []           if is_test else [c.strip() for c in cc_emails_raw.replace(';', ',').split(',') if c.strip()]
    course_shell  = (data.get('course_shell') or '').strip()
    if not subject:
        sub_parts = ["Gentle Reminder | Discussion Forum Queries"]
        if ta_name and "unassigned" not in ta_name.lower():
            sub_parts.append(ta_name)
        if course_shell:
            m_b = re.search(r'(UC|UB|UED|COHORT|C)\s*(\d+)', course_shell, re.IGNORECASE)
            if m_b:
                pfx = m_b.group(1).upper()
                if pfx in ("COHORT", "C"):
                    pfx = "UC"
                sub_parts.append(f"{pfx}{m_b.group(2)}")
        default_sub = " | ".join(sub_parts)
    else:
        default_sub = subject
    effective_subject = f"TEST_{default_sub}" if is_test else default_sub

    try:
        msg = MIMEMultipart('alternative')
        msg['Subject'] = effective_subject
        sender_display = data.get('full_name') or "Edgewood Operations"
        msg['From'] = formataddr((sender_display, sender_email))
        msg['To'] = formataddr((ta_name, actual_to))
        if actual_cc:
            msg['Cc'] = ", ".join(actual_cc)

        if body_text:
            msg.attach(MIMEText(body_text, 'plain', 'utf-8'))
        if body_html:
            msg.attach(MIMEText(body_html, 'html', 'utf-8'))

        recipients = [actual_to] + actual_cc
        server = get_google_smtp_session(sender_email, app_password, timeout=15)
        server.sendmail(sender_email, recipients, msg.as_string())
        try:
            server.quit()
        except Exception:
            pass

        now_str = datetime.now().strftime("%I:%M:%S %p")
        return jsonify({
            "success": True,
            "is_test": is_test,
            "recipient": actual_to,
            "original_recipient": to_email,
            "cc": actual_cc,
            "sent_at": now_str,
            "message": f"[TEST] Email preview sent to {sender_email}" if is_test else f"Email successfully sent to {ta_name} ({to_email})"
        })
    except (smtplib.SMTPAuthenticationError, smtplib.SMTPServerDisconnected):
        return jsonify({"success": False, "error": "SMTP Authentication failed. Check your App Password."}), 401
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500

if __name__ == '__main__':
    port = int(os.getenv("PORT", 5000))
    app.run(debug=True, host='0.0.0.0', port=port, threaded=True)
