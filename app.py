"""
Collections Review Generator — Flask application.
"""
from __future__ import annotations

import datetime
import io
import logging
import os
import threading
import uuid

from flask import Flask, jsonify, redirect, render_template, request, send_file, session, url_for
from functools import wraps
from werkzeug.security import check_password_hash, generate_password_hash

import csv
import requests

from processor.logic import process_collections
from processor.netsuite import pull_netsuite_data, pull_metrics_data, check_credentials
from processor.parser import parse_invoices, parse_credits
from processor.excel_writer import build_workbook
from processor.metrics import build_metrics_workbook, compute_metrics, metrics_to_json

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024  # 50 MB upload limit
app.secret_key = os.environ.get("FLASK_SECRET_KEY", "dev-only-change-in-prod")

# ---------------------------------------------------------------------------
# Auth — users keyed by username, passwords from env vars
# ---------------------------------------------------------------------------
_USERS = {
    "nwharton": os.environ.get("PASS_NWHARTON", ""),
    "sriley":   os.environ.get("PASS_SRILEY",   ""),
    "kglancy":  os.environ.get("PASS_KGLANCY",  ""),
}

def _check_login(username: str, password: str) -> bool:
    stored = _USERS.get(username, "")
    if not stored or not password:
        return False
    # Passwords stored as werkzeug hashes (pbkdf2:sha256:...) OR plain text for initial setup
    if stored.startswith("pbkdf2:") or stored.startswith("scrypt:"):
        return check_password_hash(stored, password)
    return stored == password  # plain text fallback (use hash utility to upgrade)

def login_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if not session.get("user"):
            return redirect(url_for("login", next=request.path))
        return f(*args, **kwargs)
    return decorated

# ---------------------------------------------------------------------------
# In-memory job store for async NS pulls
# (single-process; fine for Railway's single-replica deploy)
# ---------------------------------------------------------------------------
_jobs: dict[str, dict] = {}
_jobs_lock = threading.Lock()


def _set_job(job_id: str, **kwargs) -> None:
    with _jobs_lock:
        if job_id not in _jobs:
            _jobs[job_id] = {}
        _jobs[job_id].update(kwargs)


def _get_job(job_id: str) -> dict | None:
    with _jobs_lock:
        return dict(_jobs.get(job_id, {}))


# ---------------------------------------------------------------------------
# Error handler
# ---------------------------------------------------------------------------

@app.errorhandler(Exception)
def handle_exception(e):
    """Return JSON for all unhandled exceptions so the frontend never gets HTML."""
    logger.exception("Unhandled exception: %s", e)
    return jsonify({"error": f"{type(e).__name__}: {e}"}), 500


# ---------------------------------------------------------------------------
# ---------------------------------------------------------------------------
# Auth gate — applied before every request except login/logout/health
# ---------------------------------------------------------------------------

_PUBLIC_ROUTES = {"login", "logout", "health", "static"}

@app.before_request
def require_login():
    if request.endpoint in _PUBLIC_ROUTES:
        return None
    if not session.get("user"):
        return redirect(url_for("login", next=request.path))

# ---------------------------------------------------------------------------
# Routes
# ---------------------------------------------------------------------------

@app.route("/login", methods=["GET", "POST"])
def login():
    if session.get("user"):
        return redirect(url_for("index"))
    error = None
    if request.method == "POST":
        username = request.form.get("username", "").strip().lower()
        password = request.form.get("password", "")
        if _check_login(username, password):
            session["user"] = username
            session.permanent = True
            next_url = request.args.get("next") or url_for("index")
            return redirect(next_url)
        error = "Invalid username or password."
    return render_template("login.html", error=error)

@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))

@app.route("/")
def index():
    return render_template("index.html", ns_configured=check_credentials())


@app.route("/health")
def health():
    return jsonify({"status": "ok", "ns_configured": check_credentials()})


@app.route("/diagnose")
def diagnose():
    """Run diagnostic SuiteQL queries — check Railway logs for results."""
    from processor.netsuite import diagnose as _diag
    try:
        results = _diag()
        return jsonify({"status": "ok", "results": results})
    except Exception as e:
        logger.exception("Diagnose failed")
        return jsonify({"error": str(e)}), 500


@app.route("/diagnose-emails")
def diagnose_emails():
    """
    Diagnose the message (email) pull for the current month.
    Returns raw sample rows and counts directly as JSON — no Railway log access needed.
    Visit /diagnose-emails?month=11&year=2026 in a browser after deploy.
    """
    from processor.netsuite import _suiteql_request
    import datetime as _dt
    month = int(request.args.get("month", datetime.date.today().month))
    year  = int(request.args.get("year",  datetime.date.today().year))
    start = _dt.date(year, month, 1).strftime("'%m/%d/%Y'")
    end_d = _dt.date(year, month + 1, 1) if month < 12 else _dt.date(year + 1, 1, 1)
    end   = end_d.strftime("'%m/%d/%Y'")

    tests = {}

    # 1. Total rows in message table accessible to this role
    try:
        r = _suiteql_request("SELECT COUNT(*) AS cnt FROM message", offset=0)
        tests["total_messages_in_table"] = r.get("items", [])
    except Exception as e:
        tests["total_messages_in_table"] = {"error": str(e)}

    # 2. Count for the month (no other filters)
    try:
        q = f"""SELECT COUNT(*) AS cnt FROM message m
                WHERE m.messagedate >= TO_DATE({start}, 'MM/DD/YYYY')
                  AND m.messagedate <  TO_DATE({end}, 'MM/DD/YYYY')"""
        r = _suiteql_request(q, offset=0)
        tests["messages_this_month"] = r.get("items", [])
    except Exception as e:
        tests["messages_this_month"] = {"error": str(e)}

    # 3. Sample 10 rows — customer, author, date, incoming field value
    try:
        q = f"""SELECT m.author, m.messagedate, m.incoming, m.subject,
                       BUILTIN.DF(m.entity) AS entity_display
                FROM message m
                WHERE m.messagedate >= TO_DATE({start}, 'MM/DD/YYYY')
                  AND m.messagedate <  TO_DATE({end}, 'MM/DD/YYYY')
                  AND ROWNUM <= 10
                ORDER BY m.messagedate"""
        r = _suiteql_request(q, offset=0)
        tests["sample_rows"] = r.get("items", [])
    except Exception as e:
        tests["sample_rows"] = {"error": str(e)}

    # 4. Count with incoming = 'F' filter
    try:
        q = f"""SELECT COUNT(*) AS cnt FROM message m
                WHERE m.messagedate >= TO_DATE({start}, 'MM/DD/YYYY')
                  AND m.messagedate <  TO_DATE({end}, 'MM/DD/YYYY')
                  AND m.incoming = 'F'"""
        r = _suiteql_request(q, offset=0)
        tests["count_incoming_eq_F"] = r.get("items", [])
    except Exception as e:
        tests["count_incoming_eq_F"] = {"error": str(e)}

    # 5. Distinct incoming values this month
    try:
        q = f"""SELECT DISTINCT m.incoming FROM message m
                WHERE m.messagedate >= TO_DATE({start}, 'MM/DD/YYYY')
                  AND m.messagedate <  TO_DATE({end}, 'MM/DD/YYYY')"""
        r = _suiteql_request(q, offset=0)
        tests["distinct_incoming_values"] = r.get("items", [])
    except Exception as e:
        tests["distinct_incoming_values"] = {"error": str(e)}

    # 6. Find employee IDs for collections reps by name
    try:
        r = _suiteql_request(
            "SELECT id, entityid, firstname, lastname FROM employee "
            "WHERE (LOWER(firstname) LIKE 'yoniv%' OR LOWER(firstname) LIKE 'maria%' "
            "OR LOWER(lastname) LIKE 'rosas%' OR LOWER(lastname) LIKE 'novaez%' "
            "OR LOWER(lastname) LIKE 'novae%') AND isinactive = 'F'",
            offset=0)
        tests["collections_rep_ids"] = r.get("items", [])
    except Exception as e:
        tests["collections_rep_ids"] = {"error": str(e)}

    # 6b. Authors active in message table this month (top 10 by count)
    try:
        q = f"""SELECT m.author, COUNT(*) AS cnt FROM message m
                WHERE m.messagedate >= TO_DATE({start}, 'MM/DD/YYYY')
                  AND m.messagedate <  TO_DATE({end}, 'MM/DD/YYYY')
                  AND m.incoming = 'F'
                GROUP BY m.author ORDER BY cnt DESC"""
        r = _suiteql_request(q, offset=0)
        tests["top_authors_this_month"] = r.get("items", [])[:10]
    except Exception as e:
        tests["top_authors_this_month"] = {"error": str(e)}

    # 7. Phone call / activity table — email-type activities this month
    try:
        q = f"""SELECT COUNT(*) AS cnt FROM phonecall pc
                WHERE pc.startdate >= TO_DATE({start}, 'MM/DD/YYYY')
                  AND pc.startdate <  TO_DATE({end}, 'MM/DD/YYYY')"""
        r = _suiteql_request(q, offset=0)
        tests["phonecall_this_month"] = r.get("items", [])
    except Exception as e:
        tests["phonecall_this_month"] = {"error": str(e)}

    # 7. Sample phone call rows — see what activity types exist
    try:
        q = f"""SELECT pc.title, pc.startdate, BUILTIN.DF(pc.assigned) AS rep,
                       BUILTIN.DF(pc.company) AS company, pc.custevent_type AS activity_type
                FROM phonecall pc
                WHERE pc.startdate >= TO_DATE({start}, 'MM/DD/YYYY')
                  AND pc.startdate <  TO_DATE({end}, 'MM/DD/YYYY')
                  AND ROWNUM <= 10"""
        r = _suiteql_request(q, offset=0)
        tests["phonecall_sample"] = r.get("items", [])
    except Exception as e:
        tests["phonecall_sample"] = {"error": str(e)}

    # 8. Try Records REST API for messages (different access controls than SuiteQL)
    try:
        import os as _os
        from processor.netsuite import _build_auth_header
        account_id = _os.environ.get("NS_ACCOUNT_ID", "3412280")
        # The Records API parses dates in the account's format (MM/DD/YYYY here), not ISO.
        start_iso  = _dt.date(year, month, 1).strftime("%m/%d/%Y")
        end_iso    = end_d.strftime("%m/%d/%Y")
        base_url   = (
            f"https://{account_id}.suitetalk.api.netsuite.com"
            f"/services/rest/record/v1/message"
        )
        # Every query-string parameter must also be in the OAuth signature base string.
        # Signing only the bare URL makes NetSuite answer 401 InvalidSignature, so sign
        # the same dict that is sent, with the same (decoded) values.
        params = {
            # ON_OR_AFTER, not AFTER: AFTER is strict and would drop messages dated on the 1st,
            # which the SuiteQL probes above include. end_iso is the first day of the next month.
            "q": f'messagedate ON_OR_AFTER "{start_iso}" AND messagedate BEFORE "{end_iso}"',
            "limit": "5",
        }
        auth = _build_auth_header("GET", base_url, params)
        resp = requests.get(base_url, params=params, headers={"Authorization": auth, "Accept": "application/json"})
        tests["records_api_messages"] = {"status": resp.status_code, "body": resp.json() if resp.content else {}}
    except Exception as e:
        tests["records_api_messages"] = {"error": str(e)}

    # 9. Activity table — sample rows to discover column names
    try:
        r = _suiteql_request("SELECT * FROM activity WHERE ROWNUM <= 3", offset=0)
        tests["activity_sample"] = r.get("items", [])
    except Exception as e:
        tests["activity_sample"] = {"error": str(e)}

    # 10. Activity count this month using 'date' column (common name)
    try:
        q = f"""SELECT COUNT(*) AS cnt FROM activity a
                WHERE a.date >= TO_DATE({start}, 'MM/DD/YYYY')
                  AND a.date <  TO_DATE({end}, 'MM/DD/YYYY')"""
        r = _suiteql_request(q, offset=0)
        tests["activity_this_month_by_date"] = r.get("items", [])
    except Exception as e:
        tests["activity_this_month_by_date"] = {"error": str(e)}

    # 11. RESTlet test — call customscript4417 directly
    try:
        import os as _os2
        from processor.netsuite import _call_restlet
        script_id = _os2.environ.get("NS_RESTLET_SCRIPT_ID", "")
        deploy_id = _os2.environ.get("NS_RESTLET_DEPLOY_ID", "1")
        if not script_id:
            tests["restlet"] = {"error": "NS_RESTLET_SCRIPT_ID env var not set"}
        else:
            result = _call_restlet(script_id, deploy_id, {"month": str(month), "year": str(year)})
            # Return count + first 3 rows so we can see field names
            tests["restlet"] = {
                "script_id": script_id,
                "count": result.get("count", "?"),
                "sample": result.get("results", [])[:3],
                "raw_keys": list(result.get("results", [{}])[0].keys()) if result.get("results") else []
            }
    except Exception as e:
        tests["restlet"] = {"error": str(e)}

    return jsonify({"month": month, "year": year, "tests": tests})


# ---------------------------------------------------------------------------
# Async pull endpoints
# ---------------------------------------------------------------------------

def _run_pull_job(job_id: str, month: int, year: int) -> None:
    """Background thread: pull NS data, process, store result in _jobs."""
    try:
        _set_job(job_id, status="running", message="Connecting to NetSuite…")

        def progress(msg: str):
            _set_job(job_id, message=msg)

        invoices, credits = pull_netsuite_data(progress_cb=progress)
        logger.info("Job %s: pull returned %d invoices, %d credits",
                    job_id, len(invoices), len(credits))
        if not credits:
            logger.warning("Job %s: 0 credits returned — credit totals will be blank", job_id)

        _set_job(job_id, message=f"Processing {len(invoices)} invoices…")
        accounts = process_collections(invoices, credits, month, year)
        logger.info("Job %s: process_collections returned %d accounts", job_id, len(accounts))

        preview = _build_preview(accounts, month, year)
        logger.info("Job %s: preview built: %s", job_id, preview)
        # Store atomically — status+preview in one update so poll never sees done without preview
        with _jobs_lock:
            _jobs.setdefault(job_id, {}).update({"status": "done", "preview": preview})

    except RuntimeError as e:
        logger.error("Job %s RuntimeError: %s", job_id, e)
        _set_job(job_id, status="error", error=str(e))
    except Exception as e:
        logger.exception("Job %s unexpected error", job_id)
        _set_job(job_id, status="error", error=f"{type(e).__name__}: {e}")


@app.route("/pull/start", methods=["POST"])
def pull_start():
    """Start a background NS pull. Returns {job_id} immediately."""
    data = request.get_json(force=True)
    month = int(data.get("month", datetime.date.today().month))
    year  = int(data.get("year",  datetime.date.today().year))

    job_id = uuid.uuid4().hex
    _set_job(job_id, status="pending", month=month, year=year)

    t = threading.Thread(target=_run_pull_job, args=(job_id, month, year), daemon=True)
    t.start()
    logger.info("Started pull job %s for %d/%d", job_id, month, year)
    return jsonify({"job_id": job_id})


@app.route("/pull/status/<job_id>")
def pull_status(job_id: str):
    """Poll for job status. Returns {status, preview?, error?, message?}."""
    job = _get_job(job_id)
    if not job:
        return jsonify({"error": "Job not found"}), 404
    return jsonify(job)


# Keep old /pull endpoint for backwards compatibility (still async internally)
@app.route("/pull", methods=["POST"])
def pull():
    """Legacy pull endpoint — now delegates to async pull/start + immediate poll."""
    return pull_start()


# ---------------------------------------------------------------------------
# Generate endpoints
# ---------------------------------------------------------------------------

def _run_generate_job(job_id: str, month: int, year: int) -> None:
    """Background thread: pull + generate XLSX, store bytes in _jobs."""
    try:
        _set_job(job_id, status="running", message="Pulling from NetSuite…")

        def progress(msg: str):
            _set_job(job_id, message=msg)

        invoices, credits = pull_netsuite_data(progress_cb=progress)
        _set_job(job_id, message=f"Generating report for {len(invoices)} invoices…")
        accounts   = process_collections(invoices, credits, month, year)
        xlsx_bytes = build_workbook(accounts, month, year)
        _set_job(job_id, status="done", xlsx=xlsx_bytes, month=month, year=year)
        logger.info("Job %s: generate complete (%d bytes)", job_id, len(xlsx_bytes))
    except RuntimeError as e:
        logger.error("Job %s RuntimeError: %s", job_id, e)
        _set_job(job_id, status="error", error=str(e))
    except Exception as e:
        logger.exception("Job %s unexpected error", job_id)
        _set_job(job_id, status="error", error=f"{type(e).__name__}: {e}")


@app.route("/generate/start", methods=["POST"])
def generate_start():
    """Start async generate from NS. Returns {job_id}."""
    data  = request.get_json(force=True)
    month = int(data.get("month", datetime.date.today().month))
    year  = int(data.get("year",  datetime.date.today().year))

    job_id = uuid.uuid4().hex
    _set_job(job_id, status="pending")
    t = threading.Thread(target=_run_generate_job, args=(job_id, month, year), daemon=True)
    t.start()
    return jsonify({"job_id": job_id})


@app.route("/generate/status/<job_id>")
def generate_status(job_id: str):
    """Poll for generate job status."""
    job = _get_job(job_id)
    if not job:
        return jsonify({"error": "Job not found"}), 404
    # Don't return xlsx bytes in status poll — just status/error/message
    safe = {k: v for k, v in job.items() if k != "xlsx"}
    return jsonify(safe)


@app.route("/generate/download/<job_id>")
def generate_download(job_id: str):
    """Download the XLSX once the generate job is done."""
    job = _get_job(job_id)
    if not job:
        return jsonify({"error": "Job not found"}), 404
    if job.get("status") == "error":
        return jsonify({"error": job.get("error", "Unknown error")}), 500
    if job.get("status") != "done":
        return jsonify({"error": "Not ready yet"}), 202
    xlsx_bytes = job.get("xlsx")
    if not xlsx_bytes:
        return jsonify({"error": "No file data"}), 500
    return _xlsx_response(xlsx_bytes, job["month"], job["year"])


@app.route("/generate", methods=["POST"])
def generate():
    """
    Generate and return the XLSX file.
    Accepts either:
      (a) multipart form with invoice_file + credits_file + month + year
      (b) JSON with {source: "netsuite", month, year}
    """
    if request.content_type and "multipart/form-data" in request.content_type:
        return _generate_from_upload()
    return _generate_from_netsuite()


def _generate_from_upload():
    invoice_file = request.files.get("invoice_file")
    credits_file = request.files.get("credits_file")
    month = int(request.form.get("month", datetime.date.today().month))
    year  = int(request.form.get("year",  datetime.date.today().year))

    if not invoice_file or not credits_file:
        return jsonify({"error": "Both invoice_file and credits_file are required."}), 400

    try:
        invoices = parse_invoices(invoice_file.read())
        credits  = parse_credits(credits_file.read())
        accounts = process_collections(invoices, credits, month, year)
        xlsx_bytes = build_workbook(accounts, month, year)
    except Exception as e:
        logger.exception("Error generating report from upload")
        return jsonify({"error": str(e)}), 500

    return _xlsx_response(xlsx_bytes, month, year)


def _generate_from_netsuite():
    """Synchronous NS generate — kept for upload path compatibility."""
    data  = request.get_json(force=True)
    month = int(data.get("month", datetime.date.today().month))
    year  = int(data.get("year",  datetime.date.today().year))

    try:
        invoices, credits = pull_netsuite_data()
        accounts   = process_collections(invoices, credits, month, year)
        xlsx_bytes = build_workbook(accounts, month, year)
    except RuntimeError as e:
        return jsonify({"error": str(e)}), 400
    except Exception as e:
        logger.exception("Error generating report from NetSuite")
        return jsonify({"error": str(e)}), 500

    return _xlsx_response(xlsx_bytes, month, year)


def _xlsx_response(xlsx_bytes: bytes, month: int, year: int):
    month_name = datetime.date(year, month, 1).strftime("%B_%Y")
    filename = f"Collections_Review_{month_name}.xlsx"
    return send_file(
        io.BytesIO(xlsx_bytes),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name=filename,
    )


def _build_preview(accounts, month, year):
    from collections import Counter
    status_counts = Counter(
        a.suggested_status for a in accounts if a.section == "actionable"
    )
    return {
        "status": "ok",
        "month": month,
        "year": year,
        "total_accounts": len(accounts),
        "section_counts": {
            "actionable":    sum(1 for a in accounts if a.section == "actionable"),
            "current_only":  sum(1 for a in accounts if a.section == "current_only"),
            "autopay":       sum(1 for a in accounts if a.section == "autopay"),
        },
        "status_counts": dict(status_counts),
        "errors": [],
    }


# ---------------------------------------------------------------------------
# Metrics endpoints
# ---------------------------------------------------------------------------

def _parse_review_xlsx(raw_bytes: bytes) -> list | None:
    """
    Parse a Collections Review XLSX and return a list of AccountSummary objects
    with collect_as, suggested_status, collections_assignment, and raw_balances
    populated from the file.  Returns None if parsing fails.

    Column names expected (from excel_writer.OUTPUT_COLUMNS):
      Collect As, Suggested Status, Collections Assignment,
      Current Balance, 30+ Balance, 60+ Balance, 90+ Balance,
      120+ Balance, 150+ Balance, 180+ Balance, Finance Charges
    """
    from processor.logic import AccountSummary
    import io as _io

    BALANCE_COL_MAP = {
        "Current Balance":  "Current",
        "30+ Balance":      "30+",
        "60+ Balance":      "60+",
        "90+ Balance":      "90+",
        "120+ Balance":     "120+",
        "150+ Balance":     "150+",
        "180+ Balance":     "180+",
        "Finance Charges":  "Finance Charges",
    }

    try:
        import openpyxl as _xl
        wb = _xl.load_workbook(_io.BytesIO(raw_bytes), read_only=True, data_only=True)

        # Scan all sheets for the one containing "Collect As" — the file may have
        # a manually-added summary sheet before the main data sheet.
        header_idx = None
        headers: list[str] = []
        rows = []
        for ws in wb.worksheets:
            sheet_rows = list(ws.rows)
            for i, row in enumerate(sheet_rows):
                vals = [str(c.value or "").strip() for c in row]
                if "Collect As" in vals:
                    header_idx = i
                    headers = vals
                    rows = sheet_rows
                    break
            if header_idx is not None:
                logger.info("review XLSX: found 'Collect As' header in sheet '%s'", ws.title)
                break

        if header_idx is None:
            logger.warning("review XLSX: could not find 'Collect As' header row in any sheet")
            return None

        def col_idx(name: str) -> int | None:
            # Exact match first
            try:
                return headers.index(name)
            except ValueError:
                pass
            # Word-set match: all words of `name` must appear in the header.
            # Handles "Suggested November 2026 Status" for target "Suggested Status"
            # because {"suggested","status"} ⊆ {"suggested","november","2026","status"}.
            name_words = set(name.lower().split())
            for j, h in enumerate(headers):
                if name_words.issubset(set(h.lower().split())):
                    return j
            return None

        ci_ca    = col_idx("Collect As")
        ci_st    = col_idx("Suggested Status")
        ci_as    = col_idx("Collections Assignment")
        if ci_ca is None:
            return None

        balance_cols: dict[str, int] = {}
        for col_name, bucket in BALANCE_COL_MAP.items():
            idx = col_idx(col_name)
            if idx is not None:
                balance_cols[bucket] = idx

        accounts: list[AccountSummary] = []
        for row in rows[header_idx + 1:]:
            cells = [c.value for c in row]
            if not cells or ci_ca >= len(cells):
                continue
            ca = str(cells[ci_ca] or "").strip()
            if not ca or ca.startswith("—") or ca.lower() in ("collect as", ""):
                continue

            status     = str(cells[ci_st]  or "").strip() if ci_st  is not None and ci_st  < len(cells) else ""
            assignment = str(cells[ci_as]  or "").strip() if ci_as  is not None and ci_as  < len(cells) else ""

            acc = AccountSummary(collect_as=ca)
            acc.suggested_status      = status
            acc.collections_assignment = assignment
            # Populate raw_balances from the file
            for bucket, idx in balance_cols.items():
                if idx < len(cells):
                    try:
                        acc.raw_balances[bucket] = float(cells[idx] or 0)
                    except (TypeError, ValueError):
                        pass
            # Mirror raw_balances → balances so total_raw_balance works
            for bucket in acc.raw_balances:
                acc.balances[bucket] = acc.raw_balances[bucket]

            accounts.append(acc)

        logger.info("review XLSX: parsed %d account rows", len(accounts))
        return accounts if accounts else None

    except Exception as e:
        logger.warning("review XLSX parse error: %s", e)
        return None


def _parse_letterstream_csv(raw_bytes: bytes) -> set[str]:
    """
    Parse a LetterStream activity export CSV and return the set of account IDs
    found in the Job Name column.  Line 1 is a title row — skip it.
    """
    import re as _re
    pat = _re.compile(r"([0-9]{2}[A-Z]{2,5}[0-9]{2,5})", _re.I)
    ids: set[str] = set()
    try:
        text = raw_bytes.decode("utf-8-sig", errors="replace")
        lines = text.splitlines()
        if len(lines) > 1:
            reader = csv.DictReader(lines[1:])
            for row in reader:
                job = row.get("Job Name") or row.get(list(row.keys())[0] if row else "") or ""
                m = pat.search(str(job))
                if m:
                    ids.add(m.group(1).upper())
    except Exception as e:
        logger.warning("LetterStream parse error: %s", e)
    return ids


def _run_metrics_job(job_id: str, month: int, year: int,
                     letterstream_ids: set[str],
                     review_accounts: list | None = None) -> None:
    """Background thread: pull NS data + metrics data, compute metrics, store result."""
    try:
        def progress(msg: str):
            _set_job(job_id, message=msg)

        if review_accounts is not None:
            # Use pre-parsed assignments from the uploaded review file
            accounts = review_accounts
            logger.info("Metrics job %s: using %d accounts from uploaded review XLSX",
                        job_id, len(accounts))
        else:
            # Fall back: re-derive assignments from live NetSuite data
            _set_job(job_id, status="running", message="Pulling invoices from NetSuite…")
            invoices, credits = pull_netsuite_data(progress_cb=progress)
            _set_job(job_id, message=f"Processing {len(invoices)} invoices…")
            accounts = process_collections(invoices, credits, month, year)
            logger.info("Metrics job %s: derived %d accounts from live pull (no review file uploaded)",
                        job_id, len(accounts))

            # Diagnostic logs (live pull path only)
            fc_nonzero = [(a.collect_as, a.raw_balances.get("Finance Charges", 0.0))
                          for a in accounts if a.raw_balances.get("Finance Charges", 0.0) > 0.01]
            logger.info("Metrics job %s: %d accounts have non-zero FC; sample: %s",
                        job_id, len(fc_nonzero), fc_nonzero[:5])
            dso_sample = [(a.collect_as[:30], round(a.oldest_dso or 0))
                          for a in accounts if a.oldest_dso is not None][:5]
            logger.info("Metrics job %s: DSO sample (from due date): %s", job_id, dso_sample)

        _set_job(job_id, status="running", message="Pulling collections notes and emails from NetSuite…")
        notes, messages = pull_metrics_data(month, year, progress_cb=progress)

        _set_job(job_id, message="Building metrics report…")
        xlsx_bytes = build_metrics_workbook(
            accounts=accounts,
            notes=notes,
            messages=messages,
            letterstream_ids=letterstream_ids,
            sf_calls={},   # Salesforce integration placeholder
            month=month,
            year=year,
        )
        _set_job(job_id, status="done", xlsx=xlsx_bytes, month=month, year=year)
        logger.info("Metrics job %s complete (%d bytes)", job_id, len(xlsx_bytes))

    except RuntimeError as e:
        logger.error("Metrics job %s RuntimeError: %s", job_id, e)
        _set_job(job_id, status="error", error=str(e))
    except Exception as e:
        logger.exception("Metrics job %s unexpected error", job_id)
        _set_job(job_id, status="error", error=f"{type(e).__name__}: {e}")


@app.route("/metrics/start", methods=["POST"])
def metrics_start():
    """
    Start a background metrics job.
    Accepts multipart/form-data with optional fields:
      month (int), year (int), letterstream_file (CSV upload)
    Returns {job_id}.
    """
    month = int(request.form.get("month", datetime.date.today().month))
    year  = int(request.form.get("year",  datetime.date.today().year))

    review_accounts = None
    rv_file = request.files.get("review_file")
    if rv_file:
        review_accounts = _parse_review_xlsx(rv_file.read())
        if review_accounts is None:
            logger.warning("review XLSX upload could not be parsed — will re-derive from live data")
        else:
            logger.info("review XLSX: %d accounts loaded", len(review_accounts))

    letterstream_ids: set[str] = set()
    ls_file = request.files.get("letterstream_file")
    if ls_file:
        letterstream_ids = _parse_letterstream_csv(ls_file.read())
        logger.info("LetterStream: %d account IDs parsed", len(letterstream_ids))

    job_id = uuid.uuid4().hex
    _set_job(job_id, status="pending", month=month, year=year)
    t = threading.Thread(
        target=_run_metrics_job,
        args=(job_id, month, year, letterstream_ids, review_accounts),
        daemon=True,
    )
    t.start()
    logger.info("Started metrics job %s for %d/%d", job_id, month, year)
    return jsonify({"job_id": job_id})


@app.route("/metrics/status/<job_id>")
def metrics_status(job_id: str):
    """Poll for metrics job status."""
    job = _get_job(job_id)
    if not job:
        return jsonify({"error": "Job not found"}), 404
    safe = {k: v for k, v in job.items() if k != "xlsx"}
    return jsonify(safe)


@app.route("/metrics/download/<job_id>")
def metrics_download(job_id: str):
    """Download the metrics XLSX once the job is done."""
    job = _get_job(job_id)
    if not job:
        return jsonify({"error": "Job not found"}), 404
    if job.get("status") == "error":
        return jsonify({"error": job.get("error", "Unknown error")}), 500
    if job.get("status") != "done":
        return jsonify({"error": "Not ready yet"}), 202
    xlsx_bytes = job.get("xlsx")
    if not xlsx_bytes:
        return jsonify({"error": "No file data"}), 500
    m, y = job["month"], job["year"]
    month_name = datetime.date(y, m, 1).strftime("%B_%Y")
    filename = f"Collections_Metrics_{month_name}.xlsx"
    return send_file(
        io.BytesIO(xlsx_bytes),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name=filename,
    )


# ---------------------------------------------------------------------------
# Metrics Framework — persistent monthly framework loaded from review XLSX
# ---------------------------------------------------------------------------
# Single-process (gunicorn --workers 1) so module-level state is safe.

_framework: dict = {}           # keys: accounts, month, year, rep_counts, ls_ids
_framework_lock = threading.Lock()


def _set_framework(**kwargs) -> None:
    with _framework_lock:
        _framework.update(kwargs)


def _get_framework() -> dict:
    with _framework_lock:
        return dict(_framework)


@app.route("/metrics/upload-framework", methods=["POST"])
def metrics_upload_framework():
    """
    Upload the monthly Collections Review XLSX to set the metrics framework.
    Accepts multipart/form-data:
      review_file   — required: the Collections Review XLSX for this month
      month, year   — optional: defaults to current month/year
    Returns JSON with account counts per rep.
    """
    month = int(request.form.get("month", datetime.date.today().month))
    year  = int(request.form.get("year",  datetime.date.today().year))

    rv_file = request.files.get("review_file")
    if not rv_file:
        return jsonify({"error": "review_file is required"}), 400

    accounts = _parse_review_xlsx(rv_file.read())
    if accounts is None:
        return jsonify({"error": "Could not parse the review XLSX. Make sure it was generated by this app."}), 400

    # Count per rep for confirmation
    from collections import Counter
    rep_counts = Counter(a.collections_assignment for a in accounts if a.collections_assignment)

    _set_framework(accounts=accounts, month=month, year=year, rep_counts=dict(rep_counts), ls_ids=set())
    logger.info("Framework loaded: %d/%d, %d accounts, reps: %s", month, year, len(accounts), dict(rep_counts))

    # Compute a baseline metrics view (zero activity) so the UI can show the
    # table immediately without waiting for a NetSuite refresh.
    from processor.metrics import compute_metrics, metrics_to_json
    baseline = compute_metrics(
        accounts=accounts, notes=[], messages=[],
        letterstream_ids=set(), sf_calls={},
        month=month, year=year,
    )
    baseline_json = metrics_to_json(baseline, month, year)

    month_name = datetime.date(year, month, 1).strftime("%B %Y")
    return jsonify({
        "ok": True,
        "month": month,
        "year":  year,
        "month_name": month_name,
        "total_accounts": len(accounts),
        "rep_counts": dict(rep_counts),
        "baseline": baseline_json,
    })


@app.route("/metrics/upload-letterstream", methods=["POST"])
def metrics_upload_letterstream():
    """Upload LetterStream CSV to update the letter confirmation set."""
    ls_file = request.files.get("letterstream_file")
    if not ls_file:
        return jsonify({"error": "letterstream_file is required"}), 400

    ids = _parse_letterstream_csv(ls_file.read())
    _set_framework(ls_ids=ids)
    logger.info("LetterStream updated: %d account IDs", len(ids))
    return jsonify({"ok": True, "letter_count": len(ids)})


def _run_refresh_job(job_id: str, month: int, year: int) -> None:
    """Background thread: pull all live NS data, compute metrics."""
    try:
        def progress(msg: str):
            _set_job(job_id, message=msg)

        _set_job(job_id, status="running", message="Pulling invoices from NetSuite…")
        invoices, credits = pull_netsuite_data(progress_cb=progress)
        _set_job(job_id, message=f"Processing {len(invoices)} invoices…")
        accounts = process_collections(invoices, credits, month, year)
        logger.info("Refresh job %s: %d accounts from live pull", job_id, len(accounts))

        fc_nonzero = [(a.collect_as, a.raw_balances.get("Finance Charges", 0.0))
                      for a in accounts if a.raw_balances.get("Finance Charges", 0.0) > 0.01]
        logger.info("Refresh job %s: %d accounts with non-zero FC; sample: %s",
                    job_id, len(fc_nonzero), fc_nonzero[:5])

        ls_ids = _get_framework().get("ls_ids", set())

        _set_job(job_id, status="running", message="Pulling collections notes and emails from NetSuite…")
        notes, messages = pull_metrics_data(month, year, progress_cb=progress)
        logger.info("Refresh job %s: %d notes, %d messages", job_id, len(notes), len(messages))

        unique_authors = sorted({m.get("author", "") for m in messages if m.get("author")})
        logger.info("Refresh job %s: unique message authors (%d): %s",
                    job_id, len(unique_authors), unique_authors[:20])
        unique_employees = sorted({n.get("employee", "") for n in notes if n.get("employee")})
        logger.info("Refresh job %s: unique note employees (%d): %s",
                    job_id, len(unique_employees), unique_employees[:20])

        _set_job(job_id, message="Computing metrics…")
        metrics_by_rep = compute_metrics(
            accounts=accounts,
            notes=notes,
            messages=messages,
            letterstream_ids=ls_ids,
            sf_calls={},
            month=month,
            year=year,
        )

        result = metrics_to_json(metrics_by_rep, month, year)
        _set_job(job_id, status="done", result=result)
        logger.info("Refresh job %s complete", job_id)

    except RuntimeError as e:
        logger.error("Refresh job %s RuntimeError: %s", job_id, e)
        _set_job(job_id, status="error", error=str(e))
    except Exception as e:
        logger.exception("Refresh job %s unexpected error", job_id)
        _set_job(job_id, status="error", error=f"{type(e).__name__}: {e}")


@app.route("/metrics/refresh/start", methods=["POST"])
def metrics_refresh_start():
    """Start an async metrics refresh pulling all live NS data. Returns {job_id}."""
    data  = request.get_json(force=True, silent=True) or {}
    month = int(data.get("month", datetime.date.today().month))
    year  = int(data.get("year",  datetime.date.today().year))

    job_id = uuid.uuid4().hex
    _set_job(job_id, status="pending")
    t = threading.Thread(target=_run_refresh_job, args=(job_id, month, year), daemon=True)
    t.start()
    logger.info("Started refresh job %s for %d/%d", job_id, month, year)
    return jsonify({"job_id": job_id})


@app.route("/metrics/refresh/status/<job_id>")
def metrics_refresh_status(job_id: str):
    """Poll refresh job status. Returns {status, message?, result?, error?}."""
    job = _get_job(job_id)
    if not job:
        return jsonify({"error": "Job not found"}), 404
    safe = {k: v for k, v in job.items() if k not in ("xlsx",)}
    return jsonify(safe)


@app.route("/metrics/framework-status")
def metrics_framework_status():
    """Return LetterStream letter count (the only server-side state kept between refreshes)."""
    fw = _get_framework()
    return jsonify({"letter_count": len(fw.get("ls_ids", set()))})


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=False)
