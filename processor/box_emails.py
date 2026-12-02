"""
Box API reader for collections email metrics.
Finds the most recent NetSuite search results file in the Collections Review
Box folder and returns normalised message rows for metrics computation.

Required env vars:
  BOX_CLIENT_ID      — Box app Client ID
  BOX_CLIENT_SECRET  — Box app Client Secret
  BOX_FOLDER_ID      — Box folder ID (default: 443363672902)
"""
from __future__ import annotations

import io
import logging
import os
import re

import requests

logger = logging.getLogger(__name__)

BOX_AUTH_URL   = "https://api.box.com/oauth2/token"
BOX_API_BASE   = "https://api.box.com/2.0"
BOX_FOLDER_ID  = "443363672902"

_ACCT_PATTERN = re.compile(r"([0-9]{2}[A-Z]{2,5}[0-9]{2,5})", re.I)


def _get_token() -> str:
    client_id     = os.environ.get("BOX_CLIENT_ID", "")
    client_secret = os.environ.get("BOX_CLIENT_SECRET", "")
    if not client_id or not client_secret:
        raise RuntimeError(
            "BOX_CLIENT_ID and BOX_CLIENT_SECRET must be set as environment variables."
        )
    resp = requests.post(BOX_AUTH_URL, data={
        "grant_type":    "client_credentials",
        "client_id":     client_id,
        "client_secret": client_secret,
        "box_subject_type": "enterprise",
        "box_subject_id":   os.environ.get("BOX_ENTERPRISE_ID", ""),
    }, timeout=30)
    if resp.status_code != 200:
        raise RuntimeError(f"Box auth failed ({resp.status_code}): {resp.text[:300]}")
    return resp.json()["access_token"]


def _list_folder(token: str, folder_id: str) -> list[dict]:
    url  = f"{BOX_API_BASE}/folders/{folder_id}/items"
    resp = requests.get(url, headers={"Authorization": f"Bearer {token}"},
                        params={"fields": "id,name,modified_at,type", "limit": 200},
                        timeout=30)
    if resp.status_code != 200:
        raise RuntimeError(f"Box folder listing failed ({resp.status_code}): {resp.text[:300]}")
    return resp.json().get("entries", [])


def _download_file(token: str, file_id: str) -> bytes:
    url  = f"{BOX_API_BASE}/files/{file_id}/content"
    resp = requests.get(url, headers={"Authorization": f"Bearer {token}"},
                        timeout=60, allow_redirects=True)
    if resp.status_code != 200:
        raise RuntimeError(f"Box file download failed ({resp.status_code}): {resp.text[:300]}")
    return resp.content


def _parse_xlsx(data: bytes, month: int, year: int) -> list[dict]:
    """
    Parse the NetSuite search results Excel file.
    Expected columns (0-indexed): B=Date(1), C=Subject(2), N=Author(13)
    Returns normalised message rows: {customer, author, date, subject}
    """
    import openpyxl
    wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    ws = wb.active

    rows_out: list[dict] = []
    header_skipped = False

    for row in ws.iter_rows(values_only=True):
        if not header_skipped:
            header_skipped = True
            continue

        if not row or all(v is None for v in row):
            continue

        # Columns are 0-indexed after iter_rows values_only
        date_val    = row[1]  if len(row) > 1  else None   # B: Date
        subject_val = row[2]  if len(row) > 2  else None   # C: Subject
        author_val  = row[13] if len(row) > 13 else None   # N: Author

        if not subject_val and not author_val:
            continue

        subject = str(subject_val).strip() if subject_val else ""
        author  = str(author_val).strip()  if author_val  else ""

        # Extract account ID from Subject (e.g. "02SWJ100***Past Due...")
        acct_match = _ACCT_PATTERN.search(subject)
        customer   = acct_match.group(1).upper() if acct_match else subject[:40]

        # Format date
        if hasattr(date_val, "strftime"):
            date_str = date_val.strftime("%m/%d/%Y")
        else:
            date_str = str(date_val) if date_val else ""

        rows_out.append({
            "customer": customer,
            "author":   author,
            "date":     date_str,
            "subject":  subject,
        })

    wb.close()
    logger.info("Box email file: parsed %d rows for %d/%d", len(rows_out), month, year)
    return rows_out


def pull_emails_from_box(month: int, year: int) -> list[dict]:
    """
    Find the most recent .xlsx file in the Collections Review Box folder
    and return normalised message rows for the given month/year.

    Falls back gracefully — raises RuntimeError on hard failures so the
    caller can decide whether to fall back to SuiteQL or surface the error.
    """
    folder_id = os.environ.get("BOX_FOLDER_ID", BOX_FOLDER_ID)

    token   = _get_token()
    entries = _list_folder(token, folder_id)

    # Filter to xlsx files only, sort by modified_at descending
    xlsx_files = [
        e for e in entries
        if e.get("type") == "file" and e.get("name", "").lower().endswith(".xlsx")
    ]
    if not xlsx_files:
        raise RuntimeError(f"No .xlsx files found in Box folder {folder_id}")

    xlsx_files.sort(key=lambda e: e.get("modified_at", ""), reverse=True)
    latest = xlsx_files[0]
    logger.info("Box email: using file '%s' (modified %s)",
                latest["name"], latest.get("modified_at", ""))

    data = _download_file(token, latest["id"])
    return _parse_xlsx(data, month, year)
