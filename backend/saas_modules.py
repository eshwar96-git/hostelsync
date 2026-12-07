"""Modular SaaS extensions for HostelSync (Bulk Import, Room History, and Phase 3-5 modules)."""

from __future__ import annotations

import base64
import csv
import io
import re
from datetime import datetime
from typing import Any

from openpyxl import Workbook, load_workbook


def _now_iso() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def _norm_phone(phone: str) -> str:
    digits = re.sub(r"\D", "", str(phone or ""))
    return digits[-10:] if len(digits) > 10 else digits


IMPORT_HEADERS = [
    "full_name",
    "phone",
    "email",
    "room_number",
    "bed_label",
    "course_or_work",
    "college_name",
    "academic_year",
    "parent_name",
    "parent_phone",
    "emergency_contact",
    "permanent_address",
    "fee_amount",
    "security_deposit",
    "previous_balance",
    "in_hostel",
    "payment_done",
]


def build_import_template_xlsx() -> bytes:
    """Generate a downloadable .xlsx template for Bulk Student Import."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Students_Import_Template"
    ws.append(IMPORT_HEADERS)
    ws.append([
        "Rahul Sharma",
        "+91-9811199999",
        "rahul@student.edu",
        "101",
        "Bed 3",
        "B.Tech CSE",
        "National Institute of Tech",
        "2nd Year",
        "Suresh Sharma",
        "+91-9811188888",
        "+91-9811177777",
        "12 MG Road, Bengaluru",
        5000,
        10000,
        0,
        "yes",
        "no",
    ])
    buf = io.BytesIO()
    wb.save(buf)
    wb.close()
    return buf.getvalue()


def parse_import_file(file_name: str, content_b64: str) -> list[dict[str, Any]]:
    """Parse base64-encoded CSV or XLSX into normalized row dicts."""
    raw = base64.b64decode(content_b64)
    lower = (file_name or "").lower()
    rows: list[dict[str, Any]] = []

    if lower.endswith(".csv"):
        text = raw.decode("utf-8-sig", errors="replace")
        reader = csv.DictReader(io.StringIO(text))
        for idx, row in enumerate(reader, start=2):
            cleaned = {str(k).strip().lower(): (str(v).strip() if v is not None else "") for k, v in row.items() if k}
            cleaned["_row_num"] = idx
            rows.append(cleaned)
        return rows

    if lower.endswith(".xlsx"):
        wb = load_workbook(io.BytesIO(raw), data_only=True)
        try:
            ws = wb.active
            all_rows = list(ws.iter_rows(values_only=True))
        finally:
            wb.close()
        if not all_rows:
            return []
        headers = [str(h or "").strip().lower() for h in all_rows[0]]
        for idx, vals in enumerate(all_rows[1:], start=2):
            if not any(vals):
                continue
            item = {headers[i]: (str(vals[i]).strip() if i < len(vals) and vals[i] is not None else "") for i in range(len(headers)) if headers[i]}
            item["_row_num"] = idx
            rows.append(item)
        return rows

    raise ValueError("Unsupported file format. Please upload a .csv or .xlsx file.")


def build_error_report_csv(error_rows: list[dict[str, Any]]) -> bytes:
    """Generate a downloadable CSV error report for failed/skipped import rows."""
    buf = io.StringIO()
    writer = csv.writer(buf)
    writer.writerow(["row_number", "full_name", "phone", "room_number", "bed_label", "status", "reason"])
    for err in error_rows:
        writer.writerow([
            err.get("row_number", ""),
            err.get("full_name", ""),
            err.get("phone", ""),
            err.get("room_number", ""),
            err.get("bed_label", ""),
            err.get("status", "failed"),
            err.get("reason", ""),
        ])
    return buf.getvalue().encode("utf-8")
