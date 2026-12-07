"""Core business logic, SQLite persistence, Excel sync, and owner reminder engine."""

from __future__ import annotations

import hashlib
import hmac
import json
import os
import re
import secrets
import smtplib
import sqlite3
from contextlib import contextmanager
from datetime import datetime, date, timedelta
from email.message import EmailMessage
from pathlib import Path
from typing import Any, Iterator
from urllib.parse import quote

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


BASE_DIR = Path(__file__).resolve().parent.parent
DATA_DIR = Path(os.environ.get("HOSTELSYNC_DATA_DIR", str(BASE_DIR / "data")))
DB_PATH = Path(os.environ.get("HOSTELSYNC_DB_PATH", str(DATA_DIR / "hostel.db")))
EXCEL_PATH = DATA_DIR / "hostel_payments.xlsx"
REMINDER_LOG_PATH = DATA_DIR / "owner_reminders_log.json"


def _now_iso() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def _today_iso() -> str:
    return date.today().strftime("%Y-%m-%d")


def _add_one_month(date_str: str) -> str:
    try:
        base = datetime.strptime(date_str.strip(), "%Y-%m-%d").date()
    except Exception:
        base = date.today()
    if base < date.today():
        base = date.today()
    month = base.month + 1
    year = base.year + (month - 1) // 12
    month = ((month - 1) % 12) + 1
    # Clamp day to valid end-of-month
    for day in (base.day, 28):
        try:
            return date(year, month, day).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return (base + timedelta(days=30)).strftime("%Y-%m-%d")


def _hash_password(password: str, salt: str | None = None) -> str:
    salt = salt or secrets.token_hex(16)
    dk = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt.encode("utf-8"), 100_000)
    return f"{salt}${dk.hex()}"


def _verify_password(password: str, stored_hash: str) -> bool:
    if not stored_hash or "$" not in stored_hash:
        return False
    salt, expected = stored_hash.split("$", 1)
    dk = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt.encode("utf-8"), 100_000)
    return hmac.compare_digest(dk.hex(), expected)


def _slug_username(full_name: str) -> str:
    base = re.sub(r"[^a-z0-9]+", "", full_name.lower().split()[0] if full_name.strip() else "student")
    return base or "student"


def _normalize_phone(phone: str) -> str:
    digits = re.sub(r"\D", "", phone or "")
    return digits[-10:] if len(digits) > 10 else digits


class HostelService:
    """Manages hostel rooms, beds, student presence, Excel exports, and owner reminders."""

    def __init__(self, db_path: Path = DB_PATH, excel_path: Path = EXCEL_PATH) -> None:
        self.db_path = db_path
        self.excel_path = excel_path
        self.reminder_log_path = self.db_path.parent / "owner_reminders_log.json"
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self._init_db()
        self._seed_if_empty()
        self.sync_excel()

    @contextmanager
    def _connect(self) -> Iterator[sqlite3.Connection]:
        conn = sqlite3.connect(self.db_path)
        conn.row_factory = sqlite3.Row
        conn.execute("PRAGMA foreign_keys = ON")
        try:
            yield conn
            conn.commit()
        except Exception:
            conn.rollback()
            raise
        finally:
            conn.close()

    def _init_db(self) -> None:
        with self._connect() as conn:
            conn.executescript(
                """
                CREATE TABLE IF NOT EXISTS owner_settings (
                    id INTEGER PRIMARY KEY CHECK (id = 1),
                    hostel_name TEXT NOT NULL DEFAULT 'hostel defalut name',
                    hostel_code TEXT NOT NULL DEFAULT 'HOSTEL01',
                    owner_name TEXT NOT NULL DEFAULT 'Rajesh Sharma',
                    owner_email TEXT NOT NULL DEFAULT 'owner@greenviewhostel.demo',
                    owner_phone TEXT NOT NULL DEFAULT '+91-9876543210',
                    owner_username TEXT NOT NULL DEFAULT 'owner',
                    owner_password_hash TEXT NOT NULL DEFAULT '',
                    upi_id TEXT NOT NULL DEFAULT 'greenviewhostel@upi',
                    upi_payee_name TEXT NOT NULL DEFAULT 'GreenView Student Hostel',
                    bank_name TEXT NOT NULL DEFAULT 'State Bank of India',
                    bank_account_name TEXT NOT NULL DEFAULT 'Rajesh Sharma - GreenView Hostel',
                    bank_account_number TEXT NOT NULL DEFAULT '304591827364',
                    bank_ifsc TEXT NOT NULL DEFAULT 'SBIN0001234',
                    bank_branch TEXT NOT NULL DEFAULT 'MG Road Branch',
                    auto_remind_on_pending INTEGER NOT NULL DEFAULT 1,
                    smtp_host TEXT NOT NULL DEFAULT '',
                    smtp_port INTEGER NOT NULL DEFAULT 587,
                    smtp_user TEXT NOT NULL DEFAULT '',
                    smtp_password TEXT NOT NULL DEFAULT ''
                );

                CREATE TABLE IF NOT EXISTS rooms (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    room_number TEXT NOT NULL UNIQUE,
                    floor TEXT NOT NULL DEFAULT 'Floor 1',
                    total_beds INTEGER NOT NULL CHECK (total_beds > 0),
                    monthly_rent REAL NOT NULL DEFAULT 6500.0,
                    room_type TEXT NOT NULL DEFAULT 'Shared'
                );

                CREATE TABLE IF NOT EXISTS students (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    full_name TEXT NOT NULL,
                    username TEXT NOT NULL DEFAULT '',
                    password_hash TEXT NOT NULL DEFAULT '',
                    phone TEXT NOT NULL DEFAULT '',
                    email TEXT NOT NULL DEFAULT '',
                    course_or_work TEXT NOT NULL DEFAULT '',
                    room_id INTEGER REFERENCES rooms(id) ON DELETE SET NULL,
                    bed_label TEXT NOT NULL DEFAULT '',
                    in_hostel INTEGER NOT NULL DEFAULT 1,
                    hostel_status_note TEXT NOT NULL DEFAULT 'Present in Hostel',
                    fee_amount REAL NOT NULL DEFAULT 6500.0,
                    payment_done INTEGER NOT NULL DEFAULT 0,
                    payment_date TEXT DEFAULT NULL,
                    payment_method TEXT DEFAULT '',
                    due_date TEXT NOT NULL DEFAULT '',
                    excel_synced_at TEXT DEFAULT NULL,
                    login_approved INTEGER NOT NULL DEFAULT 1,
                    created_at TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS owner_reminders (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    student_id INTEGER REFERENCES students(id) ON DELETE CASCADE,
                    student_name TEXT NOT NULL,
                    room_number TEXT NOT NULL,
                    bed_label TEXT NOT NULL,
                    amount_due REAL NOT NULL,
                    due_date TEXT NOT NULL,
                    channel TEXT NOT NULL DEFAULT 'Dashboard + Email Draft',
                    delivery_status TEXT NOT NULL DEFAULT 'Sent (Demo)',
                    message TEXT NOT NULL,
                    created_at TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS login_requests (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    student_id INTEGER REFERENCES students(id) ON DELETE CASCADE,
                    phone TEXT NOT NULL,
                    normalized_phone TEXT NOT NULL,
                    student_name TEXT NOT NULL DEFAULT '',
                    course_or_work TEXT NOT NULL DEFAULT '',
                    password_hash TEXT NOT NULL DEFAULT '',
                    status TEXT NOT NULL DEFAULT 'pending',
                    note TEXT NOT NULL DEFAULT '',
                    requested_at TEXT NOT NULL,
                    decided_at TEXT DEFAULT NULL
                );

                CREATE TABLE IF NOT EXISTS activity_logs (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    actor_role TEXT NOT NULL,
                    actor_name TEXT NOT NULL,
                    student_id INTEGER,
                    student_name TEXT NOT NULL DEFAULT '',
                    action TEXT NOT NULL,
                    details TEXT NOT NULL DEFAULT '',
                    created_at TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS hostels (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    hostel_name TEXT NOT NULL,
                    hostel_code TEXT NOT NULL UNIQUE,
                    owner_name TEXT NOT NULL,
                    owner_email TEXT NOT NULL DEFAULT '',
                    owner_phone TEXT NOT NULL DEFAULT '',
                    owner_username TEXT NOT NULL UNIQUE,
                    owner_password_hash TEXT NOT NULL,
                    is_active INTEGER NOT NULL DEFAULT 1,
                    created_at TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS sessions (
                    token TEXT PRIMARY KEY,
                    role TEXT NOT NULL,
                    student_id INTEGER REFERENCES students(id) ON DELETE CASCADE,
                    username TEXT NOT NULL,
                    created_at TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS transactions (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    student_id INTEGER REFERENCES students(id) ON DELETE CASCADE,
                    student_name TEXT NOT NULL,
                    student_phone TEXT NOT NULL DEFAULT '',
                    student_email TEXT NOT NULL DEFAULT '',
                    room_number TEXT NOT NULL DEFAULT '',
                    bed_label TEXT NOT NULL DEFAULT '',
                    amount REAL NOT NULL,
                    payment_method TEXT NOT NULL DEFAULT 'UPI',
                    reference_id TEXT NOT NULL DEFAULT '',
                    status TEXT NOT NULL DEFAULT 'awaiting_confirmation',
                    submitted_at TEXT NOT NULL,
                    expires_at TEXT NOT NULL,
                    confirmed_at TEXT DEFAULT NULL,
                    next_due_date TEXT DEFAULT NULL,
                    notes TEXT NOT NULL DEFAULT ''
                );

                CREATE TABLE IF NOT EXISTS mail_outbox (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    transaction_id INTEGER REFERENCES transactions(id) ON DELETE CASCADE,
                    recipient_role TEXT NOT NULL,
                    recipient_name TEXT NOT NULL,
                    recipient_email TEXT NOT NULL,
                    subject TEXT NOT NULL,
                    body TEXT NOT NULL,
                    delivery_status TEXT NOT NULL DEFAULT 'Sent (Demo)',
                    sent_at TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS room_history (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    hostel_id INTEGER NOT NULL DEFAULT 1,
                    student_id INTEGER REFERENCES students(id) ON DELETE CASCADE,
                    student_name TEXT NOT NULL,
                    from_room TEXT NOT NULL DEFAULT '',
                    from_bed TEXT NOT NULL DEFAULT '',
                    to_room TEXT NOT NULL DEFAULT '',
                    to_bed TEXT NOT NULL DEFAULT '',
                    reason TEXT NOT NULL DEFAULT 'Assigned',
                    changed_by TEXT NOT NULL DEFAULT 'Owner',
                    changed_at TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS import_batches (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    hostel_id INTEGER NOT NULL DEFAULT 1,
                    file_name TEXT NOT NULL,
                    total_rows INTEGER NOT NULL DEFAULT 0,
                    imported_count INTEGER NOT NULL DEFAULT 0,
                    failed_count INTEGER NOT NULL DEFAULT 0,
                    skipped_count INTEGER NOT NULL DEFAULT 0,
                    created_at TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS expenses (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    hostel_id INTEGER NOT NULL DEFAULT 1,
                    category TEXT NOT NULL,
                    amount REAL NOT NULL,
                    description TEXT NOT NULL DEFAULT '',
                    expense_date TEXT NOT NULL,
                    created_at TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS leave_requests (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    student_id INTEGER REFERENCES students(id) ON DELETE CASCADE,
                    student_name TEXT NOT NULL,
                    room_number TEXT NOT NULL DEFAULT '',
                    reason TEXT NOT NULL,
                    from_date TEXT NOT NULL,
                    expected_return_date TEXT NOT NULL,
                    status TEXT NOT NULL DEFAULT 'pending',
                    parent_notified INTEGER NOT NULL DEFAULT 0,
                    created_at TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS complaints (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    student_id INTEGER REFERENCES students(id) ON DELETE CASCADE,
                    student_name TEXT NOT NULL,
                    room_number TEXT NOT NULL DEFAULT '',
                    category TEXT NOT NULL,
                    description TEXT NOT NULL,
                    status TEXT NOT NULL DEFAULT 'pending',
                    assigned_staff TEXT NOT NULL DEFAULT '',
                    resolution_note TEXT NOT NULL DEFAULT '',
                    created_at TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS visitors (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    visitor_name TEXT NOT NULL,
                    visitor_phone TEXT NOT NULL,
                    student_id INTEGER REFERENCES students(id) ON DELETE CASCADE,
                    student_name TEXT NOT NULL,
                    purpose TEXT NOT NULL DEFAULT '',
                    entry_time TEXT NOT NULL,
                    exit_time TEXT DEFAULT NULL,
                    status TEXT NOT NULL DEFAULT 'approved',
                    created_at TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS mess_menus (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    day_of_week TEXT NOT NULL UNIQUE,
                    breakfast TEXT NOT NULL,
                    lunch TEXT NOT NULL,
                    dinner TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS subscriptions (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    hostel_id INTEGER NOT NULL DEFAULT 1,
                    plan TEXT NOT NULL DEFAULT 'Free',
                    billing_cycle TEXT NOT NULL DEFAULT 'monthly',
                    amount REAL NOT NULL DEFAULT 0.0,
                    status TEXT NOT NULL DEFAULT 'active',
                    expires_at TEXT NOT NULL,
                    created_at TEXT NOT NULL
                );
                """
            )
            # Safe schema migrations if an older hostel.db already existed
            owner_cols = {r["name"] for r in conn.execute("PRAGMA table_info(owner_settings)").fetchall()}
            if "owner_username" not in owner_cols:
                conn.execute("ALTER TABLE owner_settings ADD COLUMN owner_username TEXT NOT NULL DEFAULT 'owner'")
            if "owner_password_hash" not in owner_cols:
                conn.execute("ALTER TABLE owner_settings ADD COLUMN owner_password_hash TEXT NOT NULL DEFAULT ''")
            for col_name, col_def in [
                ("hostel_code", "TEXT NOT NULL DEFAULT 'HOSTEL01'"),
                ("admin_username", "TEXT NOT NULL DEFAULT 'admin'"),
                ("admin_password_hash", "TEXT NOT NULL DEFAULT ''"),
                ("app_active", "INTEGER NOT NULL DEFAULT 1"),
                ("upi_id", "TEXT NOT NULL DEFAULT 'greenviewhostel@upi'"),
                ("upi_payee_name", "TEXT NOT NULL DEFAULT 'GreenView Student Hostel'"),
                ("bank_name", "TEXT NOT NULL DEFAULT 'State Bank of India'"),
                ("bank_account_name", "TEXT NOT NULL DEFAULT 'Rajesh Sharma - GreenView Hostel'"),
                ("bank_account_number", "TEXT NOT NULL DEFAULT '304591827364'"),
                ("bank_ifsc", "TEXT NOT NULL DEFAULT 'SBIN0001234'"),
                ("bank_branch", "TEXT NOT NULL DEFAULT 'MG Road Branch'"),
            ]:
                if col_name not in owner_cols:
                    conn.execute(f"ALTER TABLE owner_settings ADD COLUMN {col_name} {col_def}")

            student_cols = {r["name"] for r in conn.execute("PRAGMA table_info(students)").fetchall()}
            for col_name, col_def in [
                ("username", "TEXT NOT NULL DEFAULT ''"),
                ("password_hash", "TEXT NOT NULL DEFAULT ''"),
                ("login_approved", "INTEGER NOT NULL DEFAULT 1"),
                ("hostel_id", "INTEGER NOT NULL DEFAULT 1"),
                ("student_code", "TEXT NOT NULL DEFAULT ''"),
                ("photo_url", "TEXT NOT NULL DEFAULT ''"),
                ("parent_name", "TEXT NOT NULL DEFAULT ''"),
                ("parent_phone", "TEXT NOT NULL DEFAULT ''"),
                ("emergency_contact", "TEXT NOT NULL DEFAULT ''"),
                ("college_name", "TEXT NOT NULL DEFAULT ''"),
                ("academic_year", "TEXT NOT NULL DEFAULT ''"),
                ("permanent_address", "TEXT NOT NULL DEFAULT ''"),
                ("joining_date", "TEXT NOT NULL DEFAULT ''"),
                ("security_deposit", "REAL NOT NULL DEFAULT 0.0"),
                ("previous_balance", "REAL NOT NULL DEFAULT 0.0"),
                ("is_active", "INTEGER NOT NULL DEFAULT 1"),
            ]:
                if col_name not in student_cols:
                    conn.execute(f"ALTER TABLE students ADD COLUMN {col_name} {col_def}")

            room_cols = {r["name"] for r in conn.execute("PRAGMA table_info(rooms)").fetchall()}
            if "hostel_id" not in room_cols:
                conn.execute("ALTER TABLE rooms ADD COLUMN hostel_id INTEGER NOT NULL DEFAULT 1")

            # Backfill unique student_code for any student missing one
            for s_row in conn.execute("SELECT id, joining_date, created_at FROM students WHERE student_code = ''").fetchall():
                code = f"STU-{s_row['id']:04d}"
                j_date = s_row["joining_date"] or str(s_row["created_at"])[:10]
                conn.execute("UPDATE students SET student_code = ?, joining_date = ? WHERE id = ?", (code, j_date, s_row["id"]))

            req_cols = {r["name"] for r in conn.execute("PRAGMA table_info(login_requests)").fetchall()}
            if "course_or_work" not in req_cols:
                conn.execute("ALTER TABLE login_requests ADD COLUMN course_or_work TEXT NOT NULL DEFAULT ''")
            if "password_hash" not in req_cols:
                conn.execute("ALTER TABLE login_requests ADD COLUMN password_hash TEXT NOT NULL DEFAULT ''")

    @staticmethod
    def _log_activity(
        conn: sqlite3.Connection,
        actor_role: str,
        actor_name: str,
        action: str,
        details: str = "",
        student_id: int | None = None,
        student_name: str = "",
    ) -> None:
        conn.execute(
            """
            INSERT INTO activity_logs (
                actor_role, actor_name, student_id, student_name, action, details, created_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?)
            """,
            (actor_role, actor_name, student_id, student_name, action, details, _now_iso()),
        )

    def _seed_if_empty(self) -> None:
        with self._connect() as conn:
            conn.execute(
                """
                INSERT OR IGNORE INTO owner_settings (
                    id, hostel_name, hostel_code, owner_name, owner_email, owner_phone, owner_username, owner_password_hash
                ) VALUES (1, 'hostel defalut name', 'HOSTEL01', 'Rajesh Sharma', 'owner@greenviewhostel.demo', '+91-9876543210', 'owner', ?)
                """,
                (_hash_password("owner123"),),
            )
            owner_row = conn.execute(
                "SELECT owner_username, owner_password_hash, admin_username, admin_password_hash FROM owner_settings WHERE id = 1"
            ).fetchone()
            if owner_row and not owner_row["owner_password_hash"]:
                conn.execute(
                    "UPDATE owner_settings SET owner_username = ?, owner_password_hash = ? WHERE id = 1",
                    (owner_row["owner_username"] or "owner", _hash_password("owner123")),
                )
            if owner_row and not owner_row["admin_password_hash"]:
                conn.execute(
                    "UPDATE owner_settings SET admin_username = ?, admin_password_hash = ? WHERE id = 1",
                    (owner_row["admin_username"] or "admin", _hash_password("admin123")),
                )

            if conn.execute("SELECT COUNT(*) FROM mess_menus").fetchone()[0] == 0:
                conn.executemany(
                    "INSERT INTO mess_menus (day_of_week, breakfast, lunch, dinner) VALUES (?, ?, ?, ?)",
                    [
                        ("Monday", "Idli, Sambar & Chutney", "Rice, Dal, Sabzi & Curd", "Chapati, Paneer Curry & Rice"),
                        ("Tuesday", "Poha & Tea", "Rajma Chawal & Salad", "Roti, Mixed Veg & Dal"),
                        ("Wednesday", "Aloo Paratha & Curd", "Veg Pulao & Raita", "Chapati, Chole & Rice"),
                        ("Thursday", "Upma & Banana", "Sambar Rice & Papad", "Roti, Aloo Gobi & Dal"),
                        ("Friday", "Masala Dosa", "Kadhi Chawal & Salad", "Fried Rice & Manchurian"),
                        ("Saturday", "Poori Bhaji", "Khichdi & Curd", "Chapati, Dal Makhani & Rice"),
                        ("Sunday", "Chole Bhature", "Special Veg Biryani & Raita", "Roti, Matar Paneer & Sweet"),
                    ],
                )

            if conn.execute("SELECT COUNT(*) FROM subscriptions").fetchone()[0] == 0:
                conn.execute(
                    "INSERT INTO subscriptions (hostel_id, plan, billing_cycle, amount, status, expires_at, created_at) VALUES (1, 'Free', 'monthly', 0.0, 'active', ?, ?)",
                    (_add_one_month(_today_iso()), _now_iso()),
                )

            # Seed primary hostel into hostels table if empty
            if conn.execute("SELECT COUNT(*) FROM hostels").fetchone()[0] == 0:
                s_row = conn.execute("SELECT * FROM owner_settings WHERE id = 1").fetchone()
                if s_row:
                    conn.execute(
                        """
                        INSERT INTO hostels (
                            hostel_name, hostel_code, owner_name, owner_email, owner_phone,
                            owner_username, owner_password_hash, is_active, created_at
                        ) VALUES (?, ?, ?, ?, ?, ?, ?, 1, ?)
                        """,
                        (
                            s_row["hostel_name"],
                            s_row["hostel_code"],
                            s_row["owner_name"],
                            s_row["owner_email"],
                            s_row["owner_phone"],
                            s_row["owner_username"],
                            s_row["owner_password_hash"],
                            _now_iso(),
                        ),
                    )

            room_count = conn.execute("SELECT COUNT(*) FROM rooms").fetchone()[0]
            if room_count == 0:
                rooms = [
                    ("101", "Floor 1", 6, 5000.0, "6-Bed Dorm"),
                    ("102", "Floor 1", 3, 6000.0, "Triple Sharing"),
                    ("103", "Floor 1", 4, 5200.0, "Four Sharing"),
                    ("201", "Floor 2", 2, 7500.0, "Twin Sharing"),
                    ("202", "Floor 2", 3, 6200.0, "Triple Sharing"),
                    ("203", "Floor 2", 4, 5200.0, "Four Sharing"),
                ]
                conn.executemany(
                    "INSERT INTO rooms (room_number, floor, total_beds, monthly_rent, room_type) VALUES (?, ?, ?, ?, ?)",
                    rooms,
                )
                room_map = {
                    row["room_number"]: row["id"]
                    for row in conn.execute("SELECT id, room_number FROM rooms").fetchall()
                }

                now = _now_iso()
                today = _today_iso()
                seed_students = [
                    ("Aarav Patel", "+91-9811100001", "aarav@student.edu", "B.Tech CS", room_map["101"], "Bed 1", 1, "Present in Hostel", 5000.0, 1, today, "UPI", "2026-11-05", now, 1),
                    ("Rohan Verma", "+91-9811100002", "rohan@student.edu", "B.Tech IT", room_map["101"], "Bed 2", 0, "Weekend Home Visit", 5000.0, 0, None, "", "2026-11-05", None, 0),
                    ("Karthik Nair", "+91-9811100003", "karthik@student.edu", "MBA Finance", room_map["102"], "Bed 1", 1, "Present in Hostel", 6000.0, 1, today, "Bank Transfer", "2026-11-05", now, 1),
                    ("Siddharth Rao", "+91-9811100004", "siddharth@student.edu", "B.Sc Data Sci", room_map["102"], "Bed 2", 1, "Present in Hostel", 6000.0, 0, None, "", "2026-11-05", None, 1),
                    ("Meera Iyer", "+91-9811100005", "meera@student.edu", "M.Tech AI", room_map["103"], "Bed 1", 1, "Present in Hostel", 5200.0, 1, today, "UPI", "2026-11-05", now, 1),
                    ("Ananya Gupta", "+91-9811100006", "ananya@student.edu", "BBA", room_map["103"], "Bed 2", 0, "Out for Internship", 5200.0, 1, today, "Card", "2026-11-05", now, 1),
                    ("Vikram Singh", "+91-9811100007", "vikram@student.edu", "B.Arch", room_map["103"], "Bed 3", 1, "Present in Hostel", 5200.0, 0, None, "", "2026-11-05", None, 1),
                    ("Devansh Joshi", "+91-9811100008", "devansh@student.edu", "MCA", room_map["201"], "Bed 1", 1, "Present in Hostel", 7500.0, 1, today, "UPI", "2026-11-05", now, 1),
                    ("Neha Kulkarni", "+91-9811100009", "neha@student.edu", "M.Sc Physics", room_map["202"], "Bed 1", 0, "On Academic Leave", 6200.0, 0, None, "", "2026-11-05", None, 1),
                    ("Pranav Menon", "+91-9811100010", "pranav@student.edu", "B.Tech Mech", room_map["202"], "Bed 2", 1, "Present in Hostel", 6200.0, 1, today, "Cash", "2026-11-05", now, 1),
                    ("Ishaan Sharma", "+91-9811100011", "ishaan@student.edu", "B.Com", room_map["203"], "Bed 1", 1, "Present in Hostel", 5200.0, 1, today, "UPI", "2026-11-05", now, 1),
                    ("Tanvi Deshmukh", "+91-9811100012", "tanvi@student.edu", "B.Des", room_map["203"], "Bed 2", 0, "Checked Out Temporarily", 5200.0, 0, None, "", "2026-11-05", None, 1),
                ]
                conn.executemany(
                    """
                    INSERT INTO students (
                        full_name, phone, email, course_or_work, room_id, bed_label,
                        in_hostel, hostel_status_note, fee_amount, payment_done,
                        payment_date, payment_method, due_date, excel_synced_at, login_approved, created_at
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    [(*row, now) for row in seed_students],
                )

                rohan = conn.execute("SELECT id, full_name, phone FROM students WHERE full_name = 'Rohan Verma'").fetchone()
                if rohan:
                    conn.execute(
                        """
                        INSERT INTO login_requests (
                            student_id, phone, normalized_phone, student_name, status, note, requested_at
                        ) VALUES (?, ?, ?, ?, 'pending', 'Waiting for Owner to accept mobile login', ?)
                        """,
                        (rohan["id"], rohan["phone"], _normalize_phone(rohan["phone"]), rohan["full_name"], now),
                    )

                unpaid_rows = conn.execute(
                    """
                    SELECT s.id, s.full_name, COALESCE(r.room_number, 'Unassigned') AS room_number,
                           s.bed_label, s.fee_amount, s.due_date, s.in_hostel
                    FROM students s
                    LEFT JOIN rooms r ON r.id = s.room_id
                    WHERE s.payment_done = 0
                    """
                ).fetchall()
                for u in unpaid_rows:
                    presence = "In Hostel" if u["in_hostel"] else "Not in Hostel"
                    msg = (
                        f"Payment Reminder for Owner: Student {u['full_name']} "
                        f"(Room {u['room_number']}, {u['bed_label']} | Status: {presence}) "
                        f"has an unpaid hostel fee of INR {u['fee_amount']:.2f} (Due: {u['due_date']})."
                    )
                    conn.execute(
                        """
                        INSERT INTO owner_reminders (
                            student_id, student_name, room_number, bed_label,
                            amount_due, due_date, channel, delivery_status, message, created_at
                        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                        """,
                        (
                            u["id"],
                            u["full_name"],
                            u["room_number"],
                            u["bed_label"],
                            u["fee_amount"],
                            u["due_date"],
                            "Dashboard + Email Draft",
                            "Sent (Demo)",
                            msg,
                            now,
                        ),
                    )

            # Ensure every student has a unique username and password hash (supports migrating existing DBs)
            default_student_hash = _hash_password("student123")
            students_missing_auth = conn.execute(
                "SELECT id, full_name, username, password_hash FROM students WHERE username = '' OR password_hash = ''"
            ).fetchall()
            if students_missing_auth:
                used_usernames = {
                    r["username"].lower()
                    for r in conn.execute("SELECT username FROM students WHERE username != ''").fetchall()
                }
                for s in students_missing_auth:
                    uname = s["username"].strip()
                    if not uname:
                        base = _slug_username(s["full_name"])
                        candidate = base
                        idx = 2
                        while candidate.lower() in used_usernames:
                            candidate = f"{base}{idx}"
                            idx += 1
                        uname = candidate
                        used_usernames.add(uname.lower())
                    pwd_hash = s["password_hash"] or default_student_hash
                    conn.execute(
                        "UPDATE students SET username = ?, password_hash = ? WHERE id = ?",
                        (uname, pwd_hash, s["id"]),
                    )

    def register_owner(
        self,
        hostel_name: str,
        owner_name: str,
        owner_email: str,
        owner_phone: str,
        owner_username: str,
        password: str,
        hostel_code: str = "",
    ) -> dict[str, Any]:
        """Register / update the Hostel Owner account and sign them in immediately."""
        h_name = (hostel_name or "").strip()
        o_name = (owner_name or "").strip()
        o_email = (owner_email or "").strip()
        o_phone = (owner_phone or "").strip()
        o_user = (owner_username or "").strip() or "owner"
        pwd = (password or "").strip()
        h_code = re.sub(r"[^A-Z0-9_-]", "", (hostel_code or "").strip().upper()) or f"HST{secrets.randbelow(9000) + 1000}"
        if not h_name or not o_name or not o_phone or not pwd:
            raise ValueError("Hostel name, owner name, mobile number, and password are required.")

        pwd_hash = _hash_password(pwd)
        now = _now_iso()
        with self._connect() as conn:
            if conn.execute("SELECT id FROM hostels WHERE UPPER(hostel_code) = ?", (h_code,)).fetchone():
                raise ValueError(f"Hostel code '{h_code}' is already in use. Please choose another.")
            if conn.execute("SELECT id FROM hostels WHERE LOWER(owner_username) = LOWER(?)", (o_user,)).fetchone():
                raise ValueError(f"Owner username '{o_user}' is already taken.")

            conn.execute(
                """
                INSERT INTO hostels (
                    hostel_name, hostel_code, owner_name, owner_email, owner_phone,
                    owner_username, owner_password_hash, is_active, created_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, 1, ?)
                """,
                (h_name, h_code, o_name, o_email, o_phone, o_user, pwd_hash, now),
            )
            conn.execute(
                """
                UPDATE owner_settings
                SET hostel_name = ?, hostel_code = ?, owner_name = ?, owner_email = ?, owner_phone = ?,
                    owner_username = ?, owner_password_hash = ?
                WHERE id = 1
                """,
                (h_name, h_code, o_name, o_email, o_phone, o_user, pwd_hash),
            )
            token = secrets.token_urlsafe(32)
            conn.execute(
                "INSERT INTO sessions (token, role, student_id, username, created_at) VALUES (?, 'owner', NULL, ?, ?)",
                (token, o_user, now),
            )
            self._log_activity(conn, "owner", o_name, "New Hostel Joined", f"Registered hostel '{h_name}' (Code: {h_code}) as {o_user}")
        return {
            "status": "authenticated",
            "token": token,
            "role": "owner",
            "username": o_user,
            "display_name": o_name,
            "hostel_code": h_code,
            "student_id": None,
        }

    def register_student(
        self,
        full_name: str,
        phone: str,
        password: str = "student123",
        course_or_work: str = "",
        hostel_code: str = "",
    ) -> dict[str, Any]:
        """Student Sign-Up with mobile number + Hostel Code; queued for Owner acceptance."""
        name = (full_name or "").strip()
        phone_str = (phone or "").strip()
        norm_phone = _normalize_phone(phone_str)
        code_in = (hostel_code or "").strip().upper()
        if not name:
            raise ValueError("Full name is required to sign up.")
        if len(norm_phone) < 6:
            raise ValueError("A valid mobile number (at least 6 digits) is required.")
        pwd = (password or "").strip() or "student123"
        pwd_hash = _hash_password(pwd)
        now = _now_iso()

        with self._connect() as conn:
            owner_row = conn.execute("SELECT hostel_code FROM owner_settings WHERE id = 1").fetchone()
            expected_code = (owner_row["hostel_code"] if owner_row else "HOSTEL01").strip().upper()
            if not code_in or code_in != expected_code:
                raise ValueError("Invalid Hostel Code. Please enter the code provided by your Hostel Owner.")
            existing = next(
                (s for s in conn.execute("SELECT * FROM students").fetchall() if _normalize_phone(s["phone"]) == norm_phone),
                None,
            )
            if existing:
                if existing["login_approved"]:
                    raise ValueError(f"Mobile number {phone_str} is already registered and accepted. Please use Login.")
                conn.execute(
                    "UPDATE students SET password_hash = ? WHERE id = ?",
                    (pwd_hash, existing["id"]),
                )
                pending = conn.execute(
                    "SELECT id FROM login_requests WHERE student_id = ? AND status = 'pending'",
                    (existing["id"],),
                ).fetchone()
                if not pending:
                    conn.execute(
                        """
                        INSERT INTO login_requests (
                            student_id, phone, normalized_phone, student_name, course_or_work, password_hash, status, note, requested_at
                        ) VALUES (?, ?, ?, ?, ?, ?, 'pending', 'Student Sign-In / Approval Request', ?)
                        """,
                        (existing["id"], phone_str, norm_phone, existing["full_name"], course_or_work, pwd_hash, now),
                    )
                self._log_activity(
                    conn, "student", existing["full_name"], "Sign-Up / Approval Requested",
                    f"Mobile {phone_str} requested login acceptance", student_id=existing["id"], student_name=existing["full_name"],
                )
                return {
                    "status": "pending_approval",
                    "message": f"Hi {existing['full_name']}, your request has been sent to the Hostel Owner. Only the Owner can accept your login.",
                }

            pending_new = conn.execute(
                "SELECT id FROM login_requests WHERE normalized_phone = ? AND status = 'pending'",
                (norm_phone,),
            ).fetchone()
            if pending_new:
                conn.execute(
                    """
                    UPDATE login_requests
                    SET student_name = ?, phone = ?, course_or_work = ?, password_hash = ?, requested_at = ?
                    WHERE id = ?
                    """,
                    (name, phone_str, course_or_work.strip(), pwd_hash, now, pending_new["id"]),
                )
            else:
                conn.execute(
                    """
                    INSERT INTO login_requests (
                        student_id, phone, normalized_phone, student_name, course_or_work, password_hash, status, note, requested_at
                    ) VALUES (NULL, ?, ?, ?, ?, ?, 'pending', 'New Student Sign-Up — awaiting Owner acceptance & room assignment', ?)
                    """,
                    (phone_str, norm_phone, name, course_or_work.strip(), pwd_hash, now),
                )
            self._log_activity(
                conn, "student", name, "New Student Sign-Up",
                f"Mobile {phone_str} signed up and is waiting for Owner acceptance", student_name=name,
            )
            return {
                "status": "pending_approval",
                "message": f"Sign-up submitted for {name} ({phone_str}). Waiting for the Hostel Owner to accept and assign your room.",
            }

    def authenticate(
        self,
        role: str,
        identifier: str,
        password: str = "",
        full_name: str = "",
        hostel_code: str = "",
    ) -> dict[str, Any]:
        """Authenticate 'admin', 'owner', or 'student' (Hostel Code + mobile number + owner approval)."""
        role = (role or "").strip().lower()
        ident = (identifier or "").strip()
        if role not in ("admin", "owner", "student"):
            raise ValueError("Role must be 'admin', 'owner', or 'student'.")
        if not ident:
            raise ValueError("Mobile number or username is required.")

        with self._connect() as conn:
            if role == "admin":
                if not password:
                    raise ValueError("Admin password is required.")
                row = conn.execute("SELECT * FROM owner_settings WHERE id = 1").fetchone()
                if (
                    not row
                    or ident.lower() != (row["admin_username"] or "admin").lower()
                    or not _verify_password(password, row["admin_password_hash"])
                ):
                    raise ValueError("Invalid admin username or password.")
                token = secrets.token_urlsafe(32)
                conn.execute(
                    "INSERT INTO sessions (token, role, student_id, username, created_at) VALUES (?, 'admin', NULL, ?, ?)",
                    (token, row["admin_username"], _now_iso()),
                )
                self._log_activity(conn, "admin", "Super Admin", "Admin Login", f"Signed in as {row['admin_username']}")
                return {
                    "status": "authenticated",
                    "token": token,
                    "role": "admin",
                    "username": row["admin_username"],
                    "display_name": "Application Admin",
                    "student_id": None,
                }

            if role == "owner":
                if not password:
                    raise ValueError("Owner password is required.")
                row = conn.execute("SELECT * FROM owner_settings WHERE id = 1").fetchone()
                norm_ident = _normalize_phone(ident)
                matches_user = (
                    ident.lower() in (
                        (row["owner_username"] or "owner").lower(),
                        (row["owner_email"] or "").lower(),
                    )
                    or (norm_ident and norm_ident == _normalize_phone(row["owner_phone"] or ""))
                )
                if not row or not matches_user or not _verify_password(password, row["owner_password_hash"]):
                    raise ValueError("Invalid owner credentials.")
                token = secrets.token_urlsafe(32)
                conn.execute(
                    "INSERT INTO sessions (token, role, student_id, username, created_at) VALUES (?, 'owner', NULL, ?, ?)",
                    (token, row["owner_username"], _now_iso()),
                )
                self._log_activity(conn, "owner", row["owner_name"], "Owner Login", f"Signed in as {row['owner_username']}")
                return {
                    "status": "authenticated",
                    "token": token,
                    "role": "owner",
                    "username": row["owner_username"],
                    "display_name": row["owner_name"],
                    "student_id": None,
                }

            # Student MUST log in with Hostel Code + mobile number, and login must be accepted by Owner only
            owner_row = conn.execute("SELECT hostel_code FROM owner_settings WHERE id = 1").fetchone()
            expected_code = (owner_row["hostel_code"] if owner_row else "HOSTEL01").strip().upper()
            if (hostel_code or "").strip().upper() != expected_code:
                raise ValueError("Invalid Hostel Code. Please enter the code provided by your Hostel Owner.")

            norm_phone = _normalize_phone(ident)
            if len(norm_phone) < 6:
                raise ValueError("Please enter a valid mobile number (at least 6 digits).")

            students = conn.execute("SELECT * FROM students").fetchall()
            student = next((s for s in students if _normalize_phone(s["phone"]) == norm_phone), None)
            now = _now_iso()

            if not student:
                existing_req = conn.execute(
                    "SELECT id FROM login_requests WHERE normalized_phone = ? AND status = 'pending'",
                    (norm_phone,),
                ).fetchone()
                req_name = full_name.strip() or f"Mobile User ({ident})"
                pwd_hash = _hash_password(password) if password else _hash_password("student123")
                if existing_req:
                    conn.execute(
                        "UPDATE login_requests SET student_name = ?, phone = ?, password_hash = ?, requested_at = ? WHERE id = ?",
                        (req_name, ident, pwd_hash, now, existing_req["id"]),
                    )
                else:
                    conn.execute(
                        """
                        INSERT INTO login_requests (
                            student_id, phone, normalized_phone, student_name, password_hash, status, note, requested_at
                        ) VALUES (NULL, ?, ?, ?, ?, 'pending', 'New mobile login request — awaiting Owner acceptance & room assignment', ?)
                        """,
                        (ident, norm_phone, req_name, pwd_hash, now),
                    )
                self._log_activity(
                    conn, "student", req_name, "Login Request (Unregistered)",
                    f"Mobile {ident} requested login access", student_name=req_name,
                )
                return {
                    "status": "pending_approval",
                    "message": "Your mobile number login request has been sent to the Hostel Owner. Only the Owner can accept your login.",
                }

            if password and student["password_hash"] and not _verify_password(password, student["password_hash"]):
                raise ValueError("Incorrect password for this mobile number.")

            if not student["login_approved"]:
                existing_req = conn.execute(
                    "SELECT id FROM login_requests WHERE student_id = ? AND status = 'pending'",
                    (student["id"],),
                ).fetchone()
                if existing_req:
                    conn.execute("UPDATE login_requests SET requested_at = ? WHERE id = ?", (now, existing_req["id"]))
                else:
                    conn.execute(
                        """
                        INSERT INTO login_requests (
                            student_id, phone, normalized_phone, student_name, status, note, requested_at
                        ) VALUES (?, ?, ?, ?, 'pending', 'Existing student mobile login — waiting for Owner acceptance', ?)
                        """,
                        (student["id"], student["phone"], norm_phone, student["full_name"], now),
                    )
                self._log_activity(
                    conn, "student", student["full_name"], "Login Blocked (Pending Owner)",
                    f"Mobile {student['phone']} attempted login before Owner approval",
                    student_id=student["id"], student_name=student["full_name"],
                )
                return {
                    "status": "pending_approval",
                    "message": f"Hi {student['full_name']}, your mobile login request was sent to the Owner. Only the Hostel Owner can accept your login.",
                }

            token = secrets.token_urlsafe(32)
            conn.execute(
                "INSERT INTO sessions (token, role, student_id, username, created_at) VALUES (?, 'student', ?, ?, ?)",
                (token, student["id"], student["phone"] or student["username"], _now_iso()),
            )
            self._log_activity(
                conn, "student", student["full_name"], "Student Sign In",
                f"Signed in using mobile {student['phone']}", student_id=student["id"], student_name=student["full_name"],
            )
            return {
                "status": "authenticated",
                "token": token,
                "role": "student",
                "username": student["phone"] or student["username"],
                "display_name": student["full_name"],
                "student_id": student["id"],
            }

    def approve_login_request(
        self,
        request_id: int,
        room_id: int | None = None,
        bed_label: str = "",
        fee_amount: float | None = None,
    ) -> dict[str, Any]:
        """Owner accepts a student's mobile-number login request."""
        now = _now_iso()
        with self._connect() as conn:
            req = conn.execute("SELECT * FROM login_requests WHERE id = ?", (request_id,)).fetchone()
            if not req:
                raise ValueError("Login request not found.")

            student_id = req["student_id"]
            if student_id is None:
                students = conn.execute("SELECT id, phone FROM students").fetchall()
                match = next((s for s in students if _normalize_phone(s["phone"]) == req["normalized_phone"]), None)
                if match:
                    student_id = match["id"]

            if student_id is not None:
                conn.execute("UPDATE students SET login_approved = 1 WHERE id = ?", (student_id,))
                conn.execute(
                    "UPDATE login_requests SET status = 'approved', student_id = ?, decided_at = ? WHERE id = ?",
                    (student_id, now, request_id),
                )
                self._log_activity(
                    conn, "owner", "Owner", "Login Accepted",
                    f"Accepted mobile login for {req['student_name']} ({req['phone']})",
                    student_id=student_id, student_name=req["student_name"],
                )
                msg = f"Accepted mobile login for {req['student_name']} ({req['phone']})."
            else:
                if room_id is None:
                    raise ValueError("Please select a Room and Bed to accept this new student.")
                room = conn.execute("SELECT room_number, monthly_rent FROM rooms WHERE id = ?", (room_id,)).fetchone()
                if not room:
                    raise ValueError("Selected room not found.")
                chosen_bed = self._find_available_bed(conn, int(room_id), bed_label)
                uname = self._resolve_unique_username(conn, "", req["student_name"])
                rent = float(fee_amount) if fee_amount is not None else float(room["monthly_rent"])
                pwd_hash = req["password_hash"] or _hash_password("student123")
                course = req["course_or_work"] if "course_or_work" in req.keys() else ""
                cur = conn.execute(
                    """
                    INSERT INTO students (
                        full_name, username, password_hash, phone, email, course_or_work,
                        room_id, bed_label, in_hostel, hostel_status_note, fee_amount,
                        payment_done, payment_date, payment_method, due_date, excel_synced_at,
                        login_approved, created_at
                    ) VALUES (?, ?, ?, ?, '', ?, ?, ?, 1, 'Present in Hostel', ?, 0, NULL, '', ?, NULL, 1, ?)
                    """,
                    (
                        req["student_name"],
                        uname,
                        pwd_hash,
                        req["phone"],
                        course,
                        int(room_id),
                        chosen_bed,
                        rent,
                        _today_iso(),
                        now,
                    ),
                )
                student_id = cur.lastrowid
                conn.execute(
                    "UPDATE login_requests SET status = 'approved', student_id = ?, decided_at = ? WHERE id = ?",
                    (student_id, now, request_id),
                )
                self._log_activity(
                    conn, "owner", "Owner", "New Student Accepted",
                    f"Accepted {req['student_name']} ({req['phone']}) into Room {room['room_number']} {chosen_bed}",
                    student_id=student_id, student_name=req["student_name"],
                )
                msg = f"Accepted {req['student_name']} ({req['phone']}) and assigned Room {room['room_number']} {chosen_bed}."

        self.sync_excel()
        result = self.get_dashboard()
        result["action_message"] = msg
        return result

    def reject_login_request(self, request_id: int) -> dict[str, Any]:
        now = _now_iso()
        with self._connect() as conn:
            req = conn.execute("SELECT * FROM login_requests WHERE id = ?", (request_id,)).fetchone()
            if not req:
                raise ValueError("Login request not found.")
            conn.execute(
                "UPDATE login_requests SET status = 'rejected', decided_at = ? WHERE id = ?",
                (now, request_id),
            )
            if req["student_id"] is not None:
                conn.execute("UPDATE students SET login_approved = 0 WHERE id = ?", (req["student_id"],))
            self._log_activity(
                conn, "owner", "Owner", "Login Rejected",
                f"Rejected mobile login for {req['student_name']} ({req['phone']})",
                student_id=req["student_id"], student_name=req["student_name"],
            )
        result = self.get_dashboard()
        result["action_message"] = f"Rejected mobile login request for {req['student_name']} ({req['phone']})."
        return result

    def set_student_login_approval(self, student_id: int, approved: bool) -> dict[str, Any]:
        now = _now_iso()
        with self._connect() as conn:
            st = conn.execute("SELECT id, full_name, phone FROM students WHERE id = ?", (student_id,)).fetchone()
            if not st:
                raise ValueError("Student not found.")
            conn.execute("UPDATE students SET login_approved = ? WHERE id = ?", (1 if approved else 0, student_id))
            if approved:
                conn.execute(
                    "UPDATE login_requests SET status = 'approved', decided_at = ? WHERE student_id = ? AND status = 'pending'",
                    (now, student_id),
                )
            self._log_activity(
                conn, "owner", "Owner",
                "Login Accepted" if approved else "Login Revoked",
                f"Mobile {st['phone']} {'accepted' if approved else 'revoked'} by Owner",
                student_id=st["id"], student_name=st["full_name"],
            )
        result = self.get_dashboard()
        result["action_message"] = (
            f"Mobile login accepted for {st['full_name']}."
            if approved
            else f"Mobile login revoked for {st['full_name']} (requires owner acceptance)."
        )
        return result

    def get_session(self, token: str | None) -> dict[str, Any] | None:
        if not token:
            return None
        with self._connect() as conn:
            sess = conn.execute("SELECT * FROM sessions WHERE token = ?", (token,)).fetchone()
            if not sess:
                return None
            if sess["role"] == "admin":
                owner = conn.execute("SELECT admin_username FROM owner_settings WHERE id = 1").fetchone()
                return {
                    "token": sess["token"],
                    "role": "admin",
                    "username": owner["admin_username"] if owner else sess["username"],
                    "display_name": "Application Admin",
                    "student_id": None,
                }
            if sess["role"] == "owner":
                owner = conn.execute("SELECT owner_name, owner_username FROM owner_settings WHERE id = 1").fetchone()
                return {
                    "token": sess["token"],
                    "role": "owner",
                    "username": owner["owner_username"] if owner else sess["username"],
                    "display_name": owner["owner_name"] if owner else "Owner",
                    "student_id": None,
                }
            student = conn.execute("SELECT id, full_name, username FROM students WHERE id = ?", (sess["student_id"],)).fetchone()
            if not student:
                conn.execute("DELETE FROM sessions WHERE token = ?", (token,))
                return None
            return {
                "token": sess["token"],
                "role": "student",
                "username": student["username"],
                "display_name": student["full_name"],
                "student_id": student["id"],
            }

    def logout(self, token: str | None) -> None:
        if not token:
            return
        with self._connect() as conn:
            sess = conn.execute("SELECT role, student_id, username FROM sessions WHERE token = ?", (token,)).fetchone()
            if sess:
                if sess["role"] == "student" and sess["student_id"] is not None:
                    st = conn.execute("SELECT full_name FROM students WHERE id = ?", (sess["student_id"],)).fetchone()
                    st_name = st["full_name"] if st else sess["username"]
                    self._log_activity(
                        conn, "student", st_name, "Student Sign Out",
                        f"Signed out from student portal", student_id=sess["student_id"], student_name=st_name,
                    )
                else:
                    self._log_activity(conn, "owner", sess["username"], "Owner Sign Out", "Signed out from owner dashboard")
            conn.execute("DELETE FROM sessions WHERE token = ?", (token,))

    def get_demo_accounts(self) -> dict[str, Any]:
        """Return demo account directory for quick login switching."""
        with self._connect() as conn:
            owner = conn.execute(
                "SELECT hostel_name, hostel_code, owner_name, owner_username, owner_phone FROM owner_settings WHERE id = 1"
            ).fetchone()
            students = [
                dict(r)
                for r in conn.execute(
                    """
                    SELECT s.id, s.full_name, s.username, s.phone, s.login_approved,
                           COALESCE(r.room_number, '-') AS room_number, s.bed_label
                    FROM students s
                    LEFT JOIN rooms r ON r.id = s.room_id
                    ORDER BY room_number, s.bed_label, s.full_name
                    """
                ).fetchall()
            ]
            for st in students:
                st["login_approved"] = bool(st["login_approved"])
        return {
            "hostel_name": owner["hostel_name"] if owner else "hostel defalut name",
            "hostel_code": owner["hostel_code"] if owner else "HOSTEL01",
            "admin": {
                "username": "admin",
                "name": "Application Admin",
            },
            "owner": {
                "username": owner["owner_username"] if owner else "owner",
                "phone": owner["owner_phone"] if owner else "+91-9876543210",
                "name": owner["owner_name"] if owner else "Hostel Owner",
            },
            "students": students,
        }

    @staticmethod
    def _expire_overdue_transactions(conn: sqlite3.Connection) -> None:
        now = _now_iso()
        overdue = conn.execute(
            "SELECT id, student_id, student_name, amount FROM transactions WHERE status = 'awaiting_confirmation' AND expires_at < ?",
            (now,),
        ).fetchall()
        for tx in overdue:
            conn.execute(
                "UPDATE transactions SET status = 'expired', notes = '24-hour owner confirmation window expired' WHERE id = ?",
                (tx["id"],),
            )
            HostelService._log_activity(
                conn,
                "system",
                "System",
                "Payment Verification Expired (24h)",
                f"Transaction #{tx['id']} for {tx['student_name']} (INR {tx['amount']:.2f}) expired after 24 hours without confirmation",
                student_id=tx["student_id"],
                student_name=tx["student_name"],
            )

    @staticmethod
    def _send_or_log_mail(
        conn: sqlite3.Connection,
        settings: dict[str, Any],
        tx_id: int | None,
        recipient_role: str,
        recipient_name: str,
        recipient_email: str,
        subject: str,
        body: str,
    ) -> str:
        delivery_status = "Sent (Demo Outbox)"
        if (
            settings.get("smtp_host")
            and settings.get("smtp_user")
            and settings.get("smtp_password")
            and recipient_email
            and "@" in recipient_email
        ):
            try:
                email_msg = EmailMessage()
                email_msg["Subject"] = subject
                email_msg["From"] = settings["smtp_user"]
                email_msg["To"] = recipient_email
                email_msg.set_content(body)
                with smtplib.SMTP(settings["smtp_host"], int(settings["smtp_port"]), timeout=5) as server:
                    server.starttls()
                    server.login(settings["smtp_user"], settings["smtp_password"])
                    server.send_message(email_msg)
                delivery_status = f"Email Sent ({recipient_email})"
            except Exception as exc:
                delivery_status = f"Logged Locally (SMTP error: {exc})"

        conn.execute(
            """
            INSERT INTO mail_outbox (
                transaction_id, recipient_role, recipient_name, recipient_email,
                subject, body, delivery_status, sent_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (tx_id, recipient_role, recipient_name, recipient_email, subject, body, delivery_status, _now_iso()),
        )
        return delivery_status

    def submit_student_payment(
        self,
        student_id: int,
        payment_method: str = "UPI",
        reference_id: str = "",
        amount: float | None = None,
    ) -> dict[str, Any]:
        """Student submits payment via Owner UPI QR / Bank; Owner gets 24h to confirm money received."""
        now_dt = datetime.now()
        submitted_at = now_dt.strftime("%Y-%m-%d %H:%M:%S")
        expires_at = (now_dt + timedelta(hours=24)).strftime("%Y-%m-%d %H:%M:%S")
        method = (payment_method or "UPI").strip()
        ref = (reference_id or "").strip() or f"TXN{now_dt.strftime('%Y%m%d%H%M%S')}"

        with self._connect() as conn:
            self._expire_overdue_transactions(conn)
            st = conn.execute(
                """
                SELECT s.*, COALESCE(r.room_number, 'Unassigned') AS room_number
                FROM students s
                LEFT JOIN rooms r ON r.id = s.room_id
                WHERE s.id = ?
                """,
                (student_id,),
            ).fetchone()
            if not st:
                raise ValueError("Student not found.")

            pay_amount = float(amount) if amount is not None else float(st["fee_amount"])
            if pay_amount <= 0:
                raise ValueError("Payment amount must be greater than zero.")

            cur = conn.execute(
                """
                INSERT INTO transactions (
                    student_id, student_name, student_phone, student_email, room_number, bed_label,
                    amount, payment_method, reference_id, status, submitted_at, expires_at, notes
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 'awaiting_confirmation', ?, ?, ?)
                """,
                (
                    st["id"],
                    st["full_name"],
                    st["phone"],
                    st["email"],
                    st["room_number"],
                    st["bed_label"],
                    pay_amount,
                    method,
                    ref,
                    submitted_at,
                    expires_at,
                    "Awaiting Owner confirmation (24h window)",
                ),
            )
            tx_id = cur.lastrowid

            notif_msg = (
                f"Payment Submitted by {st['full_name']} (Room {st['room_number']}, {st['bed_label']}): "
                f"INR {pay_amount:.2f} via {method} (Ref: {ref}). "
                f"Please confirm money received within 24 hours (by {expires_at})."
            )
            conn.execute(
                """
                INSERT INTO owner_reminders (
                    student_id, student_name, room_number, bed_label,
                    amount_due, due_date, channel, delivery_status, message, created_at
                ) VALUES (?, ?, ?, ?, ?, ?, 'Payment Verification Alert', 'Action Required (24h)', ?, ?)
                """,
                (
                    st["id"],
                    st["full_name"],
                    st["room_number"],
                    st["bed_label"],
                    pay_amount,
                    st["due_date"],
                    notif_msg,
                    submitted_at,
                ),
            )
            self._log_activity(
                conn,
                "student",
                st["full_name"],
                "Payment Submitted (24h Verification)",
                f"Submitted INR {pay_amount:.2f} via {method} (Ref: {ref}); awaiting Owner confirmation by {expires_at}",
                student_id=st["id"],
                student_name=st["full_name"],
            )

        return self.get_student_portal(student_id)

    def confirm_transaction(self, tx_id: int) -> dict[str, Any]:
        """Owner confirms money received within 24h -> updates Excel & sends mail to Student and Owner."""
        now = _now_iso()
        today = _today_iso()

        with self._connect() as conn:
            self._expire_overdue_transactions(conn)
            tx = conn.execute("SELECT * FROM transactions WHERE id = ?", (tx_id,)).fetchone()
            if not tx:
                raise ValueError("Transaction not found.")
            if tx["status"] == "expired":
                raise ValueError("This transaction's 24-hour confirmation window has expired.")
            if tx["status"] != "awaiting_confirmation":
                raise ValueError(f"Transaction is already {tx['status']}.")

            settings = dict(conn.execute("SELECT * FROM owner_settings WHERE id = 1").fetchone())
            st = conn.execute("SELECT * FROM students WHERE id = ?", (tx["student_id"],)).fetchone()
            if not st:
                raise ValueError("Student associated with this transaction no longer exists.")

            next_due = _add_one_month(st["due_date"] or today)
            conn.execute(
                """
                UPDATE transactions
                SET status = 'confirmed', confirmed_at = ?, next_due_date = ?, notes = 'Confirmed by Owner'
                WHERE id = ?
                """,
                (now, next_due, tx_id),
            )
            conn.execute(
                """
                UPDATE students
                SET payment_done = 1,
                    payment_date = ?,
                    payment_method = ?,
                    due_date = ?,
                    excel_synced_at = ?
                WHERE id = ?
                """,
                (today, tx["payment_method"], next_due, now, st["id"]),
            )

            student_subject = f"Payment Confirmed - {settings['hostel_name']}"
            student_body = (
                f"Dear {tx['student_name']},\n\n"
                f"Your hostel fee payment of INR {tx['amount']:.2f} ({tx['payment_method']}, Ref: {tx['reference_id']}) has been confirmed by the Owner.\n"
                f"Payment Date & Time: {now}\n"
                f"Next Payment Date & Time: {next_due} (09:00 AM)\n\n"
                f"Thank you,\n{settings['hostel_name']}"
            )
            owner_subject = f"Payment Confirmed: {tx['student_name']} (Room {tx['room_number']})"
            owner_body = (
                f"Hello {settings['owner_name']},\n\n"
                f"You have confirmed receipt of INR {tx['amount']:.2f} ({tx['payment_method']}, Ref: {tx['reference_id']}).\n"
                f"Student Name: {tx['student_name']}\n"
                f"Room Number: {tx['room_number']} ({tx['bed_label']})\n"
                f"Confirmed At: {now}\n"
                f"Next Payment Date: {next_due}\n"
            )

            self._send_or_log_mail(
                conn,
                settings,
                tx_id,
                "student",
                tx["student_name"],
                tx["student_email"] or tx["student_phone"],
                student_subject,
                student_body,
            )
            self._send_or_log_mail(
                conn,
                settings,
                tx_id,
                "owner",
                settings["owner_name"],
                settings["owner_email"],
                owner_subject,
                owner_body,
            )
            self._log_activity(
                conn,
                "owner",
                "Owner",
                "Payment Confirmed & Mails Sent",
                f"Confirmed INR {tx['amount']:.2f} for {tx['student_name']} (Room {tx['room_number']}); Excel updated & mails sent (Next due: {next_due})",
                student_id=st["id"],
                student_name=tx["student_name"],
            )

        self.sync_excel()
        result = self.get_dashboard()
        result["action_message"] = (
            f"Confirmed INR {tx['amount']:.2f} for {tx['student_name']} (Room {tx['room_number']}). "
            f"Excel updated and confirmation mails sent to Student & Owner (Next due: {next_due})."
        )
        return result

    def reject_transaction(self, tx_id: int, reason: str = "") -> dict[str, Any]:
        with self._connect() as conn:
            tx = conn.execute("SELECT * FROM transactions WHERE id = ?", (tx_id,)).fetchone()
            if not tx:
                raise ValueError("Transaction not found.")
            if tx["status"] != "awaiting_confirmation":
                raise ValueError(f"Transaction is already {tx['status']}.")
            note = reason.strip() or "Payment not received / rejected by Owner"
            conn.execute(
                "UPDATE transactions SET status = 'rejected', confirmed_at = ?, notes = ? WHERE id = ?",
                (_now_iso(), note, tx_id),
            )
            self._log_activity(
                conn,
                "owner",
                "Owner",
                "Payment Rejected",
                f"Rejected transaction #{tx_id} (INR {tx['amount']:.2f}) for {tx['student_name']}: {note}",
                student_id=tx["student_id"],
                student_name=tx["student_name"],
            )
        result = self.get_dashboard()
        result["action_message"] = f"Rejected transaction #{tx_id} for {tx['student_name']}."
        return result

    def get_student_portal(self, student_id: int) -> dict[str, Any]:
        """Return scoped dashboard data for a logged-in student."""
        with self._connect() as conn:
            self._expire_overdue_transactions(conn)
            settings = dict(
                conn.execute(
                    """
                    SELECT hostel_name, owner_name, owner_email, owner_phone,
                           upi_id, upi_payee_name, bank_name, bank_account_name,
                           bank_account_number, bank_ifsc, bank_branch
                    FROM owner_settings WHERE id = 1
                    """
                ).fetchone()
            )
            st_row = conn.execute(
                """
                SELECT s.*, COALESCE(r.room_number, 'Unassigned') AS room_number,
                       COALESCE(r.floor, '-') AS floor,
                       COALESCE(r.room_type, '-') AS room_type,
                       COALESCE(r.total_beds, 0) AS room_total_beds
                FROM students s
                LEFT JOIN rooms r ON r.id = s.room_id
                WHERE s.id = ?
                """,
                (student_id,),
            ).fetchone()
            if not st_row:
                raise ValueError("Student account not found.")
            me = dict(st_row)
            me.pop("password_hash", None)
            me["in_hostel"] = bool(me["in_hostel"])
            me["payment_done"] = bool(me["payment_done"])
            me["paid_amount"] = float(me["fee_amount"]) if me["payment_done"] else 0.0
            me["next_due_date"] = me["due_date"]

            my_transactions = [
                dict(tx)
                for tx in conn.execute(
                    "SELECT * FROM transactions WHERE student_id = ? ORDER BY id DESC LIMIT 30",
                    (student_id,),
                ).fetchall()
            ]
            my_mails = [
                dict(m)
                for m in conn.execute(
                    """
                    SELECT m.* FROM mail_outbox m
                    JOIN transactions t ON t.id = m.transaction_id
                    WHERE t.student_id = ? AND m.recipient_role = 'student'
                    ORDER BY m.id DESC LIMIT 20
                    """,
                    (student_id,),
                ).fetchall()
            ]

        upi_uri = (
            f"upi://pay?pa={quote(settings['upi_id'])}&pn={quote(settings['upi_payee_name'])}"
            f"&am={me['fee_amount']:.2f}&cu=INR&tn={quote('Hostel Room ' + str(me['room_number']))}"
        )
        pending_tx = next((t for t in my_transactions if t["status"] == "awaiting_confirmation"), None)

        return {
            "role": "student",
            "me": {
                "id": me["id"],
                "full_name": me["full_name"],
                "phone": me["phone"],
                "room_number": me["room_number"],
                "bed_label": me["bed_label"],
                "floor": me["floor"],
                "in_hostel": me["in_hostel"],
                "hostel_status_note": me["hostel_status_note"],
                "fee_amount": float(me["fee_amount"]),
                "paid_amount": me["paid_amount"],
                "next_due_date": me["next_due_date"],
                "payment_done": me["payment_done"],
                "payment_date": me["payment_date"],
                "payment_method": me["payment_method"],
            },
            "owner_contact": {
                "hostel_name": settings["hostel_name"],
                "owner_name": settings["owner_name"],
                "owner_email": settings["owner_email"],
                "owner_phone": settings["owner_phone"],
            },
            "owner_payment_details": {
                "upi_id": settings["upi_id"],
                "upi_payee_name": settings["upi_payee_name"],
                "upi_uri": upi_uri,
                "bank_name": settings["bank_name"],
                "bank_account_name": settings["bank_account_name"],
                "bank_account_number": settings["bank_account_number"],
                "bank_ifsc": settings["bank_ifsc"],
                "bank_branch": settings["bank_branch"],
            },
            "pending_confirmation_tx": pending_tx,
            "my_transactions": my_transactions,
            "my_mails": my_mails,
        }

    def get_admin_dashboard(self) -> dict[str, Any]:
        """Admin-only view: registered hostels (joined today vs existing), owners, students, and app operations."""
        today = _today_iso()
        with self._connect() as conn:
            hostels_raw = [
                dict(h)
                for h in conn.execute("SELECT * FROM hostels ORDER BY id DESC").fetchall()
            ]
            for h in hostels_raw:
                h.pop("owner_password_hash", None)
                h["is_active"] = bool(h["is_active"])
                h["joined_today"] = str(h["created_at"]).startswith(today)

            total_rooms = conn.execute("SELECT COUNT(*) FROM rooms").fetchone()[0]
            total_beds = conn.execute("SELECT COALESCE(SUM(total_beds), 0) FROM rooms").fetchone()[0]
            total_students = conn.execute("SELECT COUNT(*) FROM students").fetchone()[0]
            total_tx = conn.execute("SELECT COUNT(*) FROM transactions").fetchone()[0]
            activity_logs = [
                dict(a) for a in conn.execute("SELECT * FROM activity_logs ORDER BY id DESC LIMIT 100").fetchall()
            ]

        joined_today_count = sum(1 for h in hostels_raw if h["joined_today"])
        return {
            "role": "admin",
            "summary": {
                "total_hostels": len(hostels_raw),
                "joined_today_count": joined_today_count,
                "existing_hostels_count": len(hostels_raw) - joined_today_count,
                "total_rooms": total_rooms,
                "total_beds": total_beds,
                "total_students": total_students,
                "total_transactions": total_tx,
                "total_operations": len(activity_logs),
            },
            "hostels": hostels_raw,
            "activity_logs": activity_logs,
        }

    def admin_toggle_hostel(self, hostel_id: int, is_active: bool) -> dict[str, Any]:
        with self._connect() as conn:
            h = conn.execute("SELECT hostel_name FROM hostels WHERE id = ?", (hostel_id,)).fetchone()
            if not h:
                raise ValueError("Hostel not found.")
            conn.execute("UPDATE hostels SET is_active = ? WHERE id = ?", (1 if is_active else 0, hostel_id))
            self._log_activity(
                conn, "admin", "Application Admin",
                "Hostel Activated" if is_active else "Hostel Suspended",
                f"{h['hostel_name']} set to {'Active' if is_active else 'Suspended'}",
            )
        res = self.get_admin_dashboard()
        res["action_message"] = f"{h['hostel_name']} is now {'Active' if is_active else 'Suspended'}."
        return res

    def admin_delete_hostel(self, hostel_id: int) -> dict[str, Any]:
        with self._connect() as conn:
            h = conn.execute("SELECT hostel_name FROM hostels WHERE id = ?", (hostel_id,)).fetchone()
            if not h:
                raise ValueError("Hostel not found.")
            conn.execute("DELETE FROM hostels WHERE id = ?", (hostel_id,))
            self._log_activity(conn, "admin", "Application Admin", "Hostel Removed", f"Removed hostel {h['hostel_name']}")
        res = self.get_admin_dashboard()
        res["action_message"] = f"Removed hostel {h['hostel_name']}."
        return res

    def get_room_history(self, room_id: int | None = None) -> list[dict[str, Any]]:
        with self._connect() as conn:
            if room_id is not None:
                room = conn.execute("SELECT room_number FROM rooms WHERE id = ?", (room_id,)).fetchone()
                if not room:
                    return []
                rnum = room["room_number"]
                rows = conn.execute(
                    "SELECT * FROM room_history WHERE from_room = ? OR to_room = ? ORDER BY id DESC LIMIT 100",
                    (rnum, rnum),
                ).fetchall()
            else:
                rows = conn.execute("SELECT * FROM room_history ORDER BY id DESC LIMIT 100").fetchall()
            return [dict(r) for r in rows]

    def transfer_student_bed(
        self,
        student_id: int,
        new_room_id: int,
        new_bed_label: str = "",
        reason: str = "Bed Transfer",
    ) -> dict[str, Any]:
        """Transfer an existing student to a new room/bed and record room occupancy history."""
        now = _now_iso()
        with self._connect() as conn:
            st = conn.execute(
                """
                SELECT s.*, COALESCE(r.room_number, 'Unassigned') AS old_room_number
                FROM students s
                LEFT JOIN rooms r ON r.id = s.room_id
                WHERE s.id = ?
                """,
                (student_id,),
            ).fetchone()
            if not st:
                raise ValueError("Student not found.")

            chosen_bed = self._find_available_bed(conn, int(new_room_id), new_bed_label, exclude_student_id=student_id)
            new_room = conn.execute("SELECT room_number FROM rooms WHERE id = ?", (int(new_room_id),)).fetchone()
            conn.execute(
                "UPDATE students SET room_id = ?, bed_label = ? WHERE id = ?",
                (int(new_room_id), chosen_bed, student_id),
            )
            conn.execute(
                """
                INSERT INTO room_history (
                    hostel_id, student_id, student_name, from_room, from_bed, to_room, to_bed, reason, changed_by, changed_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, 'Owner', ?)
                """,
                (
                    st["hostel_id"],
                    student_id,
                    st["full_name"],
                    st["old_room_number"],
                    st["bed_label"],
                    new_room["room_number"],
                    chosen_bed,
                    reason.strip() or "Bed Transfer",
                    now,
                ),
            )
            self._log_activity(
                conn,
                "owner",
                "Owner",
                "Bed Transfer",
                f"Transferred {st['full_name']} from Room {st['old_room_number']} {st['bed_label']} to Room {new_room['room_number']} {chosen_bed}",
                student_id=student_id,
                student_name=st["full_name"],
            )
        self.sync_excel()
        result = self.get_dashboard()
        result["action_message"] = f"Transferred {st['full_name']} to Room {new_room['room_number']} ({chosen_bed})."
        return result

    def preview_bulk_import(self, file_name: str, content_b64: str) -> dict[str, Any]:
        """Parse CSV/XLSX and validate rows against existing students, rooms, and beds."""
        from backend.saas_modules import parse_import_file

        raw_rows = parse_import_file(file_name, content_b64)
        valid_rows: list[dict[str, Any]] = []
        error_rows: list[dict[str, Any]] = []
        duplicate_rows: list[dict[str, Any]] = []

        with self._connect() as conn:
            existing_phones = {
                _normalize_phone(r["phone"]): r["full_name"]
                for r in conn.execute("SELECT phone, full_name FROM students").fetchall()
                if _normalize_phone(r["phone"])
            }
            rooms = {
                str(r["room_number"]).strip(): dict(r)
                for r in conn.execute("SELECT * FROM rooms").fetchall()
            }
            taken_beds: dict[int, set[str]] = {}
            for st in conn.execute("SELECT room_id, bed_label FROM students WHERE room_id IS NOT NULL").fetchall():
                taken_beds.setdefault(st["room_id"], set()).add(st["bed_label"])

        seen_phones_in_batch: set[str] = set()
        for row in raw_rows:
            rnum = row.get("_row_num", 0)
            name = (row.get("full_name") or "").strip()
            phone = (row.get("phone") or "").strip()
            norm = _norm_phone(phone) if "_norm_phone" in globals() else _normalize_phone(phone)
            room_no = (row.get("room_number") or "").strip()
            bed_lbl = (row.get("bed_label") or "").strip()

            if not name:
                error_rows.append({"row_number": rnum, "full_name": name, "phone": phone, "room_number": room_no, "bed_label": bed_lbl, "status": "failed", "reason": "Missing student full_name"})
                continue
            if len(norm) < 6:
                error_rows.append({"row_number": rnum, "full_name": name, "phone": phone, "room_number": room_no, "bed_label": bed_lbl, "status": "failed", "reason": "Invalid or missing phone number"})
                continue
            if norm in existing_phones:
                duplicate_rows.append({"row_number": rnum, "full_name": name, "phone": phone, "room_number": room_no, "bed_label": bed_lbl, "status": "skipped_duplicate", "reason": f"Phone already registered to {existing_phones[norm]}"})
                continue
            if norm in seen_phones_in_batch:
                duplicate_rows.append({"row_number": rnum, "full_name": name, "phone": phone, "room_number": room_no, "bed_label": bed_lbl, "status": "skipped_duplicate", "reason": "Duplicate phone within upload file"})
                continue

            room_obj = rooms.get(room_no)
            if not room_obj:
                error_rows.append({"row_number": rnum, "full_name": name, "phone": phone, "room_number": room_no, "bed_label": bed_lbl, "status": "failed", "reason": f"Room '{room_no}' does not exist"})
                continue

            room_taken = taken_beds.setdefault(room_obj["id"], set())
            if bed_lbl:
                valid_beds = {f"Bed {i}" for i in range(1, room_obj["total_beds"] + 1)}
                if bed_lbl not in valid_beds:
                    error_rows.append({"row_number": rnum, "full_name": name, "phone": phone, "room_number": room_no, "bed_label": bed_lbl, "status": "failed", "reason": f"Invalid bed '{bed_lbl}' for Room {room_no}"})
                    continue
                if bed_lbl in room_taken:
                    error_rows.append({"row_number": rnum, "full_name": name, "phone": phone, "room_number": room_no, "bed_label": bed_lbl, "status": "failed", "reason": f"{bed_lbl} in Room {room_no} is already occupied"})
                    continue
            else:
                bed_lbl = next((f"Bed {i}" for i in range(1, room_obj["total_beds"] + 1) if f"Bed {i}" not in room_taken), "")
                if not bed_lbl:
                    error_rows.append({"row_number": rnum, "full_name": name, "phone": phone, "room_number": room_no, "bed_label": "", "status": "failed", "reason": f"No available beds in Room {room_no}"})
                    continue

            seen_phones_in_batch.add(norm)
            room_taken.add(bed_lbl)
            valid_rows.append({
                "row_number": rnum,
                "full_name": name,
                "phone": phone,
                "email": (row.get("email") or "").strip(),
                "room_id": room_obj["id"],
                "room_number": room_no,
                "bed_label": bed_lbl,
                "course_or_work": (row.get("course_or_work") or "").strip(),
                "college_name": (row.get("college_name") or "").strip(),
                "academic_year": (row.get("academic_year") or "").strip(),
                "parent_name": (row.get("parent_name") or "").strip(),
                "parent_phone": (row.get("parent_phone") or "").strip(),
                "emergency_contact": (row.get("emergency_contact") or "").strip(),
                "permanent_address": (row.get("permanent_address") or "").strip(),
                "fee_amount": float(row.get("fee_amount") or room_obj["monthly_rent"]),
                "security_deposit": float(row.get("security_deposit") or 0),
                "previous_balance": float(row.get("previous_balance") or 0),
                "in_hostel": str(row.get("in_hostel", "yes")).lower() in ("1", "true", "yes", "y"),
                "payment_done": str(row.get("payment_done", "no")).lower() in ("1", "true", "yes", "y", "paid"),
            })

        return {
            "file_name": file_name,
            "total_rows": len(raw_rows),
            "valid_rows": valid_rows,
            "error_rows": error_rows,
            "duplicate_rows": duplicate_rows,
        }

    def confirm_bulk_import(self, valid_rows: list[dict[str, Any]], file_name: str = "bulk_import") -> dict[str, Any]:
        """Atomically import validated student rows in a single DB transaction."""
        now = _now_iso()
        today = _today_iso()
        default_pwd_hash = _hash_password("student123")
        imported = 0

        with self._connect() as conn:
            for item in valid_rows:
                uname = self._resolve_unique_username(conn, "", item["full_name"])
                pay_done = 1 if item.get("payment_done") else 0
                in_h = 1 if item.get("in_hostel", True) else 0
                cur = conn.execute(
                    """
                    INSERT INTO students (
                        full_name, username, password_hash, phone, email, course_or_work,
                        room_id, bed_label, in_hostel, hostel_status_note, fee_amount,
                        payment_done, payment_date, payment_method, due_date, excel_synced_at,
                        login_approved, parent_name, parent_phone, emergency_contact,
                        college_name, academic_year, permanent_address, joining_date,
                        security_deposit, previous_balance, is_active, created_at
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 1, ?, ?, ?, ?, ?, ?, ?, ?, ?, 1, ?)
                    """,
                    (
                        item["full_name"],
                        uname,
                        default_pwd_hash,
                        item["phone"],
                        item.get("email", ""),
                        item.get("course_or_work", ""),
                        int(item["room_id"]),
                        item["bed_label"],
                        in_h,
                        "Present in Hostel" if in_h else "Not in Hostel",
                        float(item.get("fee_amount", 5000)),
                        pay_done,
                        today if pay_done else None,
                        "UPI" if pay_done else "",
                        today,
                        now if pay_done else None,
                        item.get("parent_name", ""),
                        item.get("parent_phone", ""),
                        item.get("emergency_contact", ""),
                        item.get("college_name", ""),
                        item.get("academic_year", ""),
                        item.get("permanent_address", ""),
                        today,
                        float(item.get("security_deposit", 0)),
                        float(item.get("previous_balance", 0)),
                        now,
                    ),
                )
                sid = cur.lastrowid
                conn.execute("UPDATE students SET student_code = ? WHERE id = ?", (f"STU-{sid:04d}", sid))
                imported += 1

            conn.execute(
                "INSERT INTO import_batches (hostel_id, file_name, total_rows, imported_count, failed_count, skipped_count, created_at) VALUES (1, ?, ?, ?, 0, 0, ?)",
                (file_name, len(valid_rows), imported, now),
            )
            self._log_activity(conn, "owner", "Owner", "Bulk Student Import", f"Imported {imported} student(s) from {file_name}")

        self.sync_excel()
        res = self.get_dashboard()
        res["action_message"] = f"Successfully imported {imported} student(s) and updated Excel."
        return res

    def add_expense(self, category: str, amount: float, description: str = "", expense_date: str = "") -> dict[str, Any]:
        cat = (category or "Other").strip()
        amt = float(amount)
        if amt <= 0:
            raise ValueError("Expense amount must be greater than zero.")
        edate = (expense_date or _today_iso()).strip()
        with self._connect() as conn:
            conn.execute(
                "INSERT INTO expenses (hostel_id, category, amount, description, expense_date, created_at) VALUES (1, ?, ?, ?, ?, ?)",
                (cat, amt, description.strip(), edate, _now_iso()),
            )
            self._log_activity(conn, "owner", "Owner", "Expense Recorded", f"{cat}: INR {amt:.2f} ({description.strip()})")
        res = self.get_dashboard()
        res["action_message"] = f"Recorded {cat} expense of INR {amt:.2f}."
        return res

    def submit_leave(self, student_id: int, reason: str, from_date: str, expected_return_date: str) -> dict[str, Any]:
        if not (reason or "").strip():
            raise ValueError("Leave reason is required.")
        with self._connect() as conn:
            st = conn.execute(
                "SELECT s.full_name, COALESCE(r.room_number, '-') AS room_number FROM students s LEFT JOIN rooms r ON r.id = s.room_id WHERE s.id = ?",
                (student_id,),
            ).fetchone()
            if not st:
                raise ValueError("Student not found.")
            conn.execute(
                "INSERT INTO leave_requests (student_id, student_name, room_number, reason, from_date, expected_return_date, status, parent_notified, created_at) VALUES (?, ?, ?, ?, ?, ?, 'pending', 1, ?)",
                (student_id, st["full_name"], st["room_number"], reason.strip(), from_date or _today_iso(), expected_return_date or _today_iso(), _now_iso()),
            )
            self._log_activity(conn, "student", st["full_name"], "Leave Applied", f"From {from_date} to {expected_return_date}: {reason.strip()}", student_id=student_id, student_name=st["full_name"])
        res = self.get_student_portal(student_id)
        res["action_message"] = "Leave application submitted to Owner."
        return res

    def decide_leave(self, leave_id: int, approved: bool) -> dict[str, Any]:
        status = "approved" if approved else "rejected"
        with self._connect() as conn:
            lv = conn.execute("SELECT * FROM leave_requests WHERE id = ?", (leave_id,)).fetchone()
            if not lv:
                raise ValueError("Leave request not found.")
            conn.execute("UPDATE leave_requests SET status = ? WHERE id = ?", (status, leave_id))
            self._log_activity(conn, "owner", "Owner", f"Leave {status.title()}", f"{lv['student_name']} leave {status}", student_id=lv["student_id"], student_name=lv["student_name"])
        res = self.get_dashboard()
        res["action_message"] = f"Leave request for {lv['student_name']} {status}."
        return res

    def submit_complaint(self, student_id: int, category: str, description: str) -> dict[str, Any]:
        if not (description or "").strip():
            raise ValueError("Complaint description is required.")
        with self._connect() as conn:
            st = conn.execute(
                "SELECT s.full_name, COALESCE(r.room_number, '-') AS room_number FROM students s LEFT JOIN rooms r ON r.id = s.room_id WHERE s.id = ?",
                (student_id,),
            ).fetchone()
            if not st:
                raise ValueError("Student not found.")
            conn.execute(
                "INSERT INTO complaints (student_id, student_name, room_number, category, description, status, created_at) VALUES (?, ?, ?, ?, ?, 'pending', ?)",
                (student_id, st["full_name"], st["room_number"], (category or "Other").strip(), description.strip(), _now_iso()),
            )
            self._log_activity(conn, "student", st["full_name"], "Complaint Submitted", f"[{category}] {description.strip()}", student_id=student_id, student_name=st["full_name"])
        res = self.get_student_portal(student_id)
        res["action_message"] = "Complaint submitted to Hostel Owner."
        return res

    def update_complaint(self, complaint_id: int, status: str, assigned_staff: str = "", resolution_note: str = "") -> dict[str, Any]:
        with self._connect() as conn:
            c = conn.execute("SELECT * FROM complaints WHERE id = ?", (complaint_id,)).fetchone()
            if not c:
                raise ValueError("Complaint not found.")
            conn.execute(
                "UPDATE complaints SET status = ?, assigned_staff = ?, resolution_note = ? WHERE id = ?",
                (status, assigned_staff.strip(), resolution_note.strip(), complaint_id),
            )
            self._log_activity(conn, "owner", "Owner", f"Complaint {status.title()}", f"#{complaint_id} ({c['category']}) -> {status}", student_id=c["student_id"], student_name=c["student_name"])
        res = self.get_dashboard()
        res["action_message"] = f"Complaint #{complaint_id} updated to {status}."
        return res

    def add_visitor(self, visitor_name: str, visitor_phone: str, student_id: int, purpose: str = "") -> dict[str, Any]:
        if not (visitor_name or "").strip():
            raise ValueError("Visitor name is required.")
        with self._connect() as conn:
            st = conn.execute("SELECT full_name FROM students WHERE id = ?", (int(student_id),)).fetchone()
            if not st:
                raise ValueError("Student not found.")
            now = _now_iso()
            conn.execute(
                "INSERT INTO visitors (visitor_name, visitor_phone, student_id, student_name, purpose, entry_time, status, created_at) VALUES (?, ?, ?, ?, ?, ?, 'approved', ?)",
                (visitor_name.strip(), visitor_phone.strip(), int(student_id), st["full_name"], purpose.strip(), now, now),
            )
            self._log_activity(conn, "owner", "Owner", "Visitor Entry", f"{visitor_name.strip()} visiting {st['full_name']}", student_id=int(student_id), student_name=st["full_name"])
        res = self.get_dashboard()
        res["action_message"] = f"Visitor {visitor_name.strip()} logged."
        return res

    def mark_visitor_exit(self, visitor_id: int) -> dict[str, Any]:
        with self._connect() as conn:
            v = conn.execute("SELECT * FROM visitors WHERE id = ?", (visitor_id,)).fetchone()
            if not v:
                raise ValueError("Visitor record not found.")
            conn.execute("UPDATE visitors SET exit_time = ?, status = 'exited' WHERE id = ?", (_now_iso(), visitor_id))
        res = self.get_dashboard()
        res["action_message"] = f"Visitor {v['visitor_name']} marked exited."
        return res

    def update_mess_menu(self, day_of_week: str, breakfast: str, lunch: str, dinner: str) -> dict[str, Any]:
        with self._connect() as conn:
            conn.execute(
                "UPDATE mess_menus SET breakfast = ?, lunch = ?, dinner = ? WHERE day_of_week = ?",
                (breakfast.strip(), lunch.strip(), dinner.strip(), day_of_week.strip()),
            )
        res = self.get_dashboard()
        res["action_message"] = f"Updated {day_of_week} mess menu."
        return res

    def update_subscription(self, plan: str, billing_cycle: str = "monthly") -> dict[str, Any]:
        prices = {"Free": 0.0, "Basic": 499.0, "Premium": 1499.0}
        if plan not in prices:
            raise ValueError("Plan must be Free, Basic, or Premium.")
        amt = prices[plan] * (10 if billing_cycle == "annual" else 1)
        exp = _add_one_month(_today_iso())
        with self._connect() as conn:
            conn.execute(
                "INSERT INTO subscriptions (hostel_id, plan, billing_cycle, amount, status, expires_at, created_at) VALUES (1, ?, ?, ?, 'active', ?, ?)",
                (plan, billing_cycle, amt, exp, _now_iso()),
            )
            self._log_activity(conn, "owner", "Owner", "Subscription Updated", f"Switched to {plan} ({billing_cycle}, INR {amt:.2f})")
        res = self.get_dashboard()
        res["action_message"] = f"Subscription updated to {plan} ({billing_cycle})."
        return res

    def get_receipt_html(self, tx_id: int) -> str:
        """Generate a clean printable/PDF-ready HTML receipt for a confirmed transaction."""
        with self._connect() as conn:
            tx = conn.execute("SELECT * FROM transactions WHERE id = ?", (tx_id,)).fetchone()
            if not tx:
                raise ValueError("Transaction not found.")
            settings = conn.execute("SELECT hostel_name, hostel_code, owner_name, owner_phone FROM owner_settings WHERE id = 1").fetchone()
            st = conn.execute("SELECT student_code, previous_balance FROM students WHERE id = ?", (tx["student_id"],)).fetchone()
        prev_bal = float(st["previous_balance"]) if st else 0.0
        rem_bal = max(0.0, prev_bal - float(tx["amount"])) if tx["status"] == "confirmed" else float(tx["amount"])
        return f"""<!DOCTYPE html>
<html lang="en"><head><meta charset="UTF-8"><title>Receipt #{tx['id']}</title>
<style>body{{font-family:Segoe UI,sans-serif;max-width:640px;margin:2rem auto;padding:1.5rem;border:1px solid #cbd5e1;border-radius:12px}}
h1{{margin:0 0 .25rem;font-size:1.35rem}}table{{width:100%;border-collapse:collapse;margin-top:1rem}}
td{{padding:.5rem;border-bottom:1px solid #e2e8f0}}td:first-child{{color:#475569;width:45%}}</style></head>
<body><h1>{settings['hostel_name']} ({settings['hostel_code']})</h1>
<p>Official Payment Receipt &mdash; Transaction #{tx['id']}</p>
<table>
<tr><td>Student Name</td><td><strong>{tx['student_name']}</strong> ({st['student_code'] if st else ''})</td></tr>
<tr><td>Room &amp; Bed</td><td>Room {tx['room_number']} ({tx['bed_label']})</td></tr>
<tr><td>Reference ID</td><td><code>{tx['reference_id']}</code></td></tr>
<tr><td>Payment Date</td><td>{tx['confirmed_at'] or tx['submitted_at']}</td></tr>
<tr><td>Payment Method</td><td>{tx['payment_method']}</td></tr>
<tr><td>Amount Paid</td><td><strong>INR {tx['amount']:.2f}</strong></td></tr>
<tr><td>Previous Balance</td><td>INR {prev_bal:.2f}</td></tr>
<tr><td>Remaining Balance</td><td>INR {rem_bal:.2f}</td></tr>
<tr><td>Next Due Date</td><td>{tx['next_due_date'] or '-'}</td></tr>
</table>
<p style="margin-top:1.25rem;font-size:.85rem;color:#475569">Owner: {settings['owner_name']} ({settings['owner_phone']}) &bull; <button onclick="window.print()">Print / Save PDF</button></p>
</body></html>"""

    def get_dashboard(self) -> dict[str, Any]:
        """Return complete dashboard state: KPIs, rooms with bed slots, students, owner settings, reminders."""
        with self._connect() as conn:
            self._expire_overdue_transactions(conn)
            settings = dict(conn.execute("SELECT * FROM owner_settings WHERE id = 1").fetchone())
            # Never expose password hashes or SMTP secrets
            settings["has_smtp_password"] = bool(settings.pop("smtp_password", ""))
            settings["has_owner_password"] = bool(settings.pop("owner_password_hash", ""))
            settings.pop("admin_password_hash", None)

            rooms_raw = [dict(r) for r in conn.execute("SELECT * FROM rooms ORDER BY room_number").fetchall()]
            students_raw = [
                dict(s)
                for s in conn.execute(
                    """
                    SELECT s.*, COALESCE(r.room_number, 'Unassigned') AS room_number,
                           COALESCE(r.floor, '-') AS floor
                    FROM students s
                    LEFT JOIN rooms r ON r.id = s.room_id
                    ORDER BY room_number, s.bed_label, s.full_name
                    """
                ).fetchall()
            ]
            reminders_raw = [
                dict(rem)
                for rem in conn.execute(
                    "SELECT * FROM owner_reminders ORDER BY id DESC LIMIT 100"
                ).fetchall()
            ]
            login_requests_raw = [
                dict(lr)
                for lr in conn.execute(
                    """
                    SELECT lr.*, COALESCE(r.room_number, '') AS room_number, COALESCE(s.bed_label, '') AS bed_label
                    FROM login_requests lr
                    LEFT JOIN students s ON s.id = lr.student_id
                    LEFT JOIN rooms r ON r.id = s.room_id
                    ORDER BY CASE WHEN lr.status = 'pending' THEN 0 ELSE 1 END, lr.id DESC
                    LIMIT 100
                    """
                ).fetchall()
            ]
            activity_logs_raw = [
                dict(act)
                for act in conn.execute(
                    "SELECT * FROM activity_logs ORDER BY id DESC LIMIT 150"
                ).fetchall()
            ]
            transactions_raw = [
                dict(tx)
                for tx in conn.execute(
                    """
                    SELECT * FROM transactions
                    ORDER BY CASE WHEN status = 'awaiting_confirmation' THEN 0 ELSE 1 END, id DESC
                    LIMIT 150
                    """
                ).fetchall()
            ]
            mail_outbox_raw = [
                dict(m)
                for m in conn.execute(
                    "SELECT * FROM mail_outbox ORDER BY id DESC LIMIT 100"
                ).fetchall()
            ]
            expenses_raw = [dict(e) for e in conn.execute("SELECT * FROM expenses ORDER BY id DESC LIMIT 100").fetchall()]
            leaves_raw = [dict(l) for l in conn.execute("SELECT * FROM leave_requests ORDER BY id DESC LIMIT 100").fetchall()]
            complaints_raw = [dict(c) for c in conn.execute("SELECT * FROM complaints ORDER BY id DESC LIMIT 100").fetchall()]
            visitors_raw = [dict(v) for v in conn.execute("SELECT * FROM visitors ORDER BY id DESC LIMIT 100").fetchall()]
            mess_menus_raw = [dict(m) for m in conn.execute("SELECT * FROM mess_menus ORDER BY id").fetchall()]
            sub_row = conn.execute("SELECT * FROM subscriptions ORDER BY id DESC LIMIT 1").fetchone()
            subscription = dict(sub_row) if sub_row else {"plan": "Free", "billing_cycle": "monthly", "amount": 0.0, "status": "active"}

        # Build room occupancy view with per-bed slot breakdown
        students_by_room: dict[int, list[dict[str, Any]]] = {}
        for st in students_raw:
            st["has_password"] = bool(st.pop("password_hash", ""))
            st["in_hostel"] = bool(st["in_hostel"])
            st["payment_done"] = bool(st["payment_done"])
            st["login_approved"] = bool(st.get("login_approved", 1))
            if st["room_id"] is not None:
                students_by_room.setdefault(st["room_id"], []).append(st)

        rooms: list[dict[str, Any]] = []
        total_beds = 0
        occupied_beds = 0

        for room in rooms_raw:
            r_students = students_by_room.get(room["id"], [])
            bed_map = {s["bed_label"]: s for s in r_students if s["bed_label"]}
            slots = []
            for idx in range(1, room["total_beds"] + 1):
                label = f"Bed {idx}"
                occupant = bed_map.get(label)
                slots.append(
                    {
                        "bed_label": label,
                        "occupied": occupant is not None,
                        "student": occupant,
                    }
                )
            occ_count = len(r_students)
            avail_count = max(0, room["total_beds"] - occ_count)
            total_beds += room["total_beds"]
            occupied_beds += occ_count
            rooms.append(
                {
                    **room,
                    "occupied_beds": occ_count,
                    "available_beds": avail_count,
                    "beds": slots,
                }
            )

        total_students = len(students_raw)
        in_hostel_count = sum(1 for s in students_raw if s["in_hostel"])
        not_in_hostel_count = total_students - in_hostel_count
        paid_students = [s for s in students_raw if s["payment_done"]]
        pending_students = [s for s in students_raw if not s["payment_done"]]

        excel_mtime = (
            datetime.fromtimestamp(self.excel_path.stat().st_mtime).strftime("%Y-%m-%d %H:%M:%S")
            if self.excel_path.exists()
            else None
        )

        pending_login_count = sum(1 for lr in login_requests_raw if lr["status"] == "pending")
        pending_tx_count = sum(1 for tx in transactions_raw if tx["status"] == "awaiting_confirmation")

        total_expenses = round(sum(float(e["amount"]) for e in expenses_raw), 2)
        paid_amt = round(sum(s["fee_amount"] for s in paid_students), 2)

        summary = {
            "total_rooms": len(rooms),
            "total_beds": total_beds,
            "occupied_beds": occupied_beds,
            "available_beds": max(0, total_beds - occupied_beds),
            "occupancy_rate": round((occupied_beds / total_beds) * 100, 1) if total_beds else 0.0,
            "total_students": total_students,
            "in_hostel_count": in_hostel_count,
            "not_in_hostel_count": not_in_hostel_count,
            "paid_count": len(paid_students),
            "pending_count": len(pending_students),
            "paid_amount": paid_amt,
            "pending_amount": round(sum(s["fee_amount"] for s in pending_students), 2),
            "total_expenses": total_expenses,
            "net_income": round(paid_amt - total_expenses, 2),
            "reminders_sent_count": len(reminders_raw),
            "pending_login_count": pending_login_count,
            "pending_tx_count": pending_tx_count,
            "excel_path": str(self.excel_path),
            "excel_last_synced": excel_mtime,
        }

        return {
            "summary": summary,
            "rooms": rooms,
            "students": students_raw,
            "reminders": reminders_raw,
            "login_requests": login_requests_raw,
            "activity_logs": activity_logs_raw,
            "transactions": transactions_raw,
            "mail_outbox": mail_outbox_raw,
            "expenses": expenses_raw,
            "leave_requests": leaves_raw,
            "complaints": complaints_raw,
            "visitors": visitors_raw,
            "mess_menus": mess_menus_raw,
            "subscription": subscription,
            "owner_settings": settings,
        }

    def add_room(self, payload: dict[str, Any]) -> dict[str, Any]:
        room_number = str(payload.get("room_number", "")).strip()
        floor = str(payload.get("floor", "Floor 1")).strip() or "Floor 1"
        room_type = str(payload.get("room_type", "6-Bed Dorm")).strip() or "6-Bed Dorm"
        total_beds = int(payload.get("total_beds", 6))
        monthly_rent = float(payload.get("monthly_rent", 6000.0))

        if not room_number:
            raise ValueError("Room number is required.")
        if total_beds < 1 or total_beds > 100:
            raise ValueError("Beds per room must be between 1 and 100.")
        if monthly_rent < 0:
            raise ValueError("Monthly rent cannot be negative.")

        with self._connect() as conn:
            existing = conn.execute(
                "SELECT id FROM rooms WHERE room_number = ?", (room_number,)
            ).fetchone()
            if existing:
                raise ValueError(f"Room {room_number} already exists.")
            conn.execute(
                "INSERT INTO rooms (room_number, floor, total_beds, monthly_rent, room_type) VALUES (?, ?, ?, ?, ?)",
                (room_number, floor, total_beds, monthly_rent, room_type),
            )
            self._log_activity(conn, "owner", "Owner", "Room Added", f"Created Room {room_number} ({total_beds} beds, INR {monthly_rent:.0f})")
        self.sync_excel()
        result = self.get_dashboard()
        result["action_message"] = f"Room {room_number} added."
        return result

    def update_room(self, room_id: int, payload: dict[str, Any]) -> dict[str, Any]:
        with self._connect() as conn:
            current = conn.execute("SELECT * FROM rooms WHERE id = ?", (room_id,)).fetchone()
            if not current:
                raise ValueError("Room not found.")

            room_number = str(payload.get("room_number", current["room_number"])).strip()
            floor = str(payload.get("floor", current["floor"])).strip() or current["floor"]
            room_type = str(payload.get("room_type", current["room_type"])).strip() or current["room_type"]
            total_beds = int(payload.get("total_beds", current["total_beds"]))
            monthly_rent = float(payload.get("monthly_rent", current["monthly_rent"]))

            if not room_number:
                raise ValueError("Room number is required.")
            if total_beds < 1 or total_beds > 100:
                raise ValueError("Beds per room must be between 1 and 100.")
            if monthly_rent < 0:
                raise ValueError("Monthly rent cannot be negative.")

            dup = conn.execute(
                "SELECT id FROM rooms WHERE room_number = ? AND id != ?", (room_number, room_id)
            ).fetchone()
            if dup:
                raise ValueError(f"Room {room_number} already exists.")

            occupants = conn.execute(
                "SELECT id, bed_label FROM students WHERE room_id = ? ORDER BY bed_label, id",
                (room_id,),
            ).fetchall()
            if len(occupants) > total_beds:
                raise ValueError(
                    f"Cannot reduce beds to {total_beds}: {len(occupants)} student(s) currently occupy Room {current['room_number']}. Move or remove a student first."
                )

            conn.execute(
                """
                UPDATE rooms
                SET room_number = ?, floor = ?, total_beds = ?, monthly_rent = ?, room_type = ?
                WHERE id = ?
                """,
                (room_number, floor, total_beds, monthly_rent, room_type, room_id),
            )

            # Re-pack any student whose bed index exceeds the new total_beds
            valid_labels = {f"Bed {i}" for i in range(1, total_beds + 1)}
            used_valid = {o["bed_label"] for o in occupants if o["bed_label"] in valid_labels}
            free_labels = [f"Bed {i}" for i in range(1, total_beds + 1) if f"Bed {i}" not in used_valid]
            for occ in occupants:
                if occ["bed_label"] not in valid_labels:
                    new_label = free_labels.pop(0)
                    conn.execute("UPDATE students SET bed_label = ? WHERE id = ?", (new_label, occ["id"]))
            self._log_activity(conn, "owner", "Owner", "Room Edited", f"Updated Room {room_number} ({total_beds} beds, INR {monthly_rent:.0f})")

        self.sync_excel()
        result = self.get_dashboard()
        result["action_message"] = f"Room {room_number} updated ({total_beds} beds)."
        return result

    def delete_room(self, room_id: int) -> dict[str, Any]:
        with self._connect() as conn:
            room = conn.execute("SELECT room_number FROM rooms WHERE id = ?", (room_id,)).fetchone()
            if not room:
                raise ValueError("Room not found.")
            occ_count = conn.execute("SELECT COUNT(*) FROM students WHERE room_id = ?", (room_id,)).fetchone()[0]
            if occ_count > 0:
                raise ValueError(
                    f"Room {room['room_number']} still has {occ_count} student(s). Reassign or remove them before deleting the room."
                )
            conn.execute("DELETE FROM rooms WHERE id = ?", (room_id,))
            self._log_activity(conn, "owner", "Owner", "Room Deleted", f"Deleted Room {room['room_number']}")
        self.sync_excel()
        result = self.get_dashboard()
        result["action_message"] = f"Room {room['room_number']} deleted."
        return result

    def _find_available_bed(
        self,
        conn: sqlite3.Connection,
        room_id: int,
        preferred_bed: str = "",
        exclude_student_id: int | None = None,
    ) -> str:
        room = conn.execute("SELECT total_beds, room_number FROM rooms WHERE id = ?", (room_id,)).fetchone()
        if not room:
            raise ValueError("Selected room does not exist.")
        if exclude_student_id is not None:
            taken = {
                row["bed_label"]
                for row in conn.execute(
                    "SELECT bed_label FROM students WHERE room_id = ? AND id != ?",
                    (room_id, exclude_student_id),
                ).fetchall()
            }
        else:
            taken = {
                row["bed_label"]
                for row in conn.execute("SELECT bed_label FROM students WHERE room_id = ?", (room_id,)).fetchall()
            }
        if preferred_bed:
            if preferred_bed in taken:
                raise ValueError(f"{preferred_bed} in Room {room['room_number']} is already occupied.")
            valid_beds = {f"Bed {i}" for i in range(1, room["total_beds"] + 1)}
            if preferred_bed not in valid_beds:
                raise ValueError(f"{preferred_bed} is not valid for Room {room['room_number']} ({room['total_beds']} beds).")
            return preferred_bed
        for idx in range(1, room["total_beds"] + 1):
            candidate = f"Bed {idx}"
            if candidate not in taken:
                return candidate
        raise ValueError(f"Room {room['room_number']} has no available beds.")

    def _resolve_unique_username(
        self, conn: sqlite3.Connection, requested: str, full_name: str, exclude_student_id: int | None = None
    ) -> str:
        if requested.strip():
            uname = requested.strip().lower()
            if exclude_student_id is not None:
                dup = conn.execute(
                    "SELECT id FROM students WHERE LOWER(username) = ? AND id != ?",
                    (uname, exclude_student_id),
                ).fetchone()
            else:
                dup = conn.execute("SELECT id FROM students WHERE LOWER(username) = ?", (uname,)).fetchone()
            if dup:
                raise ValueError(f"Username '{uname}' is already taken by another student.")
            return uname

        used = {
            r["username"].lower()
            for r in conn.execute(
                "SELECT username FROM students WHERE username != '' AND (? IS NULL OR id != ?)",
                (exclude_student_id, exclude_student_id),
            ).fetchall()
        }
        base = _slug_username(full_name)
        candidate = base
        idx = 2
        while candidate in used:
            candidate = f"{base}{idx}"
            idx += 1
        return candidate

    def add_student(self, payload: dict[str, Any]) -> dict[str, Any]:
        full_name = str(payload.get("full_name", "")).strip()
        if not full_name:
            raise ValueError("Student name is required.")

        room_id_raw = payload.get("room_id")
        if room_id_raw in (None, ""):
            raise ValueError("Please assign a room with an available bed.")
        room_id = int(room_id_raw)
        preferred_bed = str(payload.get("bed_label", "")).strip()

        phone = str(payload.get("phone", "")).strip()
        norm_phone = _normalize_phone(phone)
        if len(norm_phone) < 6:
            raise ValueError("A valid student mobile number (at least 6 digits) is required for login.")

        email = str(payload.get("email", "")).strip()
        course_or_work = str(payload.get("course_or_work", "")).strip()
        in_hostel = 1 if bool(payload.get("in_hostel", True)) else 0
        hostel_status_note = str(
            payload.get("hostel_status_note")
            or ("Present in Hostel" if in_hostel else "Checked Out")
        ).strip()
        fee_amount = float(payload.get("fee_amount", 6000.0))
        payment_done = 1 if bool(payload.get("payment_done", False)) else 0
        payment_method = str(payload.get("payment_method", "UPI" if payment_done else "")).strip()
        due_date = str(payload.get("due_date") or _today_iso()).strip()
        login_approved = 1 if bool(payload.get("login_approved", True)) else 0

        username_raw = str(payload.get("username", "")).strip()
        password_raw = str(payload.get("password", "")).strip() or "student123"
        password_hash = _hash_password(password_raw)

        now = _now_iso()
        payment_date = _today_iso() if payment_done else None
        excel_synced_at = now if payment_done else None

        with self._connect() as conn:
            for existing_st in conn.execute("SELECT id, phone, full_name FROM students").fetchall():
                if _normalize_phone(existing_st["phone"]) == norm_phone:
                    raise ValueError(f"Mobile number {phone} is already registered to {existing_st['full_name']}.")
            username = self._resolve_unique_username(conn, username_raw, full_name)
            bed_label = self._find_available_bed(conn, room_id, preferred_bed)
            cur = conn.execute(
                """
                INSERT INTO students (
                    full_name, username, password_hash, phone, email, course_or_work, room_id, bed_label,
                    in_hostel, hostel_status_note, fee_amount, payment_done,
                    payment_date, payment_method, due_date, excel_synced_at, login_approved, created_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    full_name,
                    username,
                    password_hash,
                    phone,
                    email,
                    course_or_work,
                    room_id,
                    bed_label,
                    in_hostel,
                    hostel_status_note,
                    fee_amount,
                    payment_done,
                    payment_date,
                    payment_method,
                    due_date,
                    excel_synced_at,
                    login_approved,
                    now,
                ),
            )
            student_id = cur.lastrowid
            self._log_activity(
                conn, "owner", "Owner", "Student Added",
                f"Added {full_name} (mobile {phone}, {bed_label}, payment {'Done' if payment_done else 'Pending'})",
                student_id=student_id, student_name=full_name,
            )

        action_note = ""
        if payment_done:
            self.sync_excel()
            action_note = f"Added {full_name} (mobile: {phone}), payment recorded in Excel."
        else:
            self.sync_excel()
            reminder = self.send_owner_reminder(student_id)
            action_note = f"Added {full_name} (mobile: {phone}). Payment pending — reminder #{reminder['id']} sent to owner."

        result = self.get_dashboard()
        result["action_message"] = action_note
        return result

    def update_student(self, student_id: int, payload: dict[str, Any]) -> dict[str, Any]:
        """Edit any details of an already-existing student (profile, mobile, room/bed, presence, payment, login approval)."""
        now = _now_iso()
        send_reminder = False

        with self._connect() as conn:
            current = conn.execute("SELECT * FROM students WHERE id = ?", (student_id,)).fetchone()
            if not current:
                raise ValueError("Student not found.")

            full_name = str(payload.get("full_name", current["full_name"])).strip()
            if not full_name:
                raise ValueError("Student name is required.")

            phone = str(payload.get("phone", current["phone"])).strip()
            norm_phone = _normalize_phone(phone)
            if len(norm_phone) < 6:
                raise ValueError("A valid student mobile number (at least 6 digits) is required.")
            for other in conn.execute("SELECT id, phone, full_name FROM students WHERE id != ?", (student_id,)).fetchall():
                if _normalize_phone(other["phone"]) == norm_phone:
                    raise ValueError(f"Mobile number {phone} is already registered to {other['full_name']}.")

            email = str(payload.get("email", current["email"])).strip()
            course_or_work = str(payload.get("course_or_work", current["course_or_work"])).strip()

            room_id_raw = payload.get("room_id", current["room_id"])
            if room_id_raw in (None, ""):
                raise ValueError("Please assign a room.")
            room_id = int(room_id_raw)
            preferred_bed = str(payload.get("bed_label", current["bed_label"] if room_id == current["room_id"] else "")).strip()
            bed_label = self._find_available_bed(conn, room_id, preferred_bed, exclude_student_id=student_id)

            in_hostel = 1 if bool(payload.get("in_hostel", current["in_hostel"])) else 0
            if "hostel_status_note" in payload and str(payload["hostel_status_note"]).strip():
                hostel_status_note = str(payload["hostel_status_note"]).strip()
            elif in_hostel != current["in_hostel"]:
                hostel_status_note = "Present in Hostel" if in_hostel else "Not in Hostel (Checked Out)"
            else:
                hostel_status_note = current["hostel_status_note"]

            fee_amount = float(payload.get("fee_amount", current["fee_amount"]))
            if fee_amount < 0:
                raise ValueError("Fee amount cannot be negative.")
            due_date = str(payload.get("due_date", current["due_date"])).strip() or current["due_date"]

            payment_done = 1 if bool(payload.get("payment_done", current["payment_done"])) else 0
            if payment_done:
                payment_method = str(payload.get("payment_method") or current["payment_method"] or "UPI").strip()
                payment_date = current["payment_date"] or _today_iso()
                excel_synced_at = now
            else:
                payment_method = ""
                payment_date = None
                excel_synced_at = None
                if current["payment_done"] and bool(payload.get("send_reminder_if_pending", True)):
                    send_reminder = True

            login_approved = 1 if bool(payload.get("login_approved", current["login_approved"])) else 0
            username_req = str(payload.get("username", current["username"])).strip()
            username = self._resolve_unique_username(conn, username_req, full_name, exclude_student_id=student_id)
            password_raw = str(payload.get("password", "")).strip()
            password_hash = _hash_password(password_raw) if password_raw else current["password_hash"]

            conn.execute(
                """
                UPDATE students
                SET full_name = ?, username = ?, password_hash = ?, phone = ?, email = ?, course_or_work = ?,
                    room_id = ?, bed_label = ?, in_hostel = ?, hostel_status_note = ?,
                    fee_amount = ?, payment_done = ?, payment_date = ?, payment_method = ?,
                    due_date = ?, excel_synced_at = ?, login_approved = ?
                WHERE id = ?
                """,
                (
                    full_name,
                    username,
                    password_hash,
                    phone,
                    email,
                    course_or_work,
                    room_id,
                    bed_label,
                    in_hostel,
                    hostel_status_note,
                    fee_amount,
                    payment_done,
                    payment_date,
                    payment_method,
                    due_date,
                    excel_synced_at,
                    login_approved,
                    student_id,
                ),
            )
            self._log_activity(
                conn, "owner", "Owner", "Student Edited",
                f"Updated {full_name} (mobile {phone}, {bed_label}, {'In Hostel' if in_hostel else 'Not in Hostel'}, {'Paid' if payment_done else 'Pending'})",
                student_id=student_id, student_name=full_name,
            )

        self.sync_excel()
        if send_reminder:
            self.send_owner_reminder(student_id)
            action_msg = f"Updated {full_name}. Payment set to Pending and reminder sent to owner."
        elif payment_done:
            action_msg = f"Updated {full_name} and synced Excel."
        else:
            action_msg = f"Updated {full_name}."

        result = self.get_dashboard()
        result["action_message"] = action_msg
        return result

    def toggle_hostel_presence(
        self,
        student_id: int,
        in_hostel: bool | None = None,
        note: str | None = None,
        actor_role: str = "owner",
        actor_name: str = "Owner",
    ) -> dict[str, Any]:
        with self._connect() as conn:
            row = conn.execute("SELECT * FROM students WHERE id = ?", (student_id,)).fetchone()
            if not row:
                raise ValueError("Student not found.")
            next_val = (1 if in_hostel else 0) if in_hostel is not None else (0 if row["in_hostel"] else 1)
            next_note = note.strip() if note else ("Present in Hostel" if next_val else "Not in Hostel (Checked Out)")
            conn.execute(
                "UPDATE students SET in_hostel = ?, hostel_status_note = ? WHERE id = ?",
                (next_val, next_note, student_id),
            )
            status_text = "In Hostel" if next_val else "Not in Hostel"
            self._log_activity(
                conn, actor_role, actor_name, f"Status: {status_text}",
                f"{row['full_name']} marked {status_text} ({next_note})",
                student_id=student_id, student_name=row["full_name"],
            )
        self.sync_excel()
        result = self.get_dashboard()
        result["action_message"] = f"{row['full_name']} status updated to {status_text}."
        return result

    def update_payment_status(
        self,
        student_id: int,
        payment_done: bool,
        payment_method: str = "UPI",
        send_reminder_if_pending: bool = True,
        actor_role: str = "owner",
        actor_name: str = "Owner",
    ) -> dict[str, Any]:
        """Core rule: If payment is done -> update in Excel; else -> send a reminder to owner."""
        now = _now_iso()
        with self._connect() as conn:
            row = conn.execute("SELECT * FROM students WHERE id = ?", (student_id,)).fetchone()
            if not row:
                raise ValueError("Student not found.")
            if payment_done:
                conn.execute(
                    """
                    UPDATE students
                    SET payment_done = 1,
                        payment_date = ?,
                        payment_method = ?,
                        excel_synced_at = ?
                    WHERE id = ?
                    """,
                    (_today_iso(), payment_method or "UPI", now, student_id),
                )
                self._log_activity(
                    conn, actor_role, actor_name, "Payment Completed (Excel Updated)",
                    f"{row['full_name']} paid INR {row['fee_amount']:.2f} via {payment_method or 'UPI'}",
                    student_id=student_id, student_name=row["full_name"],
                )
            else:
                conn.execute(
                    """
                    UPDATE students
                    SET payment_done = 0,
                        payment_date = NULL,
                        payment_method = '',
                        excel_synced_at = NULL
                    WHERE id = ?
                    """,
                    (student_id,),
                )
                self._log_activity(
                    conn, actor_role, actor_name, "Payment Marked Pending",
                    f"{row['full_name']} fee INR {row['fee_amount']:.2f} marked pending",
                    student_id=student_id, student_name=row["full_name"],
                )

        self.sync_excel()

        if payment_done:
            action_msg = f"Payment recorded for {row['full_name']} and updated in Excel ({self.excel_path.name})."
        elif send_reminder_if_pending:
            reminder = self.send_owner_reminder(student_id)
            action_msg = f"Payment pending for {row['full_name']}. Reminder sent to owner ({reminder['delivery_status']})."
        else:
            action_msg = f"Payment marked pending for {row['full_name']}."

        result = self.get_dashboard()
        result["action_message"] = action_msg
        return result

    def delete_student(self, student_id: int) -> dict[str, Any]:
        with self._connect() as conn:
            row = conn.execute("SELECT full_name, phone FROM students WHERE id = ?", (student_id,)).fetchone()
            if not row:
                raise ValueError("Student not found.")
            self._log_activity(
                conn, "owner", "Owner", "Student Removed",
                f"Removed {row['full_name']} ({row['phone']}) and freed bed",
                student_id=student_id, student_name=row["full_name"],
            )
            conn.execute("DELETE FROM students WHERE id = ?", (student_id,))
        self.sync_excel()
        result = self.get_dashboard()
        result["action_message"] = f"Removed {row['full_name']} and freed their bed."
        return result

    def update_owner_settings(self, payload: dict[str, Any]) -> dict[str, Any]:
        with self._connect() as conn:
            current = dict(conn.execute("SELECT * FROM owner_settings WHERE id = 1").fetchone())
            smtp_password = payload.get("smtp_password")
            if smtp_password in (None, ""):
                smtp_password = current["smtp_password"]
            owner_username = str(payload.get("owner_username", current["owner_username"])).strip() or current["owner_username"]
            new_owner_pwd = str(payload.get("owner_password", "")).strip()
            owner_password_hash = _hash_password(new_owner_pwd) if new_owner_pwd else current["owner_password_hash"]
            conn.execute(
                """
                UPDATE owner_settings
                SET hostel_name = ?,
                    hostel_code = ?,
                    owner_name = ?,
                    owner_email = ?,
                    owner_phone = ?,
                    owner_username = ?,
                    owner_password_hash = ?,
                    upi_id = ?,
                    upi_payee_name = ?,
                    bank_name = ?,
                    bank_account_name = ?,
                    bank_account_number = ?,
                    bank_ifsc = ?,
                    bank_branch = ?,
                    auto_remind_on_pending = ?,
                    smtp_host = ?,
                    smtp_port = ?,
                    smtp_user = ?,
                    smtp_password = ?
                WHERE id = 1
                """,
                (
                    str(payload.get("hostel_name", current["hostel_name"])).strip(),
                    re.sub(r"[^A-Z0-9_-]", "", str(payload.get("hostel_code", current["hostel_code"])).strip().upper()) or current["hostel_code"],
                    str(payload.get("owner_name", current["owner_name"])).strip(),
                    str(payload.get("owner_email", current["owner_email"])).strip(),
                    str(payload.get("owner_phone", current["owner_phone"])).strip(),
                    owner_username,
                    owner_password_hash,
                    str(payload.get("upi_id", current["upi_id"])).strip(),
                    str(payload.get("upi_payee_name", current["upi_payee_name"])).strip(),
                    str(payload.get("bank_name", current["bank_name"])).strip(),
                    str(payload.get("bank_account_name", current["bank_account_name"])).strip(),
                    str(payload.get("bank_account_number", current["bank_account_number"])).strip(),
                    str(payload.get("bank_ifsc", current["bank_ifsc"])).strip(),
                    str(payload.get("bank_branch", current["bank_branch"])).strip(),
                    1 if bool(payload.get("auto_remind_on_pending", current["auto_remind_on_pending"])) else 0,
                    str(payload.get("smtp_host", current["smtp_host"])).strip(),
                    int(payload.get("smtp_port", current["smtp_port"]) or 587),
                    str(payload.get("smtp_user", current["smtp_user"])).strip(),
                    str(smtp_password),
                ),
            )
        result = self.get_dashboard()
        result["action_message"] = "Owner settings saved."
        return result

    def send_owner_reminder(self, student_id: int) -> dict[str, Any]:
        """Generate and log (and optionally email via SMTP) an unpaid-fee reminder to the hostel owner."""
        with self._connect() as conn:
            settings = dict(conn.execute("SELECT * FROM owner_settings WHERE id = 1").fetchone())
            student = conn.execute(
                """
                SELECT s.*, COALESCE(r.room_number, 'Unassigned') AS room_number
                FROM students s
                LEFT JOIN rooms r ON r.id = s.room_id
                WHERE s.id = ?
                """,
                (student_id,),
            ).fetchone()
            if not student:
                raise ValueError("Student not found.")

            presence = "In Hostel" if student["in_hostel"] else "Not in Hostel"
            msg = (
                f"[{settings['hostel_name']}] Payment Pending Alert for {settings['owner_name']}: "
                f"Student {student['full_name']} (Room {student['room_number']}, {student['bed_label']}, "
                f"Presence: {presence}, Phone: {student['phone'] or 'N/A'}) has NOT completed payment of "
                f"INR {student['fee_amount']:.2f} (Due: {student['due_date']})."
            )

            channel = "Dashboard + Email Draft"
            delivery_status = "Sent (Demo Log)"

            if settings["smtp_host"] and settings["smtp_user"] and settings["smtp_password"] and settings["owner_email"]:
                try:
                    email_msg = EmailMessage()
                    email_msg["Subject"] = f"Hostel Payment Pending: {student['full_name']} (Room {student['room_number']})"
                    email_msg["From"] = settings["smtp_user"]
                    email_msg["To"] = settings["owner_email"]
                    email_msg.set_content(msg)
                    with smtplib.SMTP(settings["smtp_host"], int(settings["smtp_port"]), timeout=5) as server:
                        server.starttls()
                        server.login(settings["smtp_user"], settings["smtp_password"])
                        server.send_message(email_msg)
                    channel = f"SMTP Email -> {settings['owner_email']}"
                    delivery_status = "Email Sent"
                except Exception as exc:
                    channel = "Dashboard + Email Draft (SMTP fallback)"
                    delivery_status = f"Logged Locally (SMTP error: {exc})"

            now = _now_iso()
            cur = conn.execute(
                """
                INSERT INTO owner_reminders (
                    student_id, student_name, room_number, bed_label,
                    amount_due, due_date, channel, delivery_status, message, created_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    student["id"],
                    student["full_name"],
                    student["room_number"],
                    student["bed_label"],
                    student["fee_amount"],
                    student["due_date"],
                    channel,
                    delivery_status,
                    msg,
                    now,
                ),
            )
            rem_row = dict(
                conn.execute("SELECT * FROM owner_reminders WHERE id = ?", (cur.lastrowid,)).fetchone()
            )

        self._write_reminder_audit_log()
        return rem_row

    def process_all_pending_reminders(self) -> dict[str, Any]:
        """Check every student: paid -> sync Excel; pending -> send owner reminder."""
        with self._connect() as conn:
            pending_ids = [
                row["id"]
                for row in conn.execute("SELECT id FROM students WHERE payment_done = 0 ORDER BY id").fetchall()
            ]
        self.sync_excel()
        sent = [self.send_owner_reminder(sid) for sid in pending_ids]
        result = self.get_dashboard()
        if sent:
            result["action_message"] = (
                f"Excel synced for paid students. Sent {len(sent)} payment reminder(s) to owner."
            )
        else:
            result["action_message"] = "All students have paid! Excel workbook is up to date."
        return result

    def _write_reminder_audit_log(self) -> None:
        with self._connect() as conn:
            rows = [dict(r) for r in conn.execute("SELECT * FROM owner_reminders ORDER BY id DESC").fetchall()]
        self.reminder_log_path.write_text(json.dumps(rows, indent=2), encoding="utf-8")

    def sync_excel(self) -> str:
        """Regenerate the formatted Excel workbook with Paid Records, All Students, and Room Summary."""
        with self._connect() as conn:
            students = [
                dict(s)
                for s in conn.execute(
                    """
                    SELECT s.*, COALESCE(r.room_number, 'Unassigned') AS room_number,
                           COALESCE(r.floor, '-') AS floor
                    FROM students s
                    LEFT JOIN rooms r ON r.id = s.room_id
                    ORDER BY room_number, s.bed_label, s.full_name
                    """
                ).fetchall()
            ]
            rooms = [dict(r) for r in conn.execute("SELECT * FROM rooms ORDER BY room_number").fetchall()]

        wb = Workbook()

        header_fill = PatternFill(start_color="1E3A5F", end_color="1E3A5F", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True, size=11)
        paid_fill = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")
        paid_font = Font(color="166534", bold=True)
        pending_fill = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
        pending_font = Font(color="991B1B", bold=True)
        in_fill = PatternFill(start_color="E0F2FE", end_color="E0F2FE", fill_type="solid")
        out_fill = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
        thin_border = Border(
            left=Side(style="thin", color="CBD5E1"),
            right=Side(style="thin", color="CBD5E1"),
            top=Side(style="thin", color="CBD5E1"),
            bottom=Side(style="thin", color="CBD5E1"),
        )

        # Sheet 1: Paid_Records (Only students whose payment is DONE)
        ws_paid = wb.active
        ws_paid.title = "Paid_Records"
        paid_headers = [
            "Student ID",
            "Student Name",
            "Room No",
            "Bed",
            "Hostel Presence",
            "Amount Paid (INR)",
            "Payment Status",
            "Payment Date",
            "Method",
            "Excel Updated At",
        ]
        ws_paid.append(paid_headers)
        paid_students = [s for s in students if s["payment_done"]]
        for s in paid_students:
            ws_paid.append(
                [
                    s["id"],
                    s["full_name"],
                    s["room_number"],
                    s["bed_label"],
                    "In Hostel" if s["in_hostel"] else "Not in Hostel",
                    float(s["fee_amount"]),
                    "PAID",
                    s["payment_date"] or "-",
                    s["payment_method"] or "UPI",
                    s["excel_synced_at"] or _now_iso(),
                ]
            )
        ws_paid.append(
            ["", "TOTAL PAID", "", "", f"{len(paid_students)} Students", sum(float(s["fee_amount"]) for s in paid_students), "", "", "", ""]
        )
        self._style_sheet(ws_paid, header_fill, header_font, thin_border, status_col=7, paid_fill=paid_fill, paid_font=paid_font, pending_fill=pending_fill, pending_font=pending_font, presence_col=5, in_fill=in_fill, out_fill=out_fill, bold_last_row=True)

        # Sheet 2: All_Students (Full roster with presence and payment status)
        ws_all = wb.create_sheet("All_Students")
        all_headers = [
            "Student ID",
            "Student Name",
            "Phone",
            "Course/Dept",
            "Room No",
            "Bed",
            "In Hostel?",
            "Status Note",
            "Fee (INR)",
            "Payment Status",
            "Due Date",
            "Payment Date",
        ]
        ws_all.append(all_headers)
        for s in students:
            ws_all.append(
                [
                    s["id"],
                    s["full_name"],
                    s["phone"] or "-",
                    s["course_or_work"] or "-",
                    s["room_number"],
                    s["bed_label"],
                    "In Hostel" if s["in_hostel"] else "Not in Hostel",
                    s["hostel_status_note"],
                    float(s["fee_amount"]),
                    "PAID" if s["payment_done"] else "PENDING",
                    s["due_date"],
                    s["payment_date"] or "-",
                ]
            )
        self._style_sheet(ws_all, header_fill, header_font, thin_border, status_col=10, paid_fill=paid_fill, paid_font=paid_font, pending_fill=pending_fill, pending_font=pending_font, presence_col=7, in_fill=in_fill, out_fill=out_fill)

        # Sheet 3: Room_Occupancy_Summary
        ws_rooms = wb.create_sheet("Room_Occupancy_Summary")
        room_headers = ["Room No", "Floor", "Type", "Total Beds", "Occupied Beds", "Available Beds", "Monthly Rent (INR)"]
        ws_rooms.append(room_headers)
        occ_counts: dict[int, int] = {}
        for s in students:
            if s["room_id"] is not None:
                occ_counts[s["room_id"]] = occ_counts.get(s["room_id"], 0) + 1
        total_b = 0
        total_o = 0
        for r in rooms:
            occ = occ_counts.get(r["id"], 0)
            avail = max(0, r["total_beds"] - occ)
            total_b += r["total_beds"]
            total_o += occ
            ws_rooms.append([r["room_number"], r["floor"], r["room_type"], r["total_beds"], occ, avail, float(r["monthly_rent"])])
        ws_rooms.append(["TOTAL", "-", f"{len(rooms)} Rooms", total_b, total_o, max(0, total_b - total_o), "-"])
        self._style_sheet(ws_rooms, header_fill, header_font, thin_border, bold_last_row=True)

        # Sheet 4: Transactions_Ledger
        with self._connect() as conn:
            tx_rows = [dict(t) for t in conn.execute("SELECT * FROM transactions ORDER BY id DESC").fetchall()]
        ws_tx = wb.create_sheet("Transactions_Ledger")
        ws_tx.append(["Tx ID", "Student Name", "Room No", "Amount (INR)", "Method", "Reference ID", "Status", "Submitted At", "24h Expires At", "Confirmed At", "Next Due Date"])
        for t in tx_rows:
            ws_tx.append([
                t["id"],
                t["student_name"],
                t["room_number"],
                float(t["amount"]),
                t["payment_method"],
                t["reference_id"],
                t["status"].upper(),
                t["submitted_at"],
                t["expires_at"],
                t["confirmed_at"] or "-",
                t["next_due_date"] or "-",
            ])
        self._style_sheet(ws_tx, header_fill, header_font, thin_border)

        wb.save(self.excel_path)
        return str(self.excel_path)

    @staticmethod
    def _style_sheet(
        ws: Any,
        header_fill: PatternFill,
        header_font: Font,
        border: Border,
        status_col: int | None = None,
        paid_fill: PatternFill | None = None,
        paid_font: Font | None = None,
        pending_fill: PatternFill | None = None,
        pending_font: Font | None = None,
        presence_col: int | None = None,
        in_fill: PatternFill | None = None,
        out_fill: PatternFill | None = None,
        bold_last_row: bool = False,
    ) -> None:
        ws.freeze_panes = "A2"
        max_row = ws.max_row
        max_col = ws.max_column

        for col_idx in range(1, max_col + 1):
            cell = ws.cell(row=1, column=col_idx)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border

        for row_idx in range(2, max_row + 1):
            is_last = bold_last_row and row_idx == max_row
            for col_idx in range(1, max_col + 1):
                cell = ws.cell(row=row_idx, column=col_idx)
                cell.border = border
                cell.alignment = Alignment(vertical="center")
                if is_last:
                    cell.font = Font(bold=True)
                if status_col and col_idx == status_col and not is_last:
                    if cell.value == "PAID" and paid_fill and paid_font:
                        cell.fill = paid_fill
                        cell.font = paid_font
                    elif cell.value == "PENDING" and pending_fill and pending_font:
                        cell.fill = pending_fill
                        cell.font = pending_font
                if presence_col and col_idx == presence_col and not is_last:
                    if cell.value == "In Hostel" and in_fill:
                        cell.fill = in_fill
                    elif cell.value == "Not in Hostel" and out_fill:
                        cell.fill = out_fill

        for col_idx in range(1, max_col + 1):
            col_letter = get_column_letter(col_idx)
            max_len = max(
                (len(str(ws.cell(row=r, column=col_idx).value or "")) for r in range(1, max_row + 1)),
                default=10,
            )
            ws.column_dimensions[col_letter].width = min(max(max_len + 4, 12), 34)

    def get_excel_preview(self) -> dict[str, Any]:
        """Read the current .xlsx workbook and return sheet rows for live preview in the UI."""
        from openpyxl import load_workbook

        if not self.excel_path.exists():
            self.sync_excel()
        wb = load_workbook(self.excel_path, data_only=True)
        try:
            sheets: dict[str, list[list[Any]]] = {}
            for name in wb.sheetnames:
                ws = wb[name]
                sheets[name] = [
                    [cell if cell is not None else "" for cell in row]
                    for row in ws.iter_rows(values_only=True)
                ]
        finally:
            wb.close()
        return {
            "file_name": self.excel_path.name,
            "file_path": str(self.excel_path),
            "sheets": sheets,
        }
