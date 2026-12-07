"""Lightweight HTTP server serving the Hostel Demo API (with Owner/Student auth) and frontend UI."""

from __future__ import annotations

import json
import mimetypes
import os
import re
from http import HTTPStatus
from http.cookies import SimpleCookie
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any
from urllib.parse import parse_qs, urlparse

from backend.hostel_service import HostelService
from backend.qr_svg import generate_qr_svg
from backend.saas_modules import build_error_report_csv, build_import_template_xlsx


BASE_DIR = Path(__file__).resolve().parent.parent
FRONTEND_DIR = BASE_DIR / "frontend"
SESSION_COOKIE = "hostel_session"


def create_handler(service: HostelService):
    class HostelRequestHandler(BaseHTTPRequestHandler):
        server_version = "HostelDemo/2.0"

        def log_message(self, format: str, *args: Any) -> None:  # noqa: A002
            print(f"[{self.log_date_time_string()}] {format % args}")

        def _send_json(self, status: int, data: Any, extra_headers: dict[str, str] | None = None) -> None:
            body = json.dumps(data, ensure_ascii=False).encode("utf-8")
            self.send_response(status)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.send_header("Cache-Control", "no-store")
            if extra_headers:
                for k, v in extra_headers.items():
                    self.send_header(k, v)
            self.end_headers()
            self.wfile.write(body)

        def _send_file(self, file_path: Path, download_name: str | None = None) -> None:
            if not file_path.exists() or not file_path.is_file():
                self._send_json(HTTPStatus.NOT_FOUND, {"error": "File not found"})
                return
            data = file_path.read_bytes()
            mime_type, _ = mimetypes.guess_type(str(file_path))
            suffix = file_path.suffix.lower()
            if suffix == ".xlsx":
                mime_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            elif suffix == ".svg":
                mime_type = "image/svg+xml"
            elif suffix == ".css":
                mime_type = "text/css; charset=utf-8"
            elif suffix == ".js":
                mime_type = "application/javascript; charset=utf-8"
            self.send_response(HTTPStatus.OK)
            self.send_header("Content-Type", mime_type or "application/octet-stream")
            self.send_header("Content-Length", str(len(data)))
            if download_name:
                self.send_header("Content-Disposition", f'attachment; filename="{download_name}"')
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            self.wfile.write(data)

        def _read_json_body(self) -> dict[str, Any]:
            length = int(self.headers.get("Content-Length", "0") or "0")
            if length == 0:
                return {}
            raw = self.rfile.read(length).decode("utf-8")
            return json.loads(raw) if raw.strip() else {}

        def _extract_token(self) -> str | None:
            header_token = self.headers.get("X-Auth-Token")
            if header_token:
                return header_token.strip()
            qs = parse_qs(urlparse(self.path).query)
            if "token" in qs and qs["token"]:
                return qs["token"][0].strip()
            cookie_hdr = self.headers.get("Cookie", "")
            if cookie_hdr:
                cookie = SimpleCookie()
                cookie.load(cookie_hdr)
                if SESSION_COOKIE in cookie:
                    return cookie[SESSION_COOKIE].value
            return None

        def _require_auth(self) -> dict[str, Any] | None:
            sess = service.get_session(self._extract_token())
            if not sess:
                self._send_json(HTTPStatus.UNAUTHORIZED, {"error": "Authentication required. Please log in."})
                return None
            return sess

        def _require_owner(self) -> dict[str, Any] | None:
            sess = self._require_auth()
            if not sess:
                return None
            if sess["role"] not in ("owner", "admin"):
                self._send_json(HTTPStatus.FORBIDDEN, {"error": "Owner or Admin permission required for this action."})
                return None
            return sess

        def _scoped_state_for_session(self, sess: dict[str, Any], action_message: str | None = None) -> dict[str, Any]:
            if sess["role"] == "admin":
                data = service.get_admin_dashboard()
            elif sess["role"] == "owner":
                data = service.get_dashboard()
                data["role"] = "owner"
            else:
                data = service.get_student_portal(int(sess["student_id"]))
            if action_message:
                data["action_message"] = action_message
            return data

        def do_GET(self) -> None:  # noqa: N802
            parsed = urlparse(self.path)
            path = parsed.path

            try:
                if path == "/health":
                    self._send_json(HTTPStatus.OK, {"status": "ok", "service": "hostelsync"})
                    return

                if path == "/api/students/import/template":
                    if not self._require_owner():
                        return
                    xlsx_bytes = build_import_template_xlsx()
                    self.send_response(HTTPStatus.OK)
                    self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                    self.send_header("Content-Disposition", 'attachment; filename="hostelsync_import_template.xlsx"')
                    self.send_header("Content-Length", str(len(xlsx_bytes)))
                    self.end_headers()
                    self.wfile.write(xlsx_bytes)
                    return

                if path == "/api/rooms/history":
                    if not self._require_owner():
                        return
                    qs = parse_qs(parsed.query)
                    rid = int(qs["room_id"][0]) if "room_id" in qs and qs["room_id"] else None
                    self._send_json(HTTPStatus.OK, {"history": service.get_room_history(rid)})
                    return

                if path == "/api/auth/demo-accounts":
                    self._send_json(HTTPStatus.OK, service.get_demo_accounts())
                    return
                if path == "/api/auth/me":
                    sess = service.get_session(self._extract_token())
                    if not sess:
                        self._send_json(HTTPStatus.OK, {"authenticated": False})
                    else:
                        self._send_json(HTTPStatus.OK, {"authenticated": True, "user": sess})
                    return

                if path == "/api/dashboard":
                    sess = self._require_auth()
                    if not sess:
                        return
                    self._send_json(HTTPStatus.OK, self._scoped_state_for_session(sess))
                    return

                if path == "/api/qr":
                    qs = parse_qs(parsed.query)
                    qr_data = qs.get("data", [""])[0]
                    if not qr_data:
                        self._send_json(HTTPStatus.BAD_REQUEST, {"error": "Missing QR data"})
                        return
                    svg_bytes = generate_qr_svg(qr_data).encode("utf-8")
                    self.send_response(HTTPStatus.OK)
                    self.send_header("Content-Type", "image/svg+xml; charset=utf-8")
                    self.send_header("Content-Length", str(len(svg_bytes)))
                    self.send_header("Cache-Control", "no-store")
                    self.end_headers()
                    self.wfile.write(svg_bytes)
                    return

                m_receipt = re.fullmatch(r"/api/transactions/(\d+)/receipt", path)
                if m_receipt:
                    sess = self._require_auth()
                    if not sess:
                        return
                    html_bytes = service.get_receipt_html(int(m_receipt.group(1))).encode("utf-8")
                    self.send_response(HTTPStatus.OK)
                    self.send_header("Content-Type", "text/html; charset=utf-8")
                    self.send_header("Content-Length", str(len(html_bytes)))
                    self.end_headers()
                    self.wfile.write(html_bytes)
                    return

                if path == "/api/excel/preview":
                    if not self._require_owner():
                        return
                    self._send_json(HTTPStatus.OK, service.get_excel_preview())
                    return
                if path == "/api/excel/download":
                    if not self._require_owner():
                        return
                    service.sync_excel()
                    self._send_file(service.excel_path, download_name="hostel_payments.xlsx")
                    return

                # Serve static frontend files
                rel = "index.html" if path in ("/", "") else path.lstrip("/")
                target = (FRONTEND_DIR / rel).resolve()
                if not str(target).startswith(str(FRONTEND_DIR.resolve())):
                    self._send_json(HTTPStatus.FORBIDDEN, {"error": "Forbidden"})
                    return
                self._send_file(target)
            except Exception as exc:
                self._send_json(HTTPStatus.INTERNAL_SERVER_ERROR, {"error": str(exc)})

        def do_POST(self) -> None:  # noqa: N802
            parsed = urlparse(self.path)
            path = parsed.path

            try:
                body = self._read_json_body()

                if path == "/api/auth/login":
                    res = service.authenticate(
                        role=str(body.get("role", "")),
                        identifier=str(body.get("identifier", "")),
                        password=str(body.get("password", "")),
                        full_name=str(body.get("full_name", "")),
                        hostel_code=str(body.get("hostel_code", "")),
                    )
                    if res.get("status") == "authenticated":
                        cookie_val = f"{SESSION_COOKIE}={res['token']}; Path=/; HttpOnly; SameSite=Lax"
                        self._send_json(HTTPStatus.OK, res, extra_headers={"Set-Cookie": cookie_val})
                    else:
                        self._send_json(HTTPStatus.ACCEPTED, res)
                    return

                if path == "/api/auth/register-owner":
                    res = service.register_owner(
                        hostel_name=str(body.get("hostel_name", "")),
                        owner_name=str(body.get("owner_name", "")),
                        owner_email=str(body.get("owner_email", "")),
                        owner_phone=str(body.get("owner_phone", "")),
                        owner_username=str(body.get("owner_username", "")),
                        password=str(body.get("password", "")),
                        hostel_code=str(body.get("hostel_code", "")),
                    )
                    cookie_val = f"{SESSION_COOKIE}={res['token']}; Path=/; HttpOnly; SameSite=Lax"
                    self._send_json(HTTPStatus.OK, res, extra_headers={"Set-Cookie": cookie_val})
                    return

                if path == "/api/auth/register":
                    res = service.register_student(
                        full_name=str(body.get("full_name", "")),
                        phone=str(body.get("phone", "")),
                        password=str(body.get("password", "")),
                        course_or_work=str(body.get("course_or_work", "")),
                        hostel_code=str(body.get("hostel_code", "")),
                    )
                    self._send_json(HTTPStatus.ACCEPTED, res)
                    return

                if path == "/api/auth/logout":
                    service.logout(self._extract_token())
                    clear_cookie = f"{SESSION_COOKIE}=; Path=/; HttpOnly; Max-Age=0; SameSite=Lax"
                    self._send_json(HTTPStatus.OK, {"ok": True}, extra_headers={"Set-Cookie": clear_cookie})
                    return

                if path == "/api/students/import/preview":
                    if not self._require_owner():
                        return
                    self._send_json(
                        HTTPStatus.OK,
                        service.preview_bulk_import(
                            str(body.get("file_name", "")),
                            str(body.get("content_b64", "")),
                        ),
                    )
                    return

                if path == "/api/students/import/confirm":
                    if not self._require_owner():
                        return
                    self._send_json(
                        HTTPStatus.CREATED,
                        service.confirm_bulk_import(
                            list(body.get("valid_rows", [])),
                            str(body.get("file_name", "bulk_import")),
                        ),
                    )
                    return

                if path == "/api/students/import/error-report":
                    if not self._require_owner():
                        return
                    csv_bytes = build_error_report_csv(list(body.get("error_rows", [])))
                    self.send_response(HTTPStatus.OK)
                    self.send_header("Content-Type", "text/csv; charset=utf-8")
                    self.send_header("Content-Disposition", 'attachment; filename="import_error_report.csv"')
                    self.send_header("Content-Length", str(len(csv_bytes)))
                    self.end_headers()
                    self.wfile.write(csv_bytes)
                    return

                m_transfer = re.fullmatch(r"/api/students/(\d+)/transfer", path)
                if m_transfer:
                    if not self._require_owner():
                        return
                    self._send_json(
                        HTTPStatus.OK,
                        service.transfer_student_bed(
                            int(m_transfer.group(1)),
                            int(body["room_id"]),
                            str(body.get("bed_label", "")),
                            str(body.get("reason", "Bed Transfer")),
                        ),
                    )
                    return

                if path == "/api/rooms":
                    if not self._require_owner():
                        return
                    self._send_json(HTTPStatus.CREATED, service.add_room(body))
                    return

                if path == "/api/students":
                    if not self._require_owner():
                        return
                    self._send_json(HTTPStatus.CREATED, service.add_student(body))
                    return

                if path == "/api/excel/sync":
                    if not self._require_owner():
                        return
                    service.sync_excel()
                    dash = service.get_dashboard()
                    dash["action_message"] = "Excel workbook synced successfully."
                    self._send_json(HTTPStatus.OK, dash)
                    return

                if path == "/api/reminders/process-all":
                    if not self._require_owner():
                        return
                    self._send_json(HTTPStatus.OK, service.process_all_pending_reminders())
                    return

                if path == "/api/payments/submit":
                    sess = self._require_auth()
                    if not sess:
                        return
                    sid = int(sess["student_id"]) if sess["role"] == "student" else int(body["student_id"])
                    res = service.submit_student_payment(
                        sid,
                        payment_method=str(body.get("payment_method", "UPI")),
                        reference_id=str(body.get("reference_id", "")),
                        amount=float(body["amount"]) if body.get("amount") not in (None, "") else None,
                    )
                    res["action_message"] = "Payment submitted! Waiting for Owner confirmation (24-hour window)."
                    self._send_json(HTTPStatus.CREATED, res)
                    return

                m_tx_confirm = re.fullmatch(r"/api/transactions/(\d+)/confirm", path)
                if m_tx_confirm:
                    if not self._require_owner():
                        return
                    self._send_json(HTTPStatus.OK, service.confirm_transaction(int(m_tx_confirm.group(1))))
                    return

                m_tx_reject = re.fullmatch(r"/api/transactions/(\d+)/reject", path)
                if m_tx_reject:
                    if not self._require_owner():
                        return
                    self._send_json(
                        HTTPStatus.OK,
                        service.reject_transaction(int(m_tx_reject.group(1)), str(body.get("reason", ""))),
                    )
                    return

                m_admin_toggle = re.fullmatch(r"/api/admin/hostels/(\d+)/toggle", path)
                if m_admin_toggle:
                    sess = self._require_auth()
                    if not sess or sess["role"] != "admin":
                        if sess:
                            self._send_json(HTTPStatus.FORBIDDEN, {"error": "Admin permission required."})
                        return
                    self._send_json(HTTPStatus.OK, service.admin_toggle_hostel(int(m_admin_toggle.group(1)), bool(body.get("is_active", True))))
                    return

                if path == "/api/expenses":
                    if not self._require_owner():
                        return
                    self._send_json(HTTPStatus.CREATED, service.add_expense(str(body.get("category", "Other")), float(body.get("amount", 0)), str(body.get("description", "")), str(body.get("expense_date", ""))))
                    return

                if path == "/api/leaves":
                    sess = self._require_auth()
                    if not sess:
                        return
                    sid = int(sess["student_id"]) if sess["role"] == "student" else int(body["student_id"])
                    self._send_json(HTTPStatus.CREATED, service.submit_leave(sid, str(body.get("reason", "")), str(body.get("from_date", "")), str(body.get("expected_return_date", ""))))
                    return

                m_leave = re.fullmatch(r"/api/leaves/(\d+)/decide", path)
                if m_leave:
                    if not self._require_owner():
                        return
                    self._send_json(HTTPStatus.OK, service.decide_leave(int(m_leave.group(1)), bool(body.get("approved", True))))
                    return

                if path == "/api/complaints":
                    sess = self._require_auth()
                    if not sess:
                        return
                    sid = int(sess["student_id"]) if sess["role"] == "student" else int(body["student_id"])
                    self._send_json(HTTPStatus.CREATED, service.submit_complaint(sid, str(body.get("category", "Other")), str(body.get("description", ""))))
                    return

                m_comp = re.fullmatch(r"/api/complaints/(\d+)/update", path)
                if m_comp:
                    if not self._require_owner():
                        return
                    self._send_json(HTTPStatus.OK, service.update_complaint(int(m_comp.group(1)), str(body.get("status", "resolved")), str(body.get("assigned_staff", "")), str(body.get("resolution_note", ""))))
                    return

                if path == "/api/visitors":
                    if not self._require_owner():
                        return
                    self._send_json(HTTPStatus.CREATED, service.add_visitor(str(body.get("visitor_name", "")), str(body.get("visitor_phone", "")), int(body["student_id"]), str(body.get("purpose", ""))))
                    return

                m_vis = re.fullmatch(r"/api/visitors/(\d+)/exit", path)
                if m_vis:
                    if not self._require_owner():
                        return
                    self._send_json(HTTPStatus.OK, service.mark_visitor_exit(int(m_vis.group(1))))
                    return

                if path == "/api/mess":
                    if not self._require_owner():
                        return
                    self._send_json(HTTPStatus.OK, service.update_mess_menu(str(body.get("day_of_week", "Monday")), str(body.get("breakfast", "")), str(body.get("lunch", "")), str(body.get("dinner", ""))))
                    return

                if path == "/api/subscription":
                    if not self._require_owner():
                        return
                    self._send_json(HTTPStatus.OK, service.update_subscription(str(body.get("plan", "Basic")), str(body.get("billing_cycle", "monthly"))))
                    return

                if path == "/api/settings":
                    if not self._require_owner():
                        return
                    self._send_json(HTTPStatus.OK, service.update_owner_settings(body))
                    return

                m_presence = re.fullmatch(r"/api/students/(\d+)/presence", path)
                if m_presence:
                    sess = self._require_auth()
                    if not sess:
                        return
                    sid = int(m_presence.group(1))
                    if sess["role"] != "owner" and sess["student_id"] != sid:
                        self._send_json(HTTPStatus.FORBIDDEN, {"error": "You can only update your own hostel status."})
                        return
                    res = service.toggle_hostel_presence(
                        sid,
                        body.get("in_hostel"),
                        body.get("note"),
                        actor_role=sess["role"],
                        actor_name=sess["display_name"],
                    )
                    self._send_json(HTTPStatus.OK, self._scoped_state_for_session(sess, res.get("action_message")))
                    return

                m_payment = re.fullmatch(r"/api/students/(\d+)/payment", path)
                if m_payment:
                    sess = self._require_auth()
                    if not sess:
                        return
                    sid = int(m_payment.group(1))
                    payment_done = bool(body.get("payment_done", True))
                    if sess["role"] != "owner":
                        if sess["student_id"] != sid:
                            self._send_json(HTTPStatus.FORBIDDEN, {"error": "You can only pay your own fee."})
                            return
                        if not payment_done:
                            self._send_json(HTTPStatus.FORBIDDEN, {"error": "Only the owner can mark a payment pending."})
                            return
                    payment_method = str(body.get("payment_method", "UPI"))
                    send_rem = bool(body.get("send_reminder_if_pending", True))
                    res = service.update_payment_status(
                        sid,
                        payment_done,
                        payment_method,
                        send_rem,
                        actor_role=sess["role"],
                        actor_name=sess["display_name"],
                    )
                    self._send_json(HTTPStatus.OK, self._scoped_state_for_session(sess, res.get("action_message")))
                    return

                m_remind = re.fullmatch(r"/api/students/(\d+)/remind", path)
                if m_remind:
                    if not self._require_owner():
                        return
                    sid = int(m_remind.group(1))
                    reminder = service.send_owner_reminder(sid)
                    dash = service.get_dashboard()
                    dash["action_message"] = f"Reminder sent to owner for {reminder['student_name']}."
                    self._send_json(HTTPStatus.OK, dash)
                    return

                m_approval = re.fullmatch(r"/api/students/(\d+)/login-approval", path)
                if m_approval:
                    if not self._require_owner():
                        return
                    sid = int(m_approval.group(1))
                    approved = bool(body.get("approved", True))
                    self._send_json(HTTPStatus.OK, service.set_student_login_approval(sid, approved))
                    return

                m_req_app = re.fullmatch(r"/api/login-requests/(\d+)/approve", path)
                if m_req_app:
                    if not self._require_owner():
                        return
                    rid = int(m_req_app.group(1))
                    room_id = int(body["room_id"]) if body.get("room_id") not in (None, "") else None
                    bed_label = str(body.get("bed_label", ""))
                    fee = float(body["fee_amount"]) if body.get("fee_amount") not in (None, "") else None
                    self._send_json(HTTPStatus.OK, service.approve_login_request(rid, room_id, bed_label, fee))
                    return

                m_req_rej = re.fullmatch(r"/api/login-requests/(\d+)/reject", path)
                if m_req_rej:
                    if not self._require_owner():
                        return
                    rid = int(m_req_rej.group(1))
                    self._send_json(HTTPStatus.OK, service.reject_login_request(rid))
                    return

                self._send_json(HTTPStatus.NOT_FOUND, {"error": f"Unknown endpoint: {path}"})
            except ValueError as exc:
                self._send_json(HTTPStatus.BAD_REQUEST, {"error": str(exc)})
            except Exception as exc:
                self._send_json(HTTPStatus.INTERNAL_SERVER_ERROR, {"error": str(exc)})

        def do_PUT(self) -> None:  # noqa: N802
            parsed = urlparse(self.path)
            path = parsed.path
            try:
                if not self._require_owner():
                    return
                body = self._read_json_body()

                m_admin_del = re.fullmatch(r"/api/admin/hostels/(\d+)", path)
                if m_admin_del:
                    if sess := self._require_auth():
                        if sess["role"] != "admin":
                            self._send_json(HTTPStatus.FORBIDDEN, {"error": "Admin permission required."})
                            return
                        self._send_json(HTTPStatus.OK, service.admin_delete_hostel(int(m_admin_del.group(1))))
                    return

                m_room = re.fullmatch(r"/api/rooms/(\d+)", path)
                if m_room:
                    self._send_json(HTTPStatus.OK, service.update_room(int(m_room.group(1)), body))
                    return

                m_student = re.fullmatch(r"/api/students/(\d+)", path)
                if m_student:
                    self._send_json(HTTPStatus.OK, service.update_student(int(m_student.group(1)), body))
                    return

                self._send_json(HTTPStatus.NOT_FOUND, {"error": f"Unknown endpoint: {path}"})
            except ValueError as exc:
                self._send_json(HTTPStatus.BAD_REQUEST, {"error": str(exc)})
            except Exception as exc:
                self._send_json(HTTPStatus.INTERNAL_SERVER_ERROR, {"error": str(exc)})

        def do_DELETE(self) -> None:  # noqa: N802
            parsed = urlparse(self.path)
            path = parsed.path
            try:
                if not self._require_owner():
                    return

                m_admin_del = re.fullmatch(r"/api/admin/hostels/(\d+)", path)
                if m_admin_del:
                    if sess := self._require_auth():
                        if sess["role"] != "admin":
                            self._send_json(HTTPStatus.FORBIDDEN, {"error": "Admin permission required."})
                            return
                        self._send_json(HTTPStatus.OK, service.admin_delete_hostel(int(m_admin_del.group(1))))
                    return

                m_room = re.fullmatch(r"/api/rooms/(\d+)", path)
                if m_room:
                    self._send_json(HTTPStatus.OK, service.delete_room(int(m_room.group(1))))
                    return

                m_del = re.fullmatch(r"/api/students/(\d+)", path)
                if m_del:
                    sid = int(m_del.group(1))
                    self._send_json(HTTPStatus.OK, service.delete_student(sid))
                    return
                self._send_json(HTTPStatus.NOT_FOUND, {"error": f"Unknown endpoint: {path}"})
            except ValueError as exc:
                self._send_json(HTTPStatus.BAD_REQUEST, {"error": str(exc)})
            except Exception as exc:
                self._send_json(HTTPStatus.INTERNAL_SERVER_ERROR, {"error": str(exc)})

    return HostelRequestHandler


def run_server(host: str = "127.0.0.1", port: int = 8080) -> None:
    service = HostelService()
    handler = create_handler(service)
    httpd = ThreadingHTTPServer((host, port), handler)
    print(f"Hostel Demo App running at http://{host}:{port}")
    print(f"Excel workbook location: {service.excel_path}")
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\nShutting down Hostel Demo App.")
    finally:
        httpd.server_close()


if __name__ == "__main__":
    port = int(os.environ.get("PORT", "8080"))
    run_server(port=port)
