"""Unit tests for HostelService: rooms (6-bed default), signup/login, activity monitor, Excel sync, and reminders."""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

from backend.hostel_service import HostelService


class HostelServiceTests(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory()
        tmp_path = Path(self.tmp.name)
        self.service = HostelService(
            db_path=tmp_path / "hostel.db",
            excel_path=tmp_path / "hostel_payments.xlsx",
        )

    def tearDown(self) -> None:
        self.tmp.cleanup()

    def test_seed_metrics_includes_six_bed_default_room(self) -> None:
        dash = self.service.get_dashboard()
        s = dash["summary"]
        self.assertEqual(s["total_rooms"], 6)
        self.assertEqual(s["total_beds"], 22)
        self.assertEqual(s["occupied_beds"], 12)
        self.assertEqual(s["available_beds"], 10)
        self.assertEqual(dash["rooms"][0]["room_number"], "101")
        self.assertEqual(dash["rooms"][0]["total_beds"], 6)
        self.assertEqual(dash["owner_settings"]["hostel_name"], "hostel defalut name")
        self.assertEqual(dash["owner_settings"]["hostel_code"], "HOSTEL01")
        self.assertTrue(Path(s["excel_path"]).exists())

    def test_add_edit_and_delete_room(self) -> None:
        dash = self.service.add_room({"room_number": "301", "floor": "Floor 3", "monthly_rent": 5500})
        self.assertEqual(dash["summary"]["total_rooms"], 7)
        self.assertEqual(dash["summary"]["total_beds"], 28)
        new_room = next(r for r in dash["rooms"] if r["room_number"] == "301")
        self.assertEqual(new_room["total_beds"], 6)

        dash2 = self.service.update_room(
            new_room["id"],
            {"room_number": "301A", "floor": "Floor 3", "total_beds": 10, "monthly_rent": 5000, "room_type": "10-Bed Hall"},
        )
        edited = next(r for r in dash2["rooms"] if r["id"] == new_room["id"])
        self.assertEqual(edited["room_number"], "301A")
        self.assertEqual(edited["total_beds"], 10)

        dash3 = self.service.delete_room(new_room["id"])
        self.assertEqual(dash3["summary"]["total_rooms"], 6)

    def test_add_edit_remove_student_and_excel_sync(self) -> None:
        rooms = self.service.get_dashboard()["rooms"]
        room_with_space = next(r for r in rooms if r["available_beds"] > 0)

        before_rem = self.service.get_dashboard()["summary"]["reminders_sent_count"]
        dash_pending = self.service.add_student(
            {
                "full_name": "Kiran Test",
                "phone": "+91-9999988888",
                "room_id": room_with_space["id"],
                "in_hostel": True,
                "fee_amount": 6000,
                "payment_done": False,
            }
        )
        self.assertEqual(dash_pending["summary"]["reminders_sent_count"], before_rem + 1)

        kiran = next(st for st in dash_pending["students"] if st["full_name"] == "Kiran Test")
        dash_edited = self.service.update_student(
            kiran["id"],
            {
                "full_name": "Kiran Kumar",
                "phone": "9999977777",
                "room_id": room_with_space["id"],
                "bed_label": kiran["bed_label"],
                "in_hostel": False,
                "hostel_status_note": "On Leave",
                "fee_amount": 6500,
                "payment_done": True,
                "payment_method": "UPI",
            },
        )
        updated_st = next(st for st in dash_edited["students"] if st["id"] == kiran["id"])
        self.assertEqual(updated_st["full_name"], "Kiran Kumar")
        self.assertTrue(updated_st["payment_done"])

        wb = load_workbook(self.service.excel_path, data_only=True)
        try:
            paid_names = [row[1] for row in wb["Paid_Records"].iter_rows(min_row=2, values_only=True)]
        finally:
            wb.close()
        self.assertIn("Kiran Kumar", paid_names)

        # Owner removes student and frees bed
        dash_removed = self.service.delete_student(kiran["id"])
        self.assertFalse(any(st["id"] == kiran["id"] for st in dash_removed["students"]))

    def test_signup_mobile_login_owner_acceptance_and_activity_monitor(self) -> None:
        # Owner logs in
        owner_auth = self.service.authenticate("owner", "owner", "owner123")
        self.assertEqual(owner_auth["status"], "authenticated")

        # Wrong hostel code is rejected
        with self.assertRaises(ValueError):
            self.service.authenticate("student", "9811100001", "student123", hostel_code="WRONGCODE")

        # Approved student logs in with Hostel Code + mobile number
        ok_auth = self.service.authenticate("student", "9811100001", "student123", hostel_code="HOSTEL01")
        self.assertEqual(ok_auth["status"], "authenticated")
        portal = self.service.get_student_portal(ok_auth["student_id"])
        self.assertEqual(portal["me"]["room_number"], "101")
        self.assertTrue(portal["me"]["in_hostel"])
        self.assertEqual(portal["me"]["next_due_date"], "2026-11-05")
        self.assertEqual(portal["me"]["paid_amount"], 5000.0)
        self.assertNotIn("students", portal)

        # Student updates status & signs out -> monitored in activity_logs
        self.service.toggle_hostel_presence(ok_auth["student_id"], False, "Out", actor_role="student", actor_name="Aarav Patel")
        self.service.logout(ok_auth["token"])

        # New student signs up with custom password + Hostel Code -> pending owner acceptance
        reg = self.service.register_student("Priya SignUp", "+91-9123456789", "priyapass", "B.Tech", hostel_code="HOSTEL01")
        self.assertEqual(reg["status"], "pending_approval")

        dash = self.service.get_dashboard()
        priya_req = next(r for r in dash["login_requests"] if r["student_name"] == "Priya SignUp" and r["status"] == "pending")
        room_101 = next(r for r in dash["rooms"] if r["room_number"] == "101")
        self.service.approve_login_request(priya_req["id"], room_id=room_101["id"])

        # Priya can now log in with her chosen password + Hostel Code
        priya_auth = self.service.authenticate("student", "9123456789", "priyapass", hostel_code="HOSTEL01")
        self.assertEqual(priya_auth["status"], "authenticated")
        self.assertEqual(priya_auth["display_name"], "Priya SignUp")

        actions = [a["action"] for a in self.service.get_dashboard()["activity_logs"]]
        self.assertIn("New Student Sign-Up", actions)
        self.assertIn("New Student Accepted", actions)
        self.assertIn("Student Sign In", actions)
        self.assertIn("Student Sign Out", actions)
        self.assertIn("Status: Not in Hostel", actions)

    def test_student_upi_submission_24h_owner_confirmation_and_dual_mails(self) -> None:
        from backend.qr_svg import generate_qr_svg

        # Siddharth (unpaid student) logs in and sees owner UPI QR + bank details
        s_auth = self.service.authenticate("student", "9811100004", "student123", hostel_code="HOSTEL01")
        self.assertEqual(s_auth["status"], "authenticated")
        portal = self.service.get_student_portal(s_auth["student_id"])
        self.assertIn("upi://pay?", portal["owner_payment_details"]["upi_uri"])
        self.assertTrue(generate_qr_svg(portal["owner_payment_details"]["upi_uri"]).startswith("<svg"))

        # Student submits payment -> awaiting_confirmation with 24h deadline
        portal_after = self.service.submit_student_payment(s_auth["student_id"], "UPI", "UTR99887766")
        tx = portal_after["pending_confirmation_tx"]
        self.assertIsNotNone(tx)
        self.assertEqual(tx["status"], "awaiting_confirmation")
        self.assertEqual(tx["reference_id"], "UTR99887766")

        # Owner sees transaction & confirms receipt -> Excel updated + mails sent to Student & Owner
        dash_before = self.service.get_dashboard()
        self.assertEqual(dash_before["summary"]["pending_tx_count"], 1)
        dash_after = self.service.confirm_transaction(tx["id"])
        self.assertEqual(dash_after["summary"]["pending_tx_count"], 0)
        self.assertEqual(len(dash_after["mail_outbox"]), 2)

        student_mail = next(m for m in dash_after["mail_outbox"] if m["recipient_role"] == "student")
        owner_mail = next(m for m in dash_after["mail_outbox"] if m["recipient_role"] == "owner")
        self.assertIn("Payment Date & Time:", student_mail["body"])
        self.assertIn("Next Payment Date & Time:", student_mail["body"])
        self.assertIn("Siddharth Rao", owner_mail["body"])
        self.assertIn("Room Number: 102", owner_mail["body"])
        self.assertIn("Next Payment Date:", owner_mail["body"])


if __name__ == "__main__":
    unittest.main()
