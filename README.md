# HostelSync — Hostel Management Demo Application

A self-contained demo web application for managing hostel rooms (default 6 beds, customizable per room), beds, student hostel presence, Excel payment syncing, owner payment reminders, and separate Owner & Student (mobile-number) logins.

## Features
- **Separate Owner & Student Logins**:
  - **Hostel Owner Login** (`owner` / `owner123`, or owner mobile `+91-9876543210`): Full permission to add/edit/delete rooms (including number of beds), add new students, edit any existing student, remove students, accept/reject student mobile logins, preview/download Excel, and manage reminders.
  - **Student / User Mobile Login**: Students log in using their **Mobile Number** (e.g. `9811100001`, password `student123`). Only the **Hostel Owner** can accept a student's mobile login request.
- **Rooms & Beds Tracking**: Default 6-bed room setup with full control for the owner to set any number of beds per room.
- **Student Presence Status**: Track whether each student is **In Hostel** or **Not in Hostel**.
- **Automated Payment Workflow**:
  - **Payment Done**: Automatically updates `data/hostel_payments.xlsx` (`Paid_Records`, `All_Students`, and `Room_Occupancy_Summary`).
  - **Payment Pending**: Automatically sends and logs a **Reminder to the Owner**.

## How to Run
```powershell
cd C:\Users\eshwa\.gemini\antigravity\scratch\hostel-demo
python run.py
```
Then open `http://127.0.0.1:8080` in your browser.
