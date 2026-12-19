# System Blue Solutions · Check-In

Selfie check-in for System Blue Solutions staff, with an admin side.

**Employees** sign in with their email (they get a 6-digit code), then can:
- Shift In, Start/End Break and Shift Out, each with a selfie, time and location
- File leave and cancel pending requests
- See their attendance status (present, late, absent, on leave) and whether each log was approved

**Admins** can edit everything:
- Team Today: who is working, on break, out, absent or on leave
- Attendance Logs: approve or reject logs, add missing logs, edit or delete any log
- Attendance Summary: a day-by-day grid per employee, with CSV download
- Leave Requests: approve, reject, edit, add or delete leave
- Employees: add people, set their ID, sign-in email, schedule, rest days, time zone and access (Employee, Admin or Inactive)

## How it works
- `index.html` is the page, served by GitHub Pages.
- `backend/Code.gs` is a Google Apps Script that stores everything in a Google Sheet owned by the admin (**SBS Check-In Data**) and saves selfies to a private Drive folder (**SBS Check-In Photos**). Employees never get access to the Sheet or the photos; the script checks every request.
- Whoever runs `setup()` becomes the admin. More admins can be added by setting their Access to Admin on the Employees page.

## Setup
1. Go to script.google.com → New project, paste `backend/Code.gs`, save.
2. Run `setup()` and allow the permissions.
3. Deploy → New deployment → Web app. Execute as: **Me**. Who has access: **Anyone**. Copy the URL.
4. Put that URL in `API_URL` near the top of the script in `index.html`, and commit.

When you change `Code.gs` later: Deploy → Manage deployments → Edit → Version: New version → Deploy (the URL stays the same).
