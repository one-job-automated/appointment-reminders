# Free Appointment Reminders (Google Calendar + Apps Script)

From the One Job Automated video **"This Free Automation Sent 32 Reminders With Zero Mistakes"**.

Sends an email reminder 24 hours before each appointment, plus a short nudge 2 hours before. Each appointment is reminded only once per step. If an appointment moves, the client gets one updated reminder. Appointments without an email address go on a call list.

## Setup (about 10 minutes)
1. In Google Calendar, create a new calendar named **OJA Test**.
2. Open [script.google.com](https://script.google.com), start a **New project**, and paste in `Code.gs`.
3. Choose `setup` and click **Run**, then allow calendar and email access.
4. Done. It runs every hour by itself. At the end, run `summary` to see your numbers.

`setup()` creates 20 test appointments that send to your own address (`you+oja1@…`). Test with these first, before you use it on real clients.

## Before going live
- Put the client's email in the event description, or add them as a guest.
- Change `CALENDAR_NAME`, `BUSINESS_NAME` and `ADDRESS` at the top of the file.
- Add quiet hours if you don't want messages going out at night.
- Delete the test calendar and the triggers when you're done testing.

License: MIT. Use it, change it, share it.
