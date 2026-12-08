LEMLIST WEEKLY KPIs
===================

WHAT IT DOES
Pulls last week's numbers for every RUNNING lemlist campaign and writes one
Excel file in the same layout as "Nov 22-28 2026 Lemlist stats.xlsx":
campaigns down the left, Sent / Open / Clicks / Bounces / Opt Outs / Replies
across the top, and a Total row. It also saves a PNG picture of the table,
so you can drop it straight into Slack for Courtney instead of screenshotting.

The columns are the counts from each campaign's Performance tab in lemlist:
  Sent = Delivered   Open = Opened   Clicks = Clicked
  Bounces = Bounced  Opt Outs = Unsubscribed   Replies = Replied

THE WEEK
Weeks run Sunday to Saturday and never include the current week.
Run on Monday Dec 7 2026 -> Sun Nov 29 to Sat Dec 5 2026.
The window has a dropdown if you need an older week.

SETUP (once)
1. Install Python from python.org (tick "Add Python to PATH").
2. Unzip this folder anywhere, e.g. Documents\Lemlist KPIs.
3. If there is no config.txt, copy config.example.txt and rename the copy
   to config.txt. Open config.txt and paste your lemlist API key after LEMLIST_API_KEY=
   (same key as the dashboard: lemlist > Settings > Integrations > API).
4. Double-click run_kpis.bat. The first run installs what it needs.

EACH MONDAY
Double-click run_kpis.bat, then either:
  * "All KPIs (Pro + Aca)"  - every running campaign. The Excel has a Pro
                              table and an Academic table on one sheet.
  * "Choose my own campaigns" - tick the ones you want (each group has a
                              "select all" box), then "Run KPIs for ticked campaigns".
The file opens automatically. It is saved to Desktop\Lemlist KPIs
(or OUTPUT_FOLDER in config.txt) as e.g. "Nov 29-Dec 5 2026 Lemlist stats.xlsx".

PRO vs ACADEMIC
Decided by the lemlist folder: Pro - Year end / Pro - General (and their
rep sub-folders) = Pro; Aca- Year end / Aca - General (Shaan, Kendal,
Nicolas) = Academic. A campaign in no folder counts as Academic if its name
says "Aca", otherwise Pro. New folders can be added in config.txt.

FULLY AUTOMATIC (optional)
Windows Task Scheduler > Create Basic Task > Weekly, Monday 8:00 >
Start a program: run_kpis.bat   Arguments: --all
That writes the file with no window. Older week: --all --week 2026-11-22
(the date is the Sunday the week starts).

IF SOMETHING LOOKS OFF
* "lemlist refused the API key": check the key in config.txt.
* A campaign is missing: only campaigns with status Running are included.
  A campaign paused or ended during the week won't appear.
* If the Excel file is open when you run it again, a copy with the time in
  its name is saved instead.
