# Shift Management Calendar

[日本語](README.ja.md) | [한국어](README.ko.md) | **English**

A web app for part-time staff to submit their monthly shifts, built with Google Apps Script on top of a Google Spreadsheet.
I built it at my workplace to replace a shared spreadsheet that everyone edited directly. Company-specific IDs, URLs and logos have been removed from this repository.

![Calendar](docs/screenshots/calendar.png)

## Why I built it

The old process was a single shared spreadsheet. Problems I saw:

* Several people editing at the same time overwrote each other's input
* Managers could not easily see who was working on a given day
* People forgot the monthly deadline (the 25th) and someone had to remind them by hand

## Features

| Feature | Description |
|:---:|:---|
| Year calendar input | Pick your name, tap a date, choose a symbol (○ work, × unavailable, 欠 absent, 遅 late, 追 extra day, 有 paid leave). Saved instantly |
| Memo per day | Free text such as "13:00 ~ 18:00", shown as a dot on the calendar and next to the name in the by-date view |
| Bulk input | Fill a whole month by weekday in one action, or clear a month |
| By-date view | Monthly grid with headcounts, and a side panel listing who works, who is off and who has not entered yet |
| List view (admins) | Monthly table of all staff and a yearly summary |
| Admin tab | Add, edit and archive staff, company holidays, admin list with display names |
| Excel download | Your own year, or everyone's year for admins (SheetJS) |
| Slack reminder | On the last weekday before the 25th, staff who have not entered next month get a Slack DM, and admins get a list |
| Who is online | Shows who currently has the page open, refreshed every 20 seconds |
| Dark mode | Remembered per browser |

![By date](docs/screenshots/by-date.png)

## Tech stack

* Google Apps Script (V8 runtime, JavaScript)
* HtmlService web app with `google.script.run` for client and server calls
* Google Spreadsheet as the data store (a hidden sheet)
* Cell level writes and LockService for safe concurrent input, CacheService for the online list
* PropertiesService for settings (admins, Slack emails, webhook URL)
* Slack Workflow Builder webhook trigger for direct messages
* SheetJS for .xlsx export

## How it works

```
Browser (Index.html)
   │  google.script.run
   ▼
Apps Script (Code.gs)  ── runs as the deploying user
   │
   ├─ _内部データ sheet   row = person, column = date, cell note = memo
   ├─ _会社休日 sheet     company holidays
   ├─ Script properties  ADMINS, ADMIN_NAMES, EMAILS, SLACK_HOOK, NOTIFY_MODE
   └─ Time trigger       dailyNotify at 10:00 → Slack webhook → DM
```

Design points:

1. **Concurrent input.** Each save writes only the cells it changed, instead of rewriting the sheet, so people saving at the same moment do not overwrite each other. Clicks are queued on the client and sent in small batches. A script lock is used only when a new month's date columns have to be added. `Test.html` is a load test page I used to check this.
2. **Fast first load.** The first call returns the name list and the last selected person's calendar together, so the screen opens with one server round trip.
3. **Archive instead of delete.** Staff who leave or become full-time employees are archived. Their past records stay; they just disappear from the name list.
4. **Japanese holidays are calculated** in code, so no Calendar API permission is needed.

## Files

| File | Role |
|:---:|:---|
| `src/Code.gs` | Server side: data read and write, admin functions, Slack notifications |
| `src/Index.html` | The whole web app UI (HTML, CSS, JavaScript in one file) |
| `src/Test.html` | Concurrent input load test page (`?test=1`, admins only) |
| `src/appsscript.json` | Apps Script manifest |

## Setup

1. Create a Google Spreadsheet and open Extensions > Apps Script.
2. Copy the files in `src/` into the project.
3. In `Code.gs`, set `SS_ID` to your spreadsheet ID.
4. Run `setupDataSheet` once to create the hidden data sheet.
5. Deploy > New deployment > Web app. Execute as: Me. Access: your organization.
6. Put the web app URL into `WEBAPP_URL` and deploy a new version.
7. Optional, for Slack reminders: create a Slack workflow with a webhook trigger that takes `email` and `text`, then set the webhook URL as the script property `SLACK_HOOK` and run `setupNotifyTrigger`.

| Script property | Content |
|:---:|:---|
| `ADMINS` | JSON list of admin emails |
| `ADMIN_NAMES` | JSON map of admin email to display name |
| `EMAILS` | JSON map of staff name to Slack email |
| `SLACK_HOOK` | Slack workflow webhook URL |
| `NOTIFY_MODE` | `test` sends everything to the owner, `live` sends to real recipients |

## Screenshots

All screenshots use dummy data.

| Calendar | By date | By date, dark mode | Admin |
|:---:|:---:|:---:|:---:|
| ![](docs/screenshots/calendar.png) | ![](docs/screenshots/by-date.png) | ![](docs/screenshots/by-date-dark.png) | ![](docs/screenshots/admin.png) |

## Author

Jina, 2026
