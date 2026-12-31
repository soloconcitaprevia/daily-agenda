# Daily agenda email (Google Apps Script)

A single-file Google Apps Script that emails you a daily agenda every morning: the day's calendar as a timetable, Google Tasks, unread email, and AEMET weather warnings for your area, with a printable A4 PDF of the same agenda attached.

It runs on a daily time-driven trigger, or you can run it by hand for any date.

| File | What it is |
| --- | --- |
| `DailyAgenda.gs` | The whole script. One file, paste it into a new Apps Script project. |
| `SETUP.txt` | Install steps, the config flags, and the safe way to test it. |

## What it does

- **Calendar first.** Timed events as a timetable, all-day events listed above it. Events whose title is `O` (office blocks) are not listed row by row: you get `OFFICE STARTS` and `OFFICE ENDS` markers instead.
- **Tasks.** Google Tasks that are due, plus the unread emails you sent to yourself that are still in your inbox, listed message by message.
- **Other unread email.** Capped at `MAX_GMAIL_ITEMS`. If the inbox scan hits its window limit, the email says the list may be incomplete rather than pretending it is complete.
- **Weather.** AEMET OpenData warnings for the configured area, with the severity, phenomenon and validity window.
- **PDF.** A printable A4 copy of the same agenda is attached to every email. If it fails to build, the email still goes out and says so at the top.

## Before you run it

- Put your AEMET OpenData key in **Project Settings > Script Properties** as `AEMET_API_KEY`. It is not in the code and it does not belong in the repo.
- Set `AEMET_AREA` in `CONFIG` to your province's AEMET area code (`77` is the Comunitat Valenciana).
- Set `ALLOWED_CALENDARS` if you want more than your primary calendar scanned. Matching is a case-insensitive substring on the calendar's name or id, so `["Holidays", "Work"]` picks up both.
- `DRY_RUN: true` builds a Gmail draft instead of sending, which is the safe way to test a change.
- The script uses the built-in Gmail and Calendar services, the Google Tasks advanced service, and `UrlFetchApp` for the weather call. Enable Google Tasks under **Services** in the editor.

## Notes

- The layout was tested against sample data, so give the first real send a quick look.
- The PDF is built in memory with Google's own HTML-to-PDF converter, so nothing is written to Drive.
