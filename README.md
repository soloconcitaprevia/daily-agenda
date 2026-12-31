# Daily agenda email (Google Apps Script)

A single-file Google Apps Script that emails you a daily agenda every morning: the day's calendar as a timetable, Google Tasks, unread email, and AEMET weather warnings for your area, with a printable A4 PDF of the same agenda attached. It runs on a daily time-driven trigger, or by hand for any date.

| File | What it is |
| --- | --- |
| `DailyAgenda.gs` | The whole script. Paste it into a new Apps Script project. |
| `SETUP.txt` | Install steps, every config flag, and the safe way to test it. |

## What it does

- **Calendar first.** Timed events as a timetable, all-day events above it. Events titled `O` (office blocks) are not listed row by row: you get `OFFICE STARTS` and `OFFICE ENDS` markers instead.
- **Tasks.** Google Tasks that are due, plus the unread emails you sent yourself that are still in your inbox, listed message by message.
- **Other unread email.** Capped at `MAX_GMAIL_ITEMS`. If the inbox scan reaches its window limit, the email says the list may be incomplete rather than pretending it is complete.
- **Weather.** AEMET OpenData warnings for the configured area, with severity, phenomenon and validity window.
- **PDF.** A printable A4 copy of the same agenda is attached to every email. If it fails to build, the email still goes out and says so at the top.

## Requirements

- A Google account, and a new Apps Script project.
- The **Google Tasks** advanced service enabled in the editor.
- An **AEMET OpenData** API key for the weather section. It is free, and without it the agenda still sends, with "Weather check unavailable" where the warnings would be.

## Setup

1. Create a project at [script.google.com](https://script.google.com), delete the default code, and paste `DailyAgenda.gs`.
2. Add the Google Tasks service: **Services > Google Tasks API**.
3. Store the key: **Project Settings > Script Properties**, name `AEMET_API_KEY`.
4. Set `AEMET_AREA` in `CONFIG` to your province's AEMET area code (`77` is the Comunitat Valenciana), and `ALLOWED_CALENDARS` if you want more than your primary calendar scanned.
5. Test safely: set `DRY_RUN: true`, run `sendTodayAgenda`, and open the draft it leaves in Gmail. Nothing is sent.
6. Set `DRY_RUN: false` and run `createDailyTrigger` once. It removes any old agenda trigger first, so you never get the email twice.

`SETUP.txt` repeats these steps with the details, including the other entry points.

## Notes

- Calendar matching is a case-insensitive substring on the calendar's name or id, so `["Holidays", "Work"]` picks up both.
- The PDF is built in memory with Google's own HTML-to-PDF converter, so nothing is written to Drive.
- The layout was tested against sample data, so give the first real send a quick look.
