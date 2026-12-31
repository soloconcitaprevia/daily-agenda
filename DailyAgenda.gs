/**
 * Daily Agenda — calendar-first printable digest.
 * Drop-in replacement for the original script. Same entry points and trigger setup.
 *
 * Layout (approved mockup, Dec 15 2026):
 *   - Weather + AEMET alerts under the date (cards wrap, multiple zones/levels supported)
 *   - Calendar timetable first; "O"/"o" events never listed. Instead two green markers:
 *     "OFFICE STARTS" at the start of the first timed O event and "OFFICE ENDS" at the
 *     end of the last timed O event. No per-O rows, no shading, no office duration.
 *   - Google Tasks (unchanged behaviour)
 *   - "Tasks": unread emails you sent yourself, still in your inbox (own section)
 *   - Other unread emails (self-emails excluded, cap unchanged)
 *   - Notes lines; print stylesheet flows onto extra A4 pages without dropping content
 */
const CONFIG = {
  // Optional: Custom recipient email (leave empty to automatically use your Google account email)
  RECIPIENT_EMAIL: "",

  // Hour of the day for automatic morning email (0-23, e.g., 6 = 6:00 AM)
  DAILY_TRIGGER_HOUR: 6,

  // Enable fetching unread Gmail inbox messages
  ENABLE_GMAIL_DIGEST: true,
  MAX_GMAIL_ITEMS: 10,        // cap for "Other unread emails" (self-email Tasks are never capped)
  GMAIL_SEARCH_WINDOW: 500,   // unread inbox threads scanned; hitting this limit is flagged in the email

  // When true, builds the email as a Gmail draft instead of sending (safe preview/test)
  DRY_RUN: false,

  // AEMET OpenData API key. Leave empty here and store it in Script Properties
  // instead (Project Settings > Script Properties > AEMET_API_KEY). A key pasted
  // here also works, but Script Properties keeps it out of the code.
  AEMET_API_KEY: "",

  // AEMET OpenData area code used for weather warnings. 77 is the
  // Comunitat Valenciana; use the code for your own province.
  AEMET_AREA: "77",

  // Optional calendar filter: only calendars whose name or id contains one of
  // these words are scanned. Leave it empty to scan your primary calendar only.
  // Example: ["My calendar", "Holidays", "Work"]
  ALLOWED_CALENDARS: []
};

// ---------------------------------------------------------------- Entry points

/** Trigger handler for daily automated execution. */
function sendDailyAgenda() {
  sendAgendaForDate(new Date());
}

/** Convenient launcher to run the agenda for today immediately. */
function sendTodayAgenda() {
  sendAgendaForDate(new Date());
}

/** Convenient launcher to run the agenda for tomorrow immediately. */
function sendTomorrowAgenda() {
  const tomorrow = new Date();
  tomorrow.setDate(tomorrow.getDate() + 1);
  sendAgendaForDate(tomorrow);
}

/** Manually sends the agenda for a specific target day (Format: DD/MM/YYYY). */
function sendAgendaForSelectedDate() {
  const MANUAL_DATE = "10/09/2026"; // Format: DD/MM/YYYY
  let dateInput = MANUAL_DATE;

  try {
    if (typeof SpreadsheetApp !== 'undefined') {
      const ui = SpreadsheetApp.getUi();
      const promptResult = ui.prompt(
        'Send Agenda for Specific Date',
        'Enter date in DD/MM/YYYY format (e.g., 10/09/2026):',
        ui.ButtonSet.OK_CANCEL
      );
      if (promptResult.getSelectedButton() === ui.Button.OK) {
        dateInput = promptResult.getResponseText().trim();
      } else if (promptResult.getSelectedButton() === ui.Button.CANCEL) {
        Logger.log('Manual send cancelled.');
        return;
      }
    }
  } catch (e) {
    Logger.log(`Editor execution mode: Using manual date variable ${MANUAL_DATE}`);
  }

  if (!dateInput) return;

  const parts = dateInput.trim().split('/');
  if (parts.length === 3) {
    const day = parseInt(parts[0], 10);
    const month = parseInt(parts[1], 10) - 1;
    const year = parseInt(parts[2], 10);
    const selectedDate = new Date(year, month, day);

    if (!isNaN(selectedDate.getTime())) {
      sendAgendaForDate(selectedDate);
      Logger.log(`Successfully sent manual agenda for ${Utilities.formatDate(selectedDate, Session.getScriptTimeZone(), "dd/MM/yyyy")}`);
      return;
    }
  }

  Logger.log('Invalid date format entered. Please use DD/MM/YYYY format.');
}

/**
 * RUN THIS ONCE to automatically create the daily time-driven trigger.
 * Any existing trigger for sendDailyAgenda is removed first, so re-running
 * this never stacks duplicate triggers.
 */
function createDailyTrigger() {
  const existingTriggers = ScriptApp.getProjectTriggers();
  existingTriggers.forEach(trigger => {
    if (trigger.getHandlerFunction() === 'sendDailyAgenda') {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  ScriptApp.newTrigger('sendDailyAgenda')
    .timeBased()
    .everyDays(1)
    .atHour(CONFIG.DAILY_TRIGGER_HOUR)
    .create();

  Logger.log(`Daily trigger successfully configured for ${CONFIG.DAILY_TRIGGER_HOUR}:00 every day!`);
}

// ---------------------------------------------------------------- Coordination

/** Main coordinator: fetch everything, format, send (or draft when DRY_RUN). */
function sendAgendaForDate(targetDate) {
  const rawEvents = fetchCalendarEvents(targetDate);
  const tasks = fetchTasks(targetDate);
  const events = filterEvents(rawEvents, tasks);
  const officeBounds = getOfficeBounds(rawEvents);
  const mail = fetchInboxEmails();
  const weather = fetchAemetWeatherData();

  const recipient = CONFIG.RECIPIENT_EMAIL || Session.getActiveUser().getEmail();
  const tz = Session.getScriptTimeZone();
  const dateFormatted = Utilities.formatDate(targetDate, tz, "MMM d, yyyy");

  const subject = `Daily Agenda Digest | ${dateFormatted}`;
  const pdf = buildAgendaPdf(targetDate, events, tasks, officeBounds, mail, weather);
  const htmlBody = buildHtmlEmail(targetDate, events, tasks, officeBounds, mail, weather, pdf.error);
  const plainTextBody = buildPlainTextEmail(targetDate, events, tasks, officeBounds, mail, weather);

  const attachments = pdf.blob ? [pdf.blob] : [];

  if (CONFIG.DRY_RUN) {
    GmailApp.createDraft(recipient, subject, plainTextBody, { htmlBody: htmlBody, attachments: attachments });
    Logger.log(`DRY_RUN: draft created for ${recipient} (${dateFormatted})${pdf.blob ? ' with PDF attachment' : ' WITHOUT PDF (creation failed)'}. Nothing was sent.`);
    return;
  }

  MailApp.sendEmail({
    to: recipient,
    subject: subject,
    body: plainTextBody,
    htmlBody: htmlBody,
    attachments: attachments
  });

  Logger.log(`Agenda email sent successfully to ${recipient} for ${dateFormatted}${pdf.blob ? ' (PDF attached)' : ' (PDF creation failed, noted in email)'}`);
}

// ---------------------------------------------------------------- Calendar

/** Scans connected Google Calendars for target day. */
function fetchCalendarEvents(targetDate) {
  const startOfDay = new Date(targetDate);
  startOfDay.setHours(0, 0, 0, 0);

  const endOfDay = new Date(targetDate);
  endOfDay.setHours(23, 59, 59, 999);

  const calendars = CalendarApp.getAllCalendars();
  let allEvents = [];

  const userEmail = Session.getActiveUser().getEmail().toLowerCase().trim();
  const allowedList = (CONFIG.ALLOWED_CALENDARS || []).map(name => name.toLowerCase().trim());

  calendars.forEach(cal => {
    try {
      const calName = cal.getName();
      const calNameLower = calName.toLowerCase().trim();
      const calIdLower = cal.getId().toLowerCase().trim();

      const isPrimary = cal.isMyPrimaryCalendar() || calIdLower === userEmail || calNameLower === userEmail;
      const isAllowed = isPrimary || allowedList.some(keyword =>
        keyword.length > 0 && (calNameLower.includes(keyword) || calIdLower.includes(keyword))
      );

      if (!isAllowed) return;

      Logger.log(`Scanning calendar: "${calName}"`);
      const events = cal.getEvents(startOfDay, endOfDay);
      events.forEach(evt => {
        const calendarId = cal.getId();
        const rawId = evt.getId().split('@')[0];
        const eventUrl = `https://calendar.google.com/calendar/event?eid=${Utilities.base64Encode(rawId + ' ' + calendarId)}`;

        allEvents.push({
          title: evt.getTitle(),
          startTime: evt.getStartTime(),
          endTime: evt.getEndTime(),
          isAllDay: evt.isAllDayEvent(),
          location: evt.getLocation(),
          description: evt.getDescription(),
          calendarName: cal.getName(),
          eventUrl: eventUrl
        });
      });
    } catch (e) {
      Logger.log(`Skipping calendar "${cal.getName()}": ${e.message}`);
    }
  });

  return allEvents;
}

function isOfficeEvent(evt) {
  const cleanTitle = (evt.title || '').trim();
  return cleanTitle === 'O' || cleanTitle === 'o';
}

/**
 * Start of the first timed O event and end of the last timed O event.
 * All-day O events are ignored. Returns null when there are no timed O events.
 */
function getOfficeBounds(events) {
  const timed = events.filter(evt => isOfficeEvent(evt) && !evt.isAllDay);
  if (timed.length === 0) return null;

  let start = timed[0].startTime;
  let end = timed[0].endTime;
  timed.forEach(evt => {
    if (evt.startTime < start) start = evt.startTime;
    if (evt.endTime > end) end = evt.endTime;
  });
  return { start: start, end: end };
}

/** Filters out routine desk hours ("O"/"o") and duplicates already listed as tasks. */
function filterEvents(events, tasks = []) {
  const taskTitles = tasks.map(t => t.title.toLowerCase().trim());

  return events.filter(evt => {
    if (isOfficeEvent(evt)) return false;

    // Deduplicate calendar events synced from Google Tasks
    const isTaskSynced = evt.description && /changes made to the title, description or attachments will not be saved/i.test(evt.description);
    if (isTaskSynced) return false;

    if (taskTitles.includes(evt.title.trim().toLowerCase())) return false;

    return true;
  });
}

// ---------------------------------------------------------------- Google Tasks

/** Fetches Google Tasks due today or overdue (unchanged behaviour). */
function fetchTasks(targetDate) {
  let taskListItems = [];
  try {
    if (typeof Tasks === 'undefined') {
      Logger.log("Google Tasks API service is not enabled in Apps Script. Skipping task retrieval.");
      return taskListItems;
    }

    const tasklists = Tasks.Tasklists.list().items;
    if (!tasklists || tasklists.length === 0) return taskListItems;

    const tz = Session.getScriptTimeZone();
    const targetDateStr = Utilities.formatDate(targetDate, tz, "yyyy-MM-dd");

    tasklists.forEach(list => {
      try {
        const tasksResponse = Tasks.Tasks.list(list.id, {
          showCompleted: false,
          showHidden: false
        });

        if (tasksResponse.items) {
          tasksResponse.items.forEach(task => {
            if (!task.title) return;
            if (!task.due) return;

            const taskDueStr = task.due.substring(0, 10);
            let isDueToday = (taskDueStr === targetDateStr);
            let isOverdue = (taskDueStr < targetDateStr);

            if (isDueToday || isOverdue) {
              taskListItems.push({
                title: task.title,
                notes: task.notes || '',
                isOverdue: isOverdue,
                dueDateStr: taskDueStr,
                listName: list.title,
                taskUrl: task.webViewLink || `https://tasks.google.com/embed/?origin=https://calendar.google.com`
              });
            }
          });
        }
      } catch (e) {
        Logger.log(`Error fetching tasks for list "${list.title}": ${e.message}`);
      }
    });
  } catch (err) {
    Logger.log(`Google Tasks API check failed: ${err.message}`);
  }

  taskListItems.sort((a, b) => {
    if (a.isOverdue && !b.isOverdue) return -1;
    if (!a.isOverdue && b.isOverdue) return 1;
    return a.title.localeCompare(b.title);
  });

  return taskListItems;
}

// ---------------------------------------------------------------- Gmail

function extractAddress(header) {
  if (!header) return "";
  const m = header.match(/<([^>]+)>/);
  return (m ? m[1] : header).trim().toLowerCase();
}

function extractAllAddresses(header) {
  if (!header) return [];
  return header.split(',').map(part => extractAddress(part)).filter(a => a.length > 0);
}

/**
 * Splits unread inbox mail at MESSAGE level:
 *   selfTasks — every message that is unread AND in your inbox AND has exact
 *               From = your address AND To including your address. Each
 *               qualifying message is listed individually, never capped, and
 *               never lost because a newer different message exists in the
 *               same thread. These messages never appear in "other".
 *   other     — for every other unread inbox thread, its latest qualifying
 *               non-self message (capped at MAX_GMAIL_ITEMS).
 *   complete  — false when the search window may have cut threads off or a
 *               thread/message could not be read, so the email can say the
 *               list may be incomplete instead of silently dropping mail.
 */
function fetchInboxEmails() {
  const result = { selfTasks: [], other: [], complete: true };
  if (!CONFIG.ENABLE_GMAIL_DIGEST) return result;

  try {
    const selfAddress = Session.getActiveUser().getEmail().toLowerCase().trim();
    const threads = GmailApp.search('in:inbox is:unread', 0, CONFIG.GMAIL_SEARCH_WINDOW);
    const tz = Session.getScriptTimeZone();

    if (threads.length === CONFIG.GMAIL_SEARCH_WINDOW) {
      result.complete = false; // older unread threads may not have been checked
    }

    threads.forEach(thread => {
      let messages;
      try {
        messages = thread.getMessages();
      } catch (e) {
        Logger.log(`Could not read a thread: ${e.message}`);
        result.complete = false;
        return;
      }

      // Self-email Tasks: every qualifying message, individually.
      messages.forEach(msg => {
        try {
          if (!msg.isUnread() || !msg.isInInbox()) return;
          const from = extractAddress(msg.getFrom());
          const toList = extractAllAddresses(msg.getTo());
          if (from !== selfAddress || toList.indexOf(selfAddress) === -1) return;

          result.selfTasks.push({
            id: msg.getId(),
            sender: "Me",
            subject: msg.getSubject() || thread.getFirstMessageSubject() || "No Subject",
            time: Utilities.formatDate(msg.getDate(), tz, "HH:mm"),
            link: thread.getPermalink()
          });
        } catch (e) {
          Logger.log(`Could not read a message: ${e.message}`);
          result.complete = false;
        }
      });

      // Other unread: latest unread in-inbox message that is not a self-task.
      let candidate = null;
      messages.forEach(msg => {
        try {
          if (!msg.isUnread() || !msg.isInInbox()) return;
          const from = extractAddress(msg.getFrom());
          const toList = extractAllAddresses(msg.getTo());
          if (from === selfAddress && toList.indexOf(selfAddress) !== -1) return;
          candidate = msg;
        } catch (e) {
          result.complete = false;
        }
      });

      if (candidate && result.other.length < CONFIG.MAX_GMAIL_ITEMS) {
        let senderName = (candidate.getFrom() || "").split('<')[0].replace(/"/g, '').trim();
        if (!senderName) senderName = extractAddress(candidate.getFrom());
        result.other.push({
          sender: senderName,
          subject: thread.getFirstMessageSubject() || "No Subject",
          time: Utilities.formatDate(candidate.getDate(), tz, "HH:mm"),
          link: thread.getPermalink()
        });
      }
    });
  } catch (e) {
    Logger.log(`Error fetching Gmail messages: ${e.message}`);
    result.complete = false;
  }
  return result;
}

// ---------------------------------------------------------------- AEMET weather

function getAemetApiKey() {
  try {
    const fromProps = PropertiesService.getScriptProperties().getProperty('AEMET_API_KEY');
    if (fromProps && fromProps.trim()) return fromProps.trim();
  } catch (e) {
    Logger.log(`Could not read Script Properties: ${e.message}`);
  }
  return CONFIG.AEMET_API_KEY;
}

/**
 * Fetches AEMET warnings for the configured area.
 * Returns { totalAlerts, zones } on success (zones may be empty), or null when
 * the check failed or no key is configured — the layout shows a distinct
 * "Weather check unavailable" state for null, so a failed fetch never reads
 * as "no warnings".
 */
function fetchAemetWeatherData() {
  const API_KEY = getAemetApiKey();
  if (!API_KEY) {
    Logger.log("⚠️ [AEMET Digest] No API key configured (Script Properties AEMET_API_KEY or CONFIG).");
    return null;
  }

  const requestOptions = {
    method: "get",
    headers: { "api_key": API_KEY, "Accept": "application/json" },
    muteHttpExceptions: true
  };

  try {
    Logger.log("🌤️ [AEMET Digest] Fetching weather alerts for area " + CONFIG.AEMET_AREA + "...");
    const alertsEndpoint = "https://opendata.aemet.es/opendata/api/avisos_cap/ultimoelaborado/area/" + CONFIG.AEMET_AREA;
    const initialResponse = UrlFetchApp.fetch(alertsEndpoint, requestOptions);

    if (initialResponse.getResponseCode() !== 200) {
      Logger.log(`❌ [AEMET Digest] Metadata request failed. Status: ${initialResponse.getResponseCode()}`);
      return null;
    }

    const initialJson = JSON.parse(initialResponse.getContentText());
    const dataUrl = initialJson.datos;
    if (!dataUrl) {
      Logger.log("❌ [AEMET Digest] No data URL in AEMET metadata response.");
      return null;
    }

    const dataResponse = UrlFetchApp.fetch(dataUrl, { method: "get", muteHttpExceptions: true });
    if (dataResponse.getResponseCode() !== 200) {
      Logger.log(`❌ [AEMET Digest] Data payload request failed. Status: ${dataResponse.getResponseCode()}`);
      return null;
    }

    const parsed = parseAemetCapXml(dataResponse.getContentText());
    return parsed;

  } catch (e) {
    Logger.log(`❌ [AEMET Digest] Error fetching weather: ${e.message}`);
    return null;
  }
}

/**
 * Shared CAP-XML parsing. Keeps the original filters: English blocks, Minor/
 * Unknown severities are skipped; duplicates by
 * phenomenon name + onset are merged. Field text is stored raw and escaped
 * at render time, so any text AEMET returns is displayed safely.
 */
function parseAemetCapXml(dataText) {
  let totalAlerts = 0;
  let zones = {};
  const infoBlocks = (dataText || "").match(/<info>[\s\S]*?<\/info>/g) || [];

  infoBlocks.forEach(infoBlock => {
    const language = (infoBlock.match(/<language>(.*?)<\/language>/) || [])[1] || "";
    const severity = (infoBlock.match(/<severity>(.*?)<\/severity>/) || [])[1] || "Desconocido";
    const event = (infoBlock.match(/<event>(.*?)<\/event>/) || [])[1] || "Fenómeno";
    const areaDesc = (infoBlock.match(/<areaDesc>(.*?)<\/areaDesc>/) || [])[1] || "";
    const onset = (infoBlock.match(/<onset>(.*?)<\/onset>/) || [])[1] || "";
    const expires = (infoBlock.match(/<expires>(.*?)<\/expires>/) || [])[1] || "";

    if (language.toLowerCase().includes("en")) return;
    if (severity === "Minor" || severity === "Unknown") return;
    if (!areaDesc.toLowerCase().includes("valenc")) return;

    let levelStr = "⚠️ AVISO";
    let borderColor = "#b45309";
    if (severity === "Moderate") { levelStr = "🟡 ALERTA AMARILLA"; borderColor = "#d97706"; }
    if (severity === "Severe")   { levelStr = "🟠 ALERTA NARANJA"; borderColor = "#ea580c"; }
    if (severity === "Extreme")  { levelStr = "🔴 ALERTA ROJA"; borderColor = "#dc2626"; }

    let cleanPhen = event.replace(/Aviso de /ig, "").replace(/ de nivel.*/ig, "").trim();
    cleanPhen = cleanPhen.charAt(0).toUpperCase() + cleanPhen.slice(1);

    if (!zones[areaDesc]) zones[areaDesc] = {};
    if (!zones[areaDesc][levelStr]) zones[areaDesc][levelStr] = { phenomena: [], color: borderColor };

    const isDup = zones[areaDesc][levelStr].phenomena.some(p => p.name === cleanPhen && p.onset === onset);
    if (!isDup) {
      zones[areaDesc][levelStr].phenomena.push({ name: cleanPhen, onset, expires });
      totalAlerts++;
    }
  });

  return { totalAlerts: totalAlerts, zones: zones };
}

// ---------------------------------------------------------------- HTML layout

const AGENDA_CSS = `
  body { margin:0; padding:24px 16px; background:#ffffff; color:#111827;
         font-family: Georgia, 'Times New Roman', serif; }
  .page { width: 100%; }
  .kicker { font-family: -apple-system, 'Segoe UI', Roboto, Arial, sans-serif;
            font-size: 11px; letter-spacing: 3px; color:#9ca3af; text-transform: uppercase;
            margin: 0 0 4px 0; }
  h1 { font-size: 34px; margin: 0 0 2px 0; color:#111827; }
  .date-line { font-family: -apple-system, 'Segoe UI', Roboto, Arial, sans-serif;
               font-size: 15px; font-weight: 600; color:#111827; margin: 0 0 10px 0; }
  .weather-line { font-family: -apple-system, 'Segoe UI', Roboto, Arial, sans-serif;
                  font-size: 13px; color:#374151; margin: 0 0 10px 0; }
  .weather-line .wx-badge { color:#b45309; font-weight: 700; white-space: nowrap; }
  .wx-card { border:1px solid #e5e7eb; border-left:4px solid #d97706; border-radius:8px;
             padding:8px 12px; margin:0 0 8px 0; background:#ffffff;
             page-break-inside: avoid; }
  .wx-card .wx-level { font-family:-apple-system,'Segoe UI',Roboto,Arial,sans-serif;
                       font-size:12px; font-weight:700; letter-spacing:1px; }
  .wx-card .wx-zone { font-family:-apple-system,'Segoe UI',Roboto,Arial,sans-serif;
                      font-size:11px; color:#6b7280; margin:0 0 2px 0; }
  .wx-card .wx-phen { font-family:-apple-system,'Segoe UI',Roboto,Arial,sans-serif;
                      font-size:13px; color:#111827; margin-top:3px; }
  .wx-card .wx-phen .wx-time { color:#6b7280; font-size:12px; }
  .wx-note { font-family:-apple-system,'Segoe UI',Roboto,Arial,sans-serif;
             font-size:13px; border-radius:8px; padding:9px 12px; margin:0 0 8px 0; }
  .wx-note.ok { color:#166534; background:#f0fdf4; border:1px solid #bbf7d0; }
  .wx-note.fail { color:#92400e; background:#fffbeb; border:1px solid #fde68a; }
  .rule { border:0; border-top:3px solid #111827; margin:14px 0 18px 0; }
  h2 { font-size: 26px; margin: 0 0 10px 0; color:#111827; page-break-after: avoid; }
  .section { margin-bottom: 22px; }
  table.tt { width:100%; border-collapse:collapse; }
  table.tt th { font-family:-apple-system,'Segoe UI',Roboto,Arial,sans-serif;
                font-size:10px; letter-spacing:2px; color:#9ca3af; text-transform:uppercase;
                text-align:left; padding:0 8px 4px 0; border-bottom:1px solid #e5e7eb; }
  table.tt td { padding:7px 8px 7px 0; border-bottom:1px solid #f3f4f6; vertical-align:baseline; }
  table.tt tr { page-break-inside: avoid; }
  td.tt-time { font-family:-apple-system,'Segoe UI',Roboto,Arial,sans-serif;
               font-size:13px; font-weight:700; color:#111827; white-space:nowrap; width:96px; }
  td.tt-event .ev-title { font-family:-apple-system,'Segoe UI',Roboto,Arial,sans-serif;
                          font-size:14px; font-weight:700; color:#111827; }
  td.tt-event .ev-loc { font-family:-apple-system,'Segoe UI',Roboto,Arial,sans-serif;
                        font-size:12px; color:#6b7280; }
  tr.office td { border-bottom:1px solid #f3f4f6; padding:4px 8px 4px 0; }
  tr.office td.tt-time { color:#15803d; }
  tr.office .office-label { font-family:-apple-system,'Segoe UI',Roboto,Arial,sans-serif;
                            font-size:12px; font-weight:700; letter-spacing:1.5px; color:#15803d; }
  .gtask { font-family:-apple-system,'Segoe UI',Roboto,Arial,sans-serif; font-size:14px;
           color:#111827; padding:7px 0; border-bottom:1px solid #f3f4f6; page-break-inside:avoid; }
  .gtask .box { display:inline-block; width:13px; height:13px; border:2px solid #d1d5db;
                border-radius:3px; margin-right:9px; vertical-align:-2px; }
  .gtask .tag { font-size:11px; font-weight:700; color:#991b1b; }
  .gtask .notes { font-size:12px; color:#6b7280; margin-left:26px; }
  .sub-label { font-family:-apple-system,'Segoe UI',Roboto,Arial,sans-serif;
               font-size:12px; color:#6b7280; margin:-6px 0 8px 0; }
  .mail-row { font-family:-apple-system,'Segoe UI',Roboto,Arial,sans-serif; font-size:14px;
              padding:7px 0; border-bottom:1px solid #f3f4f6; page-break-inside:avoid; }
  .mail-row .env { color:#9ca3af; margin-right:8px; }
  .mail-row .m-from { font-weight:700; color:#111827; }
  .mail-row .m-sub { color:#4b5563; font-weight:400; }
  .mail-row .m-time { color:#9ca3af; font-size:12px; }
  .empty { font-family:-apple-system,'Segoe UI',Roboto,Arial,sans-serif;
           font-size:13px; color:#6b7280; padding:6px 0; }
  .note-line { border-bottom:1px solid #d1d5db; height:34px; }
  .cols { width:100%; border-collapse:collapse; }
  .cols td { vertical-align:top; }
  @media (max-width: 600px) {
    .cols td.col-left, .cols td.col-right { display:block; width:100% !important; padding:0 !important; }
  }
  a { color:#111827; text-decoration:none; }
  .footer { font-family:-apple-system,'Segoe UI',Roboto,Arial,sans-serif;
            font-size:11px; color:#9ca3af; margin-top:18px; }
  @media print {
    body { padding:0; }
    .section, .wx-card, tr, .gtask, .mail-row { page-break-inside: avoid; }
    h1 { font-size:24px; }
    h2 { font-size:18px; margin:0 0 5px 0; page-break-after: avoid; }
    .section { margin-bottom: 10px; }
    .rule { margin:6px 0 10px 0; }
    table.tt td { padding:4px 8px 4px 0; }
    .gtask, .mail-row { padding:4px 0; }
    .wx-card { padding:5px 10px; margin:0 0 5px 0; }
    .note-line { height:22px; }
    .footer { margin-top:6px; }
  }
  @page { size: A4; margin: 16mm; }
`;

/* Print/PDF rendering: compact metrics applied unconditionally (same content). */
const AGENDA_PRINT_CSS = AGENDA_CSS + `
  body { padding: 0; }
  h1 { font-size: 24px; }
  h2 { font-size: 18px; margin: 0 0 5px 0; }
  .section { margin-bottom: 10px; }
  .rule { margin: 6px 0 10px 0; }
  table.tt td { padding: 4px 8px 4px 0; }
  .gtask, .mail-row { padding: 4px 0; }
  .wx-card { padding: 5px 10px; margin: 0 0 5px 0; }
  .note-line { height: 22px; }
  .footer { margin-top: 6px; }
`;

/** Calendar rows + office boundary markers, merged in chronological order. */
function buildTimetableRows(events, officeBounds) {
  const tz = Session.getScriptTimeZone();
  let rows = [];

  events.forEach(evt => {
    rows.push({
      kind: 'event',
      sortTime: evt.isAllDay ? new Date(evt.startTime).setHours(0,0,0,0) - 1 : evt.startTime.getTime(),
      tie: 2,
      html: eventRowHtml(evt, tz),
      text: `${formatTimeRange(evt.startTime, evt.endTime, evt.isAllDay)}  ${evt.title}${evt.location ? ' · ' + evt.location : ''}`
    });
  });

  if (officeBounds) {
    const startLabel = Utilities.formatDate(officeBounds.start, tz, "HH:mm");
    const endLabel = Utilities.formatDate(officeBounds.end, tz, "HH:mm");
    rows.push({
      kind: 'office-start', sortTime: officeBounds.start.getTime(), tie: 0,
      html: officeRowHtml(startLabel, '&#9654;', 'OFFICE STARTS'),
      text: `${startLabel}  > OFFICE STARTS`
    });
    rows.push({
      kind: 'office-end', sortTime: officeBounds.end.getTime(), tie: 1,
      html: officeRowHtml(endLabel, '&#9664;', 'OFFICE ENDS'),
      text: `${endLabel}  < OFFICE ENDS`
    });
  }

  rows.sort((a, b) => (a.sortTime - b.sortTime) || (a.tie - b.tie));
  return rows;
}

function eventRowHtml(evt, tz) {
  const timeStr = formatTimeRange(evt.startTime, evt.endTime, evt.isAllDay);
  const loc = evt.location ? `<div class="ev-loc">${escapeHtml(evt.location)}</div>` : '';
  const titleHtml = evt.eventUrl
    ? `<a href="${evt.eventUrl}" target="_blank">${escapeHtml(evt.title)}</a>`
    : escapeHtml(evt.title);
  return `<tr><td class="tt-time">${timeStr}</td><td class="tt-event"><span class="ev-title">${titleHtml}</span>${loc}</td></tr>`;
}

function officeRowHtml(timeStr, arrow, label) {
  return `<tr class="office"><td class="tt-time">${timeStr}</td><td><span class="office-label">${arrow} ${label}</span></td></tr>`;
}

function weatherHtml(weather) {
  if (weather === null) {
    return `<div class="wx-note fail">Weather check unavailable &mdash; alerts not loaded for today.</div>`;
  }
  if (weather.totalAlerts === 0) {
    return `<div class="weather-line"><strong>Weather</strong>&nbsp; No active AEMET warnings for your area.</div>`;
  }

  const badge = weather.totalAlerts === 1
    ? `⚠ 1 aviso AEMET`
    : `⚠ ${weather.totalAlerts} avisos AEMET`;
  let html = `<div class="weather-line"><strong>Weather</strong> &nbsp;<span class="wx-badge">${badge}</span></div>`;

  Object.keys(weather.zones).sort().forEach(zone => {
    const levels = weather.zones[zone];
    Object.keys(levels).forEach(level => {
      const data = levels[level];
      let card = `<div class="wx-card" style="border-left-color:${data.color};">`;
      card += `<div class="wx-zone">📍 ${escapeHtml(zone)}</div>`;
      card += `<div class="wx-level" style="color:${data.color};">${level}</div>`;
      data.phenomena.forEach(p => {
        card += `<div class="wx-phen"><strong>${escapeHtml(p.name)}</strong> &nbsp;<span class="wx-time">${escapeHtml(formatAemetTime(p.onset))} &rarr; ${escapeHtml(formatAemetTime(p.expires))}</span></div>`;
      });
      card += `</div>`;
      html += card;
    });
  });
  return html;
}

function googleTasksHtml(tasks) {
  if (tasks.length === 0) return `<div class="empty">No tasks due today or overdue.</div>`;
  let html = '';
  tasks.forEach(task => {
    const tag = task.isOverdue ? ` <span class="tag">OVERDUE</span>` : '';
    const notes = task.notes ? `<div class="notes">${escapeHtml(cleanDescription(task.notes))}</div>` : '';
    html += `<div class="gtask"><span class="box"></span><a href="${task.taskUrl}" target="_blank">${escapeHtml(task.title)}</a>${tag}${notes}</div>`;
  });
  return html;
}

function incompleteNoteHtml(mail) {
  if (mail.complete) return '';
  return `<div class="empty">Note: this list may be incomplete &mdash; more unread mail than could be checked today.</div>`;
}

function mailRowsHtml(items, emptyText) {
  if (items.length === 0) return `<div class="empty">${emptyText}</div>`;
  let html = '';
  items.forEach(item => {
    html += `<div class="mail-row"><span class="env">&#9993;</span><a href="${item.link}" target="_blank"><span class="m-from">${escapeHtml(item.sender)}</span> &middot; <span class="m-sub">${escapeHtml(item.subject)}</span></a> <span class="m-time">${escapeHtml(item.time)}</span></div>`;
  });
  return html;
}

/** Shared body markup for the email and the printable PDF (stacked sections). */
function buildAgendaBodyHtml(targetDate, events, tasks, officeBounds, mail, weather, extraNoteHtml) {
  const tz = Session.getScriptTimeZone();
  const dateLine = Utilities.formatDate(targetDate, tz, "EEEE d MMMM");

  const rows = buildTimetableRows(events, officeBounds);
  const timetableHtml = rows.length === 0
    ? `<div class="empty">No events scheduled.</div>`
    : `<table class="tt"><tr><th>Time</th><th>Event</th></tr>${rows.map(r => r.html).join('')}</table>`;

  const gtasksSection = `<div class="section"><h2>Google Tasks</h2>${googleTasksHtml(tasks)}</div>`;
  const selfSection = `<div class="section"><h2>Tasks</h2><div class="sub-label">Unread emails you sent yourself, still in your inbox</div>${mailRowsHtml(mail.selfTasks, 'No unread emails to yourself.')}${incompleteNoteHtml(mail)}</div>`;
  const otherSection = `<div class="section"><h2>Other unread emails</h2>${mailRowsHtml(mail.other, 'No other unread emails in your inbox.')}${incompleteNoteHtml(mail)}</div>`;

  const notes = `<div class="section"><h2>Notes</h2><div class="note-line"></div><div class="note-line"></div><div class="note-line"></div></div>`;

  return `
  <h1>Daily agenda</h1>
  <p class="date-line">${dateLine}</p>
  ${extraNoteHtml || ''}
  <div class="section">${weatherHtml(weather)}</div>
  <hr class="rule">
  <div class="section"><h2>Calendar</h2>${timetableHtml}</div>
  <hr class="rule">
  ${gtasksSection}
  <hr class="rule">
  ${selfSection}
  <hr class="rule">
  ${otherSection}
  <hr class="rule">
  ${notes}
  <div class="footer">Generated automatically by your Daily Agenda script &middot; <a href="https://www.aemet.es/es/eltiempo/prediccion/avisos" target="_blank">AEMET warnings map</a></div>`;
}

function agendaDocument(bodyHtml, css) {
  return `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Daily Agenda</title>
<style>${css}</style>
</head>
<body>
<div class="page">${bodyHtml}
</div>
</body>
</html>`;
}

function buildHtmlEmail(targetDate, events, tasks, officeBounds, mail, weather, pdfError) {
  const pdfNote = pdfError
    ? `<div class="wx-note fail">The printable PDF could not be created today &mdash; print this email instead.</div>`
    : '';
  return agendaDocument(buildAgendaBodyHtml(targetDate, events, tasks, officeBounds, mail, weather, pdfNote), AGENDA_CSS);
}

/** Print-optimized HTML used for the attached A4 PDF (compact, full width). */
function buildPrintHtml(targetDate, events, tasks, officeBounds, mail, weather) {
  return agendaDocument(buildAgendaBodyHtml(targetDate, events, tasks, officeBounds, mail, weather, ''), AGENDA_PRINT_CSS);
}

/**
 * Builds the printable A4 PDF from the same agenda data (HTML converted by
 * Google's standard converter; no Drive file is created). On failure the
 * daily email must still go out — the caller attaches nothing and shows a
 * visible note instead.
 */
function buildAgendaPdf(targetDate, events, tasks, officeBounds, mail, weather) {
  const tz = Session.getScriptTimeZone();
  const dateStr = Utilities.formatDate(targetDate, tz, "yyyy-MM-dd");
  const name = `Daily agenda ${dateStr}.pdf`;
  try {
    const html = buildPrintHtml(targetDate, events, tasks, officeBounds, mail, weather);
    const blob = Utilities.newBlob(html, 'text/html', 'agenda.html').getAs('application/pdf').setName(name);
    return { blob: blob, name: name, error: null };
  } catch (e) {
    Logger.log(`⚠️ Could not create printable PDF: ${e.message}`);
    return { blob: null, name: name, error: e.message };
  }
}

// ---------------------------------------------------------------- Plain text

function buildPlainTextEmail(targetDate, events, tasks, officeBounds, mail, weather) {
  const tz = Session.getScriptTimeZone();
  const dateLine = Utilities.formatDate(targetDate, tz, "EEEE d MMMM");

  let text = `DAILY AGENDA — ${dateLine}\n\n`;

  text += `--- WEATHER ---\n`;
  if (weather === null) {
    text += `Weather check unavailable — alerts not loaded for today.\n`;
  } else if (weather.totalAlerts === 0) {
    text += `No active AEMET warnings for your area.\n`;
  } else {
    text += `${weather.totalAlerts} aviso(s) AEMET:\n`;
    Object.keys(weather.zones).sort().forEach(zone => {
      text += `  ${zone}:\n`;
      Object.keys(weather.zones[zone]).forEach(level => {
        weather.zones[zone][level].phenomena.forEach(p => {
          text += `    - ${level}: ${p.name} (${formatAemetTime(p.onset)} -> ${formatAemetTime(p.expires)})\n`;
        });
      });
    });
  }

  text += `\n--- CALENDAR ---\n`;
  const rows = buildTimetableRows(events, officeBounds);
  if (rows.length === 0) text += `No events scheduled.\n`;
  rows.forEach(r => { text += `${r.text}\n`; });

  text += `\n--- GOOGLE TASKS ---\n`;
  if (tasks.length === 0) text += `No tasks due today or overdue.\n`;
  tasks.forEach(t => { text += `[ ] ${t.title}${t.isOverdue ? ' (OVERDUE)' : ''} — ${t.listName}\n`; });

  text += `\n--- TASKS (unread emails you sent yourself) ---\n`;
  if (mail.selfTasks.length === 0) text += `None.\n`;
  mail.selfTasks.forEach(m => { text += `• ${m.subject} (${m.time})\n`; });

  text += `\n--- OTHER UNREAD EMAILS ---\n`;
  if (mail.other.length === 0) text += `None.\n`;
  mail.other.forEach(m => { text += `• ${m.sender}: ${m.subject} (${m.time})\n`; });

  if (!mail.complete) text += `\nNote: email lists may be incomplete — more unread mail than could be checked today.\n`;

  return text;
}

// ---------------------------------------------------------------- Standalone AEMET check

/** Standalone AEMET Weather Alert System check with execution logging (unchanged behaviour). */
function checkAemetAlerts() {
  const API_KEY = getAemetApiKey();
  const EMAIL_ADDRESS = CONFIG.RECIPIENT_EMAIL || Session.getActiveUser().getEmail();

  if (!API_KEY) {
    Logger.log("❌ [AEMET] No API key configured (Script Properties AEMET_API_KEY or CONFIG).");
    return;
  }

  const requestOptions = {
    method: "get",
    headers: { "api_key": API_KEY, "Accept": "application/json" },
    muteHttpExceptions: true
  };

  try {
    Logger.log("🔍 [AEMET] Starting weather alert check...");
    const alertsEndpoint = "https://opendata.aemet.es/opendata/api/avisos_cap/ultimoelaborado/area/" + CONFIG.AEMET_AREA;
    const initialResponse = UrlFetchApp.fetch(alertsEndpoint, requestOptions);

    if (initialResponse.getResponseCode() !== 200) {
      Logger.log(`❌ [AEMET] Error fetching initial API metadata. Status code: ${initialResponse.getResponseCode()}`);
      return;
    }

    const initialJson = JSON.parse(initialResponse.getContentText());
    const dataUrl = initialJson.datos;

    if (!dataUrl) {
      Logger.log("❌ [AEMET] No data URL in metadata response.");
      return;
    }

    const dataResponse = UrlFetchApp.fetch(dataUrl, { method: "get", muteHttpExceptions: true });
    if (dataResponse.getResponseCode() !== 200) {
      Logger.log(`❌ [AEMET] Data payload request failed. Status: ${dataResponse.getResponseCode()}`);
      return;
    }

    const parsed = parseAemetCapXml(dataResponse.getContentText());
    const groupedAlerts = parsed.zones;
    const totalRealAlerts = parsed.totalAlerts;

    Logger.log(`🎯 [AEMET] Filtered active alerts: ${totalRealAlerts} alert(s) found.`);

    const scriptProperties = PropertiesService.getScriptProperties();
    const lastAlertState = scriptProperties.getProperty('AEMET_LAST_ALERT_STATE') || "None";

    let currentAlertState = "NO_ALERTS";
    if (totalRealAlerts > 0) {
      currentAlertState = "";
      Object.keys(groupedAlerts).sort().forEach(zone => {
        Object.keys(groupedAlerts[zone]).sort().forEach(level => {
          const phenoms = groupedAlerts[zone][level].phenomena.map(p => p.name).sort().join(",");
          currentAlertState += `[${zone}-${level}-${phenoms}]`;
        });
      });
    }

    if (currentAlertState === lastAlertState) {
      Logger.log("🌤️ [AEMET] Weather state unchanged since last check. No duplicate email sent.");
      return;
    }

    scriptProperties.setProperty('AEMET_LAST_ALERT_STATE', currentAlertState);

    if (totalRealAlerts === 0) {
      Logger.log("🌤️ [AEMET] Active weather alerts expired or cleared. State updated to NO_ALERTS.");
      return;
    }

    let htmlBody = `
      <div style="font-family: sans-serif; padding: 10px; max-width: 600px;">
        <h2 style="color: #202124; margin-top: 0;">⚠️ Alertas AEMET</h2>
        <p style="color: #5f6368; font-size: 14px;">Resumen de avisos meteorológicos activos para hoy.</p>
        <hr style="border: 0; border-top: 1px solid #ddd; margin: 20px 0;">`;

    Object.keys(groupedAlerts).sort().forEach(zone => {
      htmlBody += `<h3 style="color: #1a73e8; margin-bottom: 10px;">📍 ${escapeHtml(zone)}</h3>`;
      Object.keys(groupedAlerts[zone]).forEach(level => {
        const alertData = groupedAlerts[zone][level];
        htmlBody += `
        <div style="margin-bottom: 15px; padding: 15px; background-color: #fff; border-left: 6px solid ${alertData.color}; border-radius: 4px; box-shadow: 0 1px 3px rgba(0,0,0,0.1); border-top: 1px solid #eee; border-right: 1px solid #eee; border-bottom: 1px solid #eee;">
          <strong style="color: ${alertData.color}; font-size: 15px;">${level}</strong>`;
        alertData.phenomena.forEach(p => {
          htmlBody += `
          <div style="margin-top: 8px;">
            <span style="font-weight: bold; color: #3c4043;">${escapeHtml(p.name)}</span><br>
            <span style="font-size: 12px; color: #70757a;">🕒 ${escapeHtml(formatAemetTime(p.onset))} &nbsp; | &nbsp; 🛑 ${escapeHtml(formatAemetTime(p.expires))}</span>
          </div>`;
        });
        htmlBody += `</div>`;
      });
    });

    htmlBody += `
        <div style="margin-top: 30px; padding-top: 20px; border-top: 1px solid #eee; font-size: 12px; color: #999;">
          Datos oficiales de AEMET OpenData.<br>
          <a href="https://www.aemet.es/es/eltiempo/prediccion/avisos" style="color: #1a73e8; text-decoration: none; font-weight: bold;">Ver mapa de avisos en la web</a>
        </div>
      </div>`;

    MailApp.sendEmail({ to: EMAIL_ADDRESS, subject: "⚠️ Alertas AEMET", htmlBody: htmlBody });
    Logger.log(`🚨 [AEMET] Alert email sent successfully to ${EMAIL_ADDRESS}`);

  } catch (error) {
    Logger.log("❌ [AEMET] Critical error in checkAemetAlerts: " + error.toString());
  }
}

// ---------------------------------------------------------------- Helpers

function formatTimeRange(start, end, isAllDay) {
  if (isAllDay) return "All day";
  const tz = Session.getScriptTimeZone();
  return `${Utilities.formatDate(start, tz, "HH:mm")}–${Utilities.formatDate(end, tz, "HH:mm")}`;
}

function cleanDescription(desc) {
  if (!desc) return '';
  const plain = desc.replace(/<[^>]*>/g, '').trim();
  if (/changes made to the title, description or attachments will not be saved/i.test(plain)) {
    return '';
  }
  return plain.substring(0, 120);
}

function escapeHtml(str) {
  if (str === null || str === undefined) return '';
  return String(str).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

function formatAemetTime(isoString) {
  if (!isoString) return "No especificado";
  try {
    const d = new Date(isoString);
    if (isNaN(d.getTime())) return isoString;
    const dias = ["Dom", "Lun", "Mar", "Mié", "Jue", "Vie", "Sáb"];
    const diaName = dias[d.getDay()];
    const day = d.getDate().toString().padStart(2, '0');
    const month = (d.getMonth() + 1).toString().padStart(2, '0');
    const hours = d.getHours().toString().padStart(2, '0');
    const mins = d.getMinutes().toString().padStart(2, '0');
    return `${diaName} ${day}/${month} a las ${hours}:${mins}`;
  } catch (e) {
    return isoString;
  }
}
