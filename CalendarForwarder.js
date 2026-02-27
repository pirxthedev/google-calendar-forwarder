// =============================================================================
// Personal-to-Work Calendar Forwarder
// =============================================================================
// Polls your personal Google Calendar and sends ICS invite emails to your work
// Outlook address so events show up on your work calendar automatically.
//
// Uses Google's recommended syncToken approach for incremental sync:
// - First run: full sync of upcoming events, stores a syncToken
// - Subsequent runs: uses syncToken to fetch only changes since last sync
// - If syncToken expires (410 GONE): automatic full resync
//
// SETUP:
// 1. Go to script.google.com -> New Project
// 2. Paste this entire script
// 3. In the left sidebar, click "+" next to "Services" -> add "Google Calendar API"
// 4. Edit the CONFIG section below
// 5. Run the setup() function once (it will ask for permissions)
// 6. That's it! Check Executions log to verify it's running.
// =============================================================================

// =============================================================================
// CONFIGURATION - Edit these values
// =============================================================================
const CONFIG = {
  // Your work email address (where calendar invites will be sent)
  WORK_EMAIL: "you@yourcompany.com",

  // Calendar to watch. Use "primary" for your main calendar,
  // or a specific calendar ID for a shared/family calendar.
  // To find a calendar ID: Google Calendar -> Settings -> [calendar name] -> "Integrate calendar"
  CALENDAR_ID: "primary",

  // Workday window - only forward events overlapping this window
  WORKDAY_START_HOUR: 7,   // 7 AM
  WORKDAY_END_HOUR: 18,    // 6 PM

  // Days of week to forward (0=Sunday, 1=Monday, ... 6=Saturday)
  WORK_DAYS: [1, 2, 3, 4, 5],

  // What to show as the event title on your work calendar
  WORK_CALENDAR_TITLE: "HOLD: Personal/Family",

  // Poll interval in minutes (must match the trigger interval)
  POLL_INTERVAL_MINUTES: 5,

  // How far ahead to look for events on initial full sync (in days)
  LOOKAHEAD_DAYS: 60,
};

// =============================================================================
// SETUP - Run this once
// =============================================================================

/**
 * Run this function once to set up the time-based trigger.
 * It will prompt you for permissions (Calendar + Gmail access).
 */
function setup() {
  // Remove any existing triggers for this project
  const triggers = ScriptApp.getProjectTriggers();
  for (const trigger of triggers) {
    if (trigger.getHandlerFunction() === "pollCalendar") {
      ScriptApp.deleteTrigger(trigger);
    }
  }

  // Create a new trigger that runs every 5 minutes
  ScriptApp.newTrigger("pollCalendar")
    .timeBased()
    .everyMinutes(CONFIG.POLL_INTERVAL_MINUTES)
    .create();

  // Initialize state if not set
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty("eventMap")) {
    props.setProperty("eventMap", JSON.stringify({}));
  }

  Logger.log("Setup complete. Trigger created. Polling every " + CONFIG.POLL_INTERVAL_MINUTES + " minutes.");

  // Do an initial poll right now
  pollCalendar();
}

/**
 * Remove all triggers and clear state. Use this to start fresh.
 */
function teardown() {
  const triggers = ScriptApp.getProjectTriggers();
  for (const trigger of triggers) {
    if (trigger.getHandlerFunction() === "pollCalendar") {
      ScriptApp.deleteTrigger(trigger);
    }
  }
  PropertiesService.getScriptProperties().deleteAllProperties();
  Logger.log("Teardown complete. All triggers removed and state cleared.");
}

// =============================================================================
// MAIN POLL FUNCTION
// =============================================================================

/**
 * Main polling function called by the time-based trigger.
 *
 * Uses Google's syncToken mechanism:
 * - If no syncToken stored: performs a full sync with timeMin/timeMax filters
 * - If syncToken stored: performs incremental sync (only changes since last sync)
 * - If syncToken expired (410 GONE): clears state and does a full resync
 */
function pollCalendar() {
  const props = PropertiesService.getScriptProperties();
  const syncToken = props.getProperty("syncToken");
  const eventMap = JSON.parse(props.getProperty("eventMap") || "{}");

  let allEvents = [];

  try {
    if (syncToken) {
      // Incremental sync - fetch only changes since last sync
      Logger.log("Performing incremental sync...");
      allEvents = fetchEventsIncremental(syncToken, props);
    } else {
      // Full sync - fetch all upcoming events in the lookahead window
      Logger.log("Performing full sync...");
      allEvents = fetchEventsFull(props);
    }
  } catch (e) {
    Logger.log("Error during sync: " + e.message);
    return;
  }

  Logger.log("Received " + allEvents.length + " event(s) from API.");

  // Process each event
  for (const event of allEvents) {
    try {
      processEvent(event, eventMap);
    } catch (e) {
      Logger.log("Error processing event '" + (event.summary || event.id) + "': " + e.message);
    }
  }

  // Save updated event map
  props.setProperty("eventMap", JSON.stringify(eventMap));
  Logger.log("Poll complete. Tracking " + Object.keys(eventMap).length + " event(s).");
}

/**
 * Perform a full sync - fetches all events in the lookahead window.
 * Used on first run or after a syncToken expires.
 * Stores the resulting syncToken for future incremental syncs.
 *
 * NOTE: Full sync uses singleEvents=true to expand recurring events,
 * which means the syncToken will track individual instances.
 */
function fetchEventsFull(props) {
  const now = new Date();
  const lookahead = new Date();
  lookahead.setDate(lookahead.getDate() + CONFIG.LOOKAHEAD_DAYS);

  const allEvents = [];
  let pageToken = null;

  do {
    const params = {
      timeMin: now.toISOString(),
      timeMax: lookahead.toISOString(),
      singleEvents: true,
      showDeleted: false,
      maxResults: 250,
    };
    if (pageToken) {
      params.pageToken = pageToken;
    }

    const response = Calendar.Events.list(CONFIG.CALENDAR_ID, params);

    if (response.items) {
      allEvents.push(...response.items);
    }

    pageToken = response.nextPageToken || null;

    // On the last page, store the syncToken
    if (!pageToken && response.nextSyncToken) {
      props.setProperty("syncToken", response.nextSyncToken);
      Logger.log("Full sync complete. Stored syncToken.");
    }
  } while (pageToken);

  return allEvents;
}

/**
 * Perform an incremental sync using a stored syncToken.
 * Only returns events that changed since the syncToken was issued.
 *
 * If the syncToken has expired (410 GONE), clears state and falls back
 * to a full sync automatically.
 */
function fetchEventsIncremental(syncToken, props) {
  const allEvents = [];
  let pageToken = null;

  do {
    const params = {
      syncToken: syncToken,
      showDeleted: true,  // Required with syncToken to see cancellations
      maxResults: 250,
    };
    if (pageToken) {
      params.pageToken = pageToken;
    }

    let response;
    try {
      response = Calendar.Events.list(CONFIG.CALENDAR_ID, params);
    } catch (e) {
      // Handle 410 GONE - syncToken expired
      if (e.message && (e.message.includes("410") || e.message.includes("Gone") || e.message.includes("Sync token") || e.message.includes("sync token"))) {
        Logger.log("SyncToken expired (410 GONE). Clearing state and performing full resync...");
        props.deleteProperty("syncToken");
        props.setProperty("eventMap", JSON.stringify({}));
        return fetchEventsFull(props);
      }
      throw e;
    }

    if (response.items) {
      allEvents.push(...response.items);
    }

    pageToken = response.nextPageToken || null;

    // On the last page, store the new syncToken
    if (!pageToken && response.nextSyncToken) {
      props.setProperty("syncToken", response.nextSyncToken);
      Logger.log("Incremental sync complete. Updated syncToken.");
    }
  } while (pageToken);

  return allEvents;
}

// =============================================================================
// EVENT PROCESSING
// =============================================================================

/**
 * Process a single calendar event - decide whether to create, update, or cancel.
 */
function processEvent(event, eventMap) {
  const eventId = event.id;

  // Handle cancelled/deleted events
  if (event.status === "cancelled") {
    if (eventMap[eventId]) {
      Logger.log("Event cancelled: " + eventId + " (" + eventMap[eventId].summary + ")");
      sendCancellation(eventMap[eventId]);
      delete eventMap[eventId];
    }
    return;
  }

  // Skip all-day events (they use .date instead of .dateTime)
  if (!event.start || !event.start.dateTime || !event.end || !event.end.dateTime) {
    Logger.log("Skipping all-day or malformed event: " + (event.summary || eventId));
    return;
  }

  // Check if event falls within workday window
  if (!isDuringWorkday(new Date(event.start.dateTime), new Date(event.end.dateTime))) {
    // If we were previously tracking it and it moved outside workday, cancel it
    if (eventMap[eventId]) {
      Logger.log("Event moved outside workday, cancelling: " + (event.summary || eventId));
      sendCancellation(eventMap[eventId]);
      delete eventMap[eventId];
    }
    return;
  }

  // Skip events that are already in the past
  if (new Date(event.end.dateTime) < new Date()) {
    return;
  }

  // Only forward events that have at least one attendee other than you.
  // This filters to shared/family events, skipping solo events you created.
  if (!hasOtherAttendees(event)) {
    // If we were previously tracking it and attendees were removed, cancel it
    if (eventMap[eventId]) {
      Logger.log("Event no longer has other attendees, cancelling: " + (event.summary || eventId));
      sendCancellation(eventMap[eventId]);
      delete eventMap[eventId];
    }
    return;
  }

  // Build a hash of the event's relevant fields to detect changes
  const hash = computeEventHash(event);

  if (eventMap[eventId]) {
    // Existing event - check if it actually changed
    if (eventMap[eventId].hash === hash) {
      Logger.log("No meaningful changes for event: " + (event.summary || eventId));
      return;
    }

    // Event changed - send update
    Logger.log("Event updated: " + (event.summary || eventId));
    eventMap[eventId].sequence += 1;
    eventMap[eventId].hash = hash;
    eventMap[eventId].summary = event.summary || "(No title)";
    sendInvite(event, eventMap[eventId].uid, eventMap[eventId].sequence, "REQUEST");
  } else {
    // New event - send initial invite
    Logger.log("New event: " + (event.summary || eventId));
    const uid = "gcal-" + eventId + "@calendar-forwarder.app";
    eventMap[eventId] = {
      uid: uid,
      sequence: 0,
      hash: hash,
      summary: event.summary || "(No title)",
    };
    sendInvite(event, uid, 0, "REQUEST");
  }
}

// =============================================================================
// WORKDAY FILTERING
// =============================================================================

/**
 * Check if an event overlaps with the workday window.
 * An event overlaps if any portion of it falls within workday hours on a workday.
 */
function isDuringWorkday(start, end) {
  const day = start.getDay();
  if (!CONFIG.WORK_DAYS.includes(day)) {
    return false;
  }

  const startHour = start.getHours() + start.getMinutes() / 60;
  const endHour = end.getHours() + end.getMinutes() / 60;

  // Event overlaps workday if it doesn't end before workday starts
  // and doesn't start after workday ends
  if (endHour <= CONFIG.WORKDAY_START_HOUR) return false;
  if (startHour >= CONFIG.WORKDAY_END_HOUR) return false;

  return true;
}

// =============================================================================
// ATTENDEE FILTERING
// =============================================================================

/**
 * Check if an event has at least one attendee other than the current user.
 * This filters to shared events (e.g., family appointments, group plans),
 * skipping events you created yourself with no other participants.
 */
function hasOtherAttendees(event) {
  if (!event.attendees || event.attendees.length === 0) {
    return false;
  }

  const myEmail = Session.getActiveUser().getEmail().toLowerCase();

  for (const attendee of event.attendees) {
    const email = (attendee.email || "").toLowerCase();
    // Skip self and skip resource calendars
    if (email !== myEmail && !attendee.resource) {
      return true;
    }
  }

  return false;
}

// =============================================================================
// ICS GENERATION & EMAIL
// =============================================================================

/**
 * Send a calendar invite email with an ICS attachment.
 */
function sendInvite(event, uid, sequence, method) {
  const start = new Date(event.start.dateTime);
  const end = new Date(event.end.dateTime);

  // Build the description with original event details
  const descParts = [];
  descParts.push("Original event: " + (event.summary || "(No title)"));
  if (event.location) {
    descParts.push("Location: " + event.location);
  }
  if (event.description) {
    descParts.push("Details: " + event.description);
  }
  descParts.push("");
  descParts.push("-- Auto-forwarded from personal calendar --");
  const description = descParts.join("\\n");

  const ics = buildICS({
    uid: uid,
    sequence: sequence,
    method: method,
    summary: CONFIG.WORK_CALENDAR_TITLE,
    description: description,
    location: event.location || "",
    start: start,
    end: end,
    organizerEmail: Session.getActiveUser().getEmail(),
    attendeeEmail: CONFIG.WORK_EMAIL,
  });

  sendICSEmail(ics, method, start, description, event.summary || "(No title)");
}

/**
 * Send a cancellation for a previously-sent invite.
 */
function sendCancellation(tracked) {
  // For cancellation we need minimal ICS - just UID and METHOD:CANCEL
  // We use a dummy time since it's being cancelled anyway
  const now = new Date();
  const cancelDesc = "Cancelled: " + tracked.summary;
  const ics = buildICS({
    uid: tracked.uid,
    sequence: tracked.sequence + 1,
    method: "CANCEL",
    summary: CONFIG.WORK_CALENDAR_TITLE,
    description: cancelDesc,
    location: "",
    start: now,
    end: new Date(now.getTime() + 3600000),
    organizerEmail: Session.getActiveUser().getEmail(),
    attendeeEmail: CONFIG.WORK_EMAIL,
  });

  sendICSEmail(ics, "CANCEL", now, cancelDesc, tracked.summary);
}

/**
 * Build an ICS calendar string.
 */
function buildICS(params) {
  const lines = [
    "BEGIN:VCALENDAR",
    "VERSION:2.0",
    "PRODID:-//CalendarForwarder//EN",
    "METHOD:" + params.method,
    "BEGIN:VEVENT",
    "UID:" + params.uid,
    "SEQUENCE:" + params.sequence,
    "DTSTAMP:" + formatICSDate(new Date()),
    "DTSTART:" + formatICSDate(params.start),
    "DTEND:" + formatICSDate(params.end),
    "SUMMARY:" + escapeICS(params.summary),
    "DESCRIPTION:" + escapeICS(params.description),
  ];

  if (params.location) {
    lines.push("LOCATION:" + escapeICS(params.location));
  }

  lines.push("ORGANIZER;CN=Calendar Forwarder:mailto:" + params.organizerEmail);
  lines.push("ATTENDEE;RSVP=FALSE;PARTSTAT=ACCEPTED:mailto:" + params.attendeeEmail);

  // Show as busy
  lines.push("TRANSP:OPAQUE");
  lines.push("STATUS:" + (params.method === "CANCEL" ? "CANCELLED" : "CONFIRMED"));

  lines.push("END:VEVENT");
  lines.push("END:VCALENDAR");

  return lines.join("\r\n");
}

/**
 * Format a Date as an ICS datetime string (UTC).
 */
function formatICSDate(date) {
  return date.toISOString().replace(/[-:]/g, "").replace(/\.\d{3}/, "");
}

/**
 * Escape special characters for ICS text fields.
 */
function escapeICS(text) {
  if (!text) return "";
  return text
    .replace(/\\/g, "\\\\")
    .replace(/;/g, "\\;")
    .replace(/,/g, "\\,")
    .replace(/\n/g, "\\n");
}

/**
 * Send the ICS content as an email to the work address.
 * Includes the original event details in the email body.
 */
function sendICSEmail(icsContent, method, eventDate, eventDetails, originalTitle) {
  const subject = method === "CANCEL"
    ? "Cancelled: " + originalTitle
    : originalTitle + " - " + formatDateNice(eventDate);

  // Convert ICS-escaped newlines to real newlines for plain text body
  const detailsPlain = (eventDetails || "").replace(/\\n/g, "\n");
  // Convert ICS-escaped newlines to <br> for HTML body
  const detailsHtml = (eventDetails || "").replace(/\\n/g, "<br>");

  const plainBody = method === "CANCEL"
    ? "A previously forwarded personal calendar event has been cancelled.\n\n" + detailsPlain
    : detailsPlain;

  const htmlBody = method === "CANCEL"
    ? "A previously forwarded personal calendar event has been cancelled."
      + "<br><br>"
      + '<div style="padding:10px;background:#f5f5f5;border-left:3px solid #ccc;font-family:sans-serif;font-size:14px;">'
      + detailsHtml
      + "</div>"
      + '<br><small style="color:#999;">Auto-forwarded by Calendar Forwarder</small>'
    : '<div style="padding:10px;background:#f5f5f5;border-left:3px solid #ccc;font-family:sans-serif;font-size:14px;">'
      + detailsHtml
      + "</div>"
      + '<br><small style="color:#999;">Auto-forwarded by Calendar Forwarder</small>';

  GmailApp.sendEmail(CONFIG.WORK_EMAIL, subject, plainBody, {
    attachments: [
      Utilities.newBlob(icsContent, "text/calendar; method=" + method, "invite.ics"),
    ],
    htmlBody: htmlBody,
  });

  Logger.log("Sent " + method + " email to " + CONFIG.WORK_EMAIL + " for " + formatDateNice(eventDate));
}

// =============================================================================
// UTILITY FUNCTIONS
// =============================================================================

/**
 * Compute a hash of event fields we care about for change detection.
 * Even with syncToken, Google may return events where only irrelevant
 * fields changed (e.g., attendee RSVP). The hash lets us skip those.
 */
function computeEventHash(event) {
  const parts = [
    event.summary || "",
    event.description || "",
    event.location || "",
    event.start.dateTime || "",
    event.end.dateTime || "",
  ];
  const raw = parts.join("|");
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, raw);
  return digest.map(function (b) {
    return ("0" + (b & 0xff).toString(16)).slice(-2);
  }).join("");
}

/**
 * Format a date nicely for email subjects.
 */
function formatDateNice(date) {
  const days = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"];
  const months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun",
                  "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
  return days[date.getDay()] + " " + months[date.getMonth()] + " " +
    date.getDate() + ", " +
    formatTime12h(date);
}

/**
 * Format time in 12-hour format.
 */
function formatTime12h(date) {
  let hours = date.getHours();
  const minutes = date.getMinutes();
  const ampm = hours >= 12 ? "PM" : "AM";
  hours = hours % 12 || 12;
  const minStr = minutes < 10 ? "0" + minutes : "" + minutes;
  return hours + ":" + minStr + " " + ampm;
}

// =============================================================================
// MANUAL TOOLS - Run these from the Apps Script editor as needed
// =============================================================================

/**
 * View current state - what events are being tracked.
 */
function viewState() {
  const props = PropertiesService.getScriptProperties();
  const eventMap = JSON.parse(props.getProperty("eventMap") || "{}");
  const syncToken = props.getProperty("syncToken");

  Logger.log("Has syncToken: " + (syncToken ? "yes" : "no (will do full sync on next poll)"));
  Logger.log("Tracked events: " + Object.keys(eventMap).length);
  for (const [id, data] of Object.entries(eventMap)) {
    Logger.log("  " + id + " -> " + data.summary + " (seq: " + data.sequence + ")");
  }
}

/**
 * Force a full resync - clears syncToken and event tracking, then re-polls.
 * Useful if things get out of sync.
 */
function forceResync() {
  const props = PropertiesService.getScriptProperties();
  props.deleteProperty("syncToken");
  props.setProperty("eventMap", JSON.stringify({}));
  Logger.log("State cleared. Running full sync...");
  pollCalendar();
}
