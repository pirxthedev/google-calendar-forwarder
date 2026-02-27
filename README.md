# Google Calendar Forwarder

A Google Apps Script that automatically forwards events from your personal Google Calendar to your work Outlook/Exchange calendar as ICS invites.

## Why?

If your workplace uses Outlook/Exchange and your personal life runs on Google Calendar, keeping your work calendar up to date with personal commitments is tedious. This script watches your personal calendar and sends ICS invite emails to your work address so events automatically appear as calendar blocks — no manual copying required.

## How It Works

- Polls your personal Google Calendar on a configurable interval (default: every 5 minutes)
- Uses Google's [syncToken](https://developers.google.com/calendar/api/guides/sync) for efficient incremental sync — only fetches changes, not your entire calendar
- Sends ICS invite emails to your work address so events show up natively in Outlook
- Sends updates when events change and cancellations when events are deleted
- Filters to only forward events during your workday hours on workdays
- Only forwards shared/multi-attendee events (e.g., family appointments), skipping events you created solo
- Shows a generic title (e.g., "HOLD: Personal/Family") on your work calendar to keep details private

## Setup

### 1. Create the Apps Script project

1. Go to [script.google.com](https://script.google.com) and click **New Project**
2. Delete the placeholder code and paste the contents of `CalendarForwarder.js`
3. In the left sidebar, click **+** next to **Services** and add **Google Calendar API**

### 2. Configure

Edit the `CONFIG` object at the top of the script:

| Setting | Default | Description |
|---------|---------|-------------|
| `WORK_EMAIL` | `"you@yourcompany.com"` | Your work email where invites will be sent |
| `CALENDAR_ID` | `"primary"` | Calendar to watch. Use `"primary"` or a specific calendar ID |
| `WORKDAY_START_HOUR` | `7` | Start of your workday (24h format) |
| `WORKDAY_END_HOUR` | `18` | End of your workday (24h format) |
| `WORK_DAYS` | `[1,2,3,4,5]` | Days to forward (0=Sun, 6=Sat) |
| `WORK_CALENDAR_TITLE` | `"HOLD: Personal/Family"` | Title shown on your work calendar |
| `POLL_INTERVAL_MINUTES` | `5` | How often to check for changes |
| `LOOKAHEAD_DAYS` | `60` | How far ahead to sync on initial full sync |

To find a calendar ID: Google Calendar → Settings → click the calendar → **Integrate calendar** section.

### 3. Run setup

1. In the Apps Script editor, select the `setup` function from the dropdown and click **Run**
2. Grant the requested permissions (Calendar read access and Gmail send access)
3. The script will create a time-based trigger and perform an initial sync

That's it. Check the **Executions** log to verify it's running.

## Manual Tools

These functions can be run from the Apps Script editor:

- **`viewState()`** — See which events are currently being tracked
- **`forceResync()`** — Clear all state and re-sync from scratch
- **`teardown()`** — Remove all triggers and clear state (full uninstall)

## How Updates and Cancellations Work

The script tracks each forwarded event with a unique ICS UID and sequence number. When an event changes (time, title, location, description), it sends an updated ICS invite with an incremented sequence number, which Outlook interprets as an update to the existing calendar entry. When an event is deleted or moved outside workday hours, it sends a METHOD:CANCEL ICS to remove it from your work calendar.

## Limitations

- **Polling, not push**: There's a delay of up to your poll interval before changes appear. Google Apps Script doesn't support Calendar push notifications.
- **All-day events are skipped**: Only timed events are forwarded.
- **Single calendar**: Watches one calendar. To watch multiple calendars, deploy multiple script instances.
- **Gmail sending limits**: Google Apps Script has [daily email quotas](https://developers.google.com/apps-script/guides/services/quotas) (typically 100/day for free accounts, 1500/day for Workspace).

## License

MIT
