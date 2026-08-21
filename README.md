# KAVACH Attention Job Card System

Google Apps Script web app for logging, tracking and closing KAVACH failure job
cards, bound to a Google Sheet. Also carries a live **Work Clearance** board so
NMS can see which engineers are on site and hold loco movement accordingly.

| File | Role |
| --- | --- |
| `code.js` | Apps Script backend (`Code.gs` in the editor) |
| `index.html` | Web app frontend, served by `doGet()` |

## Deploying

1. Open the bound Apps Script project for the spreadsheet.
2. Paste `code.js` into `Code.gs` and `index.html` into `index.html`.
3. **Deploy → Manage deployments → Edit → New version → Deploy.**
   Apps Script serves the last deployed *version* — code changes are not live on
   the `/exec` URL until you cut a new version.

## Spreadsheet layout

### Section sheets (one tab per section, e.g. `WR1`, `SECR`)
Sections are discovered at runtime from the spreadsheet's own tabs — every tab is
treated as a section **except** the reserved ones listed in `RESERVED_SHEET_NAMES`
(`Gmail`, `Gmail_Shed`, `WorkClearance`, `WorkTypes`) and the legacy `Sheet1`.
New sections can be registered from the app UI; no code change is needed.

Column order is defined once in the `COLS` map in `code.js` — that map is the
single source of truth, so a reordered sheet only needs `COLS` updated.

Columns 1–31: `JOB_NO, DATE, SECTION_NAME, STATION, LOCO_NO, LOCO_TYPE,
LOCO_SHED, REPORTED_BY, TIME_OF_ISSUE, CAUSE, DESC_FAILURE, FAILURE_IN,
SHED_COL_L, SHED_COL_M, SHED_COL_N, STATION_TESTING, STATION_OBSERVATIONS,
STATION_WORK_ATTENTION, ATTENTION_DATE, ATTENTION_TIME, EMP_ID, NAME,
DESIGNATION, REMARKS, (25 reserved/blank), REPORTED_TIMESTAMP,
LAST_UPDATED_TIMESTAMP, LAST_UPDATED_BY, NOTIFIED_FLAG, ESCALATED_FLAG,
REMINDER_SENT_FLAG`.

### `Gmail` — station contacts (STCAS routing)
`Section Name | Station Name | Station | Incharge Name | Mail 1 | Mail 2 | Mail 3`

Matched on **Section Name + (Station Name or Station)**. A row with
`Section Name = CONTROL OFFICE` is reserved for escalation recipients.

### `Gmail_Shed` — loco shed contacts (LTCAS routing)
`Section Name | Loco Shed | Incharge Name | Mail 1 | Mail 2 | Mail 3`

Matched on **Loco Shed only** — the Section Name column is ignored for routing
and may stay `-`.

### `WorkClearance` / `WorkTypes`
Created automatically on first use; no manual setup required.

These two tabs can live in a **separate spreadsheet** from the job cards — handy
when NMS needs the work board but not access to every job card. Run one of these
once from the Apps Script editor:

| Function | Effect |
| --- | --- |
| `createWorkClearanceSpreadsheet()` | Creates "KAVACH Work Clearance" and points the app at it. Logs the URL. |
| `setWorkClearanceSpreadsheetId(idOrUrl)` | Points at a sheet you already made. Accepts a full URL or bare id. |
| `getWorkClearanceSpreadsheetInfo()` | Reports where work data is currently stored. |
| `clearWorkClearanceSpreadsheetId()` | Reverts to the bound job card spreadsheet. |

With nothing configured it falls back to the bound spreadsheet. Using a separate
spreadsheet needs the broader Sheets/Drive scope, so Apps Script will ask you to
re-authorize the first time you run one of these.

## Notification & escalation

- A new case emails the matching station or shed contacts once, on creation.
- `checkEscalations()` runs on a time trigger (install once via
  `installEscalationTrigger()`): it sends a reminder to the same contacts at
  `REMINDER_PERCENT` of the threshold, then escalates to Control Office at 100%.
- Tune with `setEscalationThresholdMinutes(n)` and `setReminderPercent(n)`.

## Access control

Editing a closed case and downloading its PDF require the override password,
verified **server-side** (`verifyOverridePassword`) so it never reaches the
browser. Only `OWNER_EMAIL` may change it, via the Settings menu or
`setOverridePassword()`.
