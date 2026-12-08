# Reportify

**Author:** [Isreal Oyarinde](https://github.com/Primus-Izzy)

## 1. Summary

Reportify is a Google Sheets add-on that generates Google Docs and Google Slides
reports by merging spreadsheet rows into a template. One report is produced per
data row. Reports can be emailed to an address held in the row itself, and the
whole thing can be put on an Apps Script time-driven schedule.

## 2. What the add-on actually does

### Template-based generation
* Templates are Google Docs or Google Slides files that you already own. You
  register one by pasting its Drive file ID into the Template Manager.
* Placeholders are written `{{Column Name}}` and are replaced with the value in
  the matching column of each data row.
* **Detect Placeholders** reads the template and lists the placeholders it
  contains, so you can check them against your headers before running.

### Bulk generation
* The Report Builder sidebar reads the active sheet (or an explicit A1 range),
  and generates one report per row up to a batch size you choose. The hard
  ceiling is 50 reports per run.
* Every generated report is a copy of the template saved in your Google Drive.
* Failures are reported per row, in the sidebar and in the history, alongside
  the successes. The count shown is the number of reports actually created.

### Email distribution
* Optional. When enabled, each report is exported to PDF and emailed via
  `GmailApp` to the address in the row's recipient column (auto-detected from a
  header containing "email", or named explicitly).
* Rows with no usable address are counted as skipped and named back to you
  rather than dropped silently. Email sending uses your own Gmail quota.

### Scheduled runs
* Schedules are real Apps Script **time-driven triggers**, created with
  `ScriptApp.newTrigger('runScheduledReportify').timeBased()`. Daily, weekly
  (you pick the weekday) and monthly (you pick a day between 1 and 28) are
  supported, at an hour you choose.
* **The schedule runs in a timezone you choose.** The default is
  `Session.getScriptTimeZone()`; the spreadsheet's own zone and a list of IANA
  zones are offered, and the chosen zone is passed to
  `ClockTriggerBuilder.inTimezone()`. The sidebar always states, in words, the
  zone a schedule runs in.
* The trigger runs **under the authorisation of whoever installed it**, using
  that account's Apps Script and Gmail quotas, and only while that
  authorisation is valid.
* **Timing is approximate by design.** Apps Script fires hourly/daily triggers
  inside a window around the requested hour, not at an exact minute. The
  sidebar says so rather than implying to-the-minute delivery.
* Saving a schedule deletes this project's existing report triggers first, so
  repeated saves cannot leave duplicates behind. Disabling deletes the trigger
  via `ScriptApp.deleteTrigger` and forgets the settings.
* The status shown in the sidebar is read back from
  `ScriptApp.getProjectTriggers()` on every refresh — not from a stored flag.
  If settings exist with no matching trigger, it says exactly that and warns
  that nothing will run; if a trigger exists with no settings, it says that too.

### Run log
* Every run — scheduled or started from the menu — appends one row to a sheet
  named **Reportify Run Log**, recording:
  the timestamp (written with `Utilities.formatDate` in the schedule's
  timezone), the timezone, the trigger id or "manual run", the schedule
  description, the outcome, a detail line, the names of the files produced, the
  sections that were omitted, and the error text on failure.
* Outcomes are `Generated`, `Generated with errors`, `Skipped` or `Failed`.
  A run that produced nothing is never logged as a success. Reasons that get
  logged as `Skipped` include: no schedule saved, the template was deleted, the
  data range held no rows, and the document lock was already held.
* Generation is wrapped in try/catch and the caught error text is written to
  the log verbatim.
* A `LockService` document lock stops two overlapping runs from writing the
  same report; a run that cannot take the lock is logged as skipped with that
  reason.
* The date format used in the log is a user choice: `yyyy-MM-dd` (default),
  `dd/MM/yyyy` or `MM/dd/yyyy`.
* Clearing the log asks for confirmation naming the sheet and the row count.

### Conditional sections
* A section is a block of a template bound to a range in your spreadsheet.
  In a Doc, wrap it between paragraphs containing `{{#section:Name}}` and
  `{{/section:Name}}`. In Slides, put `{{#section:Name}}` on the slide.
* Sections are configured per template in the Template Manager: the sheet and
  range to test, whether the first row is a header, whether the section is
  conditional, and what to do when the range resolves to no data rows.
* When a conditional section's range has no data rows, the default behaviour is
  to **omit the section entirely** — markers, heading and body all removed. The
  alternative, which you have to select deliberately, keeps the section and
  shows placeholder text you write yourself. There is no automatic
  "no data" stand-in.
* Section decisions are made once per run and recorded in the run log's
  *Sections Omitted* column, with the reason (row count and range).
* **Check Against Data** evaluates the sections against the sheet as it stands
  now and reports the real row counts, so you can see what a run would drop.

## 3. Technical notes

* **Backend:** Google Apps Script (V8), using `DocumentApp`, `SlidesApp`,
  `DriveApp`, `GmailApp`, `ScriptApp`, `LockService` and `PropertiesService`.
* **Frontend:** HTML Service — a sidebar (Report Builder, with Generate,
  Schedule and Analytics tabs) plus three dialogs: Template Manager, Report
  History and Settings.
* **Storage:** template definitions, generation history, user settings and the
  schedule configuration live in this spreadsheet's document properties. The
  run log lives in the `Reportify Run Log` sheet.

### Key server functions

| Function | Purpose |
| --- | --- |
| `runScheduledReportify(e)` | The trigger handler. Runs with no UI. |
| `runScheduledReportNow()` | Menu item: runs the saved schedule immediately. |
| `createReportSchedule(config)` | Validates, replaces triggers, installs one. |
| `disableReportSchedule()` | Deletes the trigger and the saved settings. |
| `getScheduleStatus()` | Live state, read from `ScriptApp.getProjectTriggers()`. |
| `getScheduleSetupData()` | Templates, sheets, timezones, weekdays, formats. |
| `getScheduleRunLog(limit)` | Recent run-log rows, newest first. |
| `clearScheduleRunLog()` | Guarded erase of the run-log rows. |
| `openRunLog()` | Opens (creating if needed) the run-log sheet. |
| `generateReports(id, range, options)` | The one generation path, shared by manual and scheduled runs. |
| `updateTemplateSections(id, sections)` | Saves a template's conditional sections. |
| `previewTemplateSections(id)` | Evaluates sections against current data. |

### OAuth scopes

Declared in `appsscript.json`, and each one is used:

* `spreadsheets.currentonly` — reading the data and writing the run log
* `script.container.ui` — the sidebar and dialogs
* `documents` / `presentations` — reading templates and editing generated files
* `drive` — copying template files
* `gmail.send` — emailing generated reports
* `script.scriptapp` — creating, reading and deleting the time-driven trigger

## 4. Limits worth knowing

* Apps Script's document/presentation creation and Gmail sending quotas apply
  per account, per day.
* A single run has a 6-minute execution limit; large batches will hit it before
  the 50-report ceiling if the templates are big.
* Trigger firing is windowed, not exact.
* Monthly schedules are limited to days 1–28 so that they fire in every month.
