# Changelog

## 1.2.0 - 2026-12-09

### Changed

- **Reportify no longer asks for full access to your Google Drive.** It used the `drive` permission (which Google classes as restricted) and now uses `drive.file`: it works only with the template files you pick in Google's file picker and the files and folder it creates itself (the reports and the reports folder), and it cannot list or search the rest of your Drive. The other permissions are unchanged and no new permission was added.
- The template file is now chosen in **Google's file picker**: in the Template Manager, click **Pick template file** and choose a Google Doc or Google Slides file. The picker opens inside the Template Manager, and the template's type (Doc or Slides) is taken from the picked file. Before saving, Reportify checks the file on the server: that it can open it, and that it is a Google Doc or Slides file of that type.
- **Templates saved by 1.1.0** were added from a pasted ID or link, which `drive.file` does not cover. Generating from one, on demand or on a schedule, now stops before anything is created (no folder, no copy, no email) with the message: Reportify cannot open the template file of "name". Open Template Manager and click "Pick file again" for this template. Pick the file once and the template works as before, with its sections.
- **Validate Setup** in the sidebar now checks the template file the way Generate does, so a template saved by 1.1.0 gets the same "Pick file again" message instead of passing.
- A template file Reportify cannot open gets a plain message ("Reportify can only use template files you pick. Click Pick template file and choose it.") instead of Google's error.
- A reports folder created by 1.1.0 may not open with `drive.file`. Reportify then creates a new folder with the same name and uses it from then on.

### Added

- **Pick file again** next to each saved template in the Template Manager (`updateTemplateSource`): it points the template at the file you pick, after the same checks as a new template, and refreshes its placeholders.
- The file picker needs two script properties that the add-on's publisher sets once: `PICKER_API_KEY` (an API key for the Google Picker API) and `PICKER_APP_ID` (the Google Cloud project number). Until they are set, the Template Manager says that the file picker is not set up yet; everything else works either way, including generating from templates that were already picked. See "Set up the file picker (once, by the publisher)" in the README.

### Removed

- Pasting a template's Drive link or file ID. With `drive.file`, Google only lets Reportify open files you pick, so a pasted ID would fail. Use **Pick template file**.
- The **Type** list of the Template Manager: the type comes from the picked file.

Everything else is unchanged: placeholders, conditional sections, the batch size, the reports folder setting, PDF email, schedules and the run log, the history and the settings.

## 1.1.0 - 2026-12-08

This version is built on the owner's August 2026 revision of Reportify (scheduling, conditional sections, run log, Template Manager, History and Settings dialogs) and compares to the original 1.0.0 below.

### Fixed

- The sidebar crashed on load: `getSheetData` returned `Date` objects, which cannot reach the sidebar (it received `null`). It now returns plain text only (headers, a row count and range details). Values are read as they are displayed in the sheet, so dates, currency and zeros appear in reports exactly as the user sees them; blank rows are not counted as records.
- Report names with data that contains `$` or `\` (for example `$1,200`, `C:\temp`) failed or lost text in Docs because `replaceText` treats them as references. They are escaped.
- Placeholders were replaced only in the body of a Doc, only with exactly the same capitalisation, and column names with characters such as `(` or `.` broke the pattern. Body, header and footer are merged, `{{name}}`, `{{ Name }}` and `{{NAME}}` all match, and column names are escaped.
- Slides were merged by rewriting each shape's text, which lost the formatting and treated `$&` in data as a pattern. Slides now use `replaceAllText`, which is literal and keeps formatting.
- Email used `GmailApp`, which needs the restricted `https://mail.google.com/` scope; the manifest asked for `gmail.send` instead, so every send failed with an authorisation error. Reportify now sends with `MailApp` and the `script.send_mail` scope. Line breaks in a subject can no longer add mail headers.
- `emailReports(reportIds, config)` was callable from the sidebar with any Drive file ID and any address (a way to mail out any file the user can read). It is now private: only the reports created in the current run are sent, each to the address in its own row.
- The manifest pinned the time zone to `Africa/Lagos`, and the schedule defaulted to the script's time zone. The manifest is `Etc/UTC`; all times shown (history, run log, next run) use the spreadsheet's own time zone, and a new schedule starts in it.
- The history kept up to 100 runs, each with every report, in one document property (limit 9 KB). Saving failed silently once it was full. The history now keeps the newest runs that fit, without row data; times are shown as text in the spreadsheet's time zone (the dialog formatted them in the browser's zone).
- The "Organize reports in a folder" box did nothing, and the Settings default batch size was never read by the sidebar. Reports are now saved in a Drive folder (name set in Settings, created once and reused) and the sidebar starts with the saved batch size.
- A run stopped at the batch size without saying so, and a long run could hit the 6-minute limit. The result now says how many rows were not turned into reports and why, and generation stops before the time limit.
- A run did not say which placeholders no column provides: they stayed in the report as `{{text}}` unnoticed. They are listed after a run and by Validate.
- Template IDs were built from the time in milliseconds (collisions); they use `Utilities.getUuid()`. Pasting a link to the Doc instead of its ID is accepted.
- Text written to the **Reportify Run Log** sheet could become a formula (`=...`); it is stored as text.
- The sidebar tab buttons used the browser's global `event`; analytics activity formatted times in the browser's zone; sidebar actions that failed on the server showed no reason.
- Emailing from the sidebar or from a schedule now asks for confirmation first (emails cannot be recalled).
- A leftover paragraph was left in a Doc where a conditional section marker stood alone on its line; it is removed.
- A schedule with a made-up time zone name is refused with a message.
- Saving or turning off a schedule deleted the same user's Reportify schedules in their other spreadsheets too (in an add-on, Apps Script lists a user's triggers from every spreadsheet). Only this spreadsheet's schedule is now replaced, counted or removed.

### Added

- Save generated reports in a Drive folder (default `Reportify Reports`, name set in Settings).
- A **Folder** setting next to the default batch size; the sidebar shows a link to the folder after a run.
- Rows not generated, unmatched placeholders and the email result are reported together after every run.
- `saveToFolder` for scheduled runs.
- Unit tests, browser flow tests, a test report, a README and a Marketplace listing.

### Changed

- The sidebar tab "Analytics" shows the time of each run as text in the spreadsheet's time zone and the average per run.
- Scopes: `script.send_mail` replaces `gmail.send`; `drive` stays (needed to copy a template chosen by ID, see the README).

### Removed

- The `Generate Reports` menu item, which only showed a message pointing to the sidebar; `include()`, `getVersion()` and `userTimeZone_()` (unused).
- Nothing of the owner's features was removed: scheduling, the run log, conditional sections, the Template Manager, History and Settings dialogs are all kept.

## 1.0.0

Original release: a Report Builder sidebar that merged rows of a sheet into Google Docs and Slides templates, with template storage, history, analytics, a settings object and an email option.
