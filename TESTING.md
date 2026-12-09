# Reportify test report

Version 1.1.0, tested 2026-12-08. This version is built on the owner's August 2026 revision (`/home/user/gsheet/Reportify`). No earlier reviewed version of Reportify existed, so this is the first full review; all tests and documents were written for it.

## What the owner's version had already fixed

Compared with the January original: the four dialogs whose HTML was missing now exist (TemplateManager, History, Settings; the Scheduler became the Schedule tab of the sidebar), the sidebar escapes sheet text (`escapeHtml`), the email option is wired to the generation, scheduling is real (a time-driven trigger, a run log sheet, a status that compares saved settings with the real triggers), conditional sections exist, `onInstall` and a confirmation before erasing the run log were added, and `getUiSafe_` keeps unattended runs from calling the UI. All of that is kept.

## Bugs still present in the owner's version (all fixed)

Line numbers refer to the owner's `Code.gs` and `Sidebar.html`.

| # | Where | Symptom | Fix |
|---|---|---|---|
| 1 | `Code.gs:161-195` `getSheetData` | Returned `getValues()` including `Date` objects and every data row; `google.script.run` turns a result containing a `Date` into `null`, so the sidebar crashed on load (`data.rangeInfo` of null). The row count (`numRows - 1`) counted blank rows. | Returns plain text only: headers, `rowCount` (blank rows excluded), range details. Values are read with `getDisplayValues()`, so reports show what the sheet shows. |
| 2 | `Code.gs:567` | `body.replaceText('{{key}}', value)`: the header text went into a regular expression (`(`, `.`, `+` in a column name broke or matched wrongly), matching was case and spacing sensitive, only the body was merged (not header or footer), and `$` or `\` in a value (`$1,200`, `C:\temp`) is a reference in the replacement and fails or loses text. | `placeholderPattern_` escapes the name and matches `{{ name }}` in any case; body, header and footer are merged; `escapeReplacement_` escapes `$` and `\`. |
| 3 | `Code.gs` slides branch of `generateSingleReport` | Each shape's text was read, rewritten with `new RegExp('{{' + key + '}}')` and put back with `setText`, which lost the formatting and treated `$&` in data as a pattern; the unescaped header could break the expression. | `Presentation.replaceAllText`, which is literal and keeps formatting. |
| 4 | `Code.gs:772-800`, `appsscript.json` | `GmailApp.sendEmail` needs the restricted `https://mail.google.com/` scope but the manifest asked for `gmail.send`, so every send failed with an authorisation error. | `MailApp.sendEmail` with `script.send_mail`. |
| 5 | `Code.gs:772` `emailReports` | Public, so any sidebar (or a script on the page) could call it with any Drive file ID and any address, which mails out any file the user can read. | Private `sendReportEmail_`, called only for the reports created in the same run, each to the address in its own row. A subject with line breaks is flattened. |
| 6 | `appsscript.json`, `Code.gs:945-1008, 1054, 1298, 1399, 1586` | `timeZone` was `Africa/Lagos` and the schedule, the run log and the next-run text defaulted to the script's time zone. | Manifest `Etc/UTC`; `spreadsheetTimeZone_()` is the default everywhere, and every time shown is formatted in it. The owner's time zone selector is kept. |
| 7 | `Code.gs:646-670`, `History.html:139` | The history kept 100 runs with every report in one document property (limit 9 KB): once full, saving failed silently (the error was caught) and the history stopped updating. Times were formatted in the browser's zone. | Compact entries (counts and the first 10 report links, no row data), newest runs that fit in 8,000 characters, under the document lock; times are text in the spreadsheet's zone. |
| 8 | `Sidebar.html:618, 1171` | "Organize reports in a folder" was sent to the server and ignored (a control that does nothing). | Reports are saved in a Drive folder (name in Settings, created once, reused); the sidebar links to it; scheduled runs honour the same choice. |
| 9 | `Sidebar.html` batch select | Always started at 25; the saved default batch size in Settings was never read there. | The sidebar loads the saved default. |
| 10 | `Code.gs:446-520` | A run stopped silently at the batch size (and could hit the 6-minute limit mid-way). Placeholders without a column stayed in the report as `{{text}}` without a word. | The result reports `notProcessed` and why, stops before 270 s, and lists unmatched placeholders; Validate Setup warns about them. |
| 11 | `Code.gs:212` | Template IDs were the time in milliseconds. | `Utilities.getUuid()`. A pasted link to the template is accepted. |
| 12 | `Code.gs:1399-1410` | `appendRow` of text to the run log: text starting with `=`, `+`, `-` or `@` (for example an error message or trigger id) could become a formula. | Every cell is written as text (leading apostrophe). |
| 13 | `Sidebar.html:933-938` | `switchTab` used the browser's global `event`. | The tab buttons carry `data-tab`. |
| 14 | `Sidebar.html` many handlers | Failure messages showed no reason ("Error loading templates"). | The server's message is shown. |
| 15 | `Sidebar.html` | Emailing every report happened without a confirmation. | A confirmation names the number of reports (also when saving a schedule that emails). |
| 16 | `Code.gs:2068` | The `Generate Reports` menu item only showed a message. | Removed; `include`, `getVersion` and `userTimeZone_` were unused and are removed too. |
| 17 | `Code.gs` `applyDocSections_` | A marker on a line of its own left an empty paragraph in the report. | The empty paragraph is removed. |
| 18 | `Code.gs` `normaliseScheduleConfig_` | The check for a time zone relied on `Utilities.formatDate` alone. | A name format check is added first; a zone Apps Script refuses in `inTimezone` is reported to the user as an error (not verified against the real service: see the manual checklist). |
| 19 | `Code.gs:1183` `scheduleTriggers_` | In an add-on, `getProjectTriggers()` lists the user's triggers from every spreadsheet, and the schedule code matched on the handler name alone: saving or turning off a schedule in one spreadsheet deleted the same user's Reportify schedules in all their other spreadsheets, and the status counted them. | A trigger counts only if it is the one whose ID was saved for this spreadsheet, or Apps Script lists it among this spreadsheet's own triggers (`getUserTriggers`). A test keeps another spreadsheet's schedule through save, status and turn-off. |

No bug was found that could not be fixed, and none of the owner's features was removed.

## How it was tested

| Suite | Command | Result |
|---|---|---|
| Static checks (syntax, sidebar/server wiring, menu handlers, API typecheck, manifest scopes, XSS heuristics) | `npm run check` | 0 errors, 0 warnings |
| Static + runtime smoke + unit tests | `npm test` | 40 tests, 40 pass, 0 fail |
| Browser tests (headless Chromium) | `npm run test:ui` | 10 tests, 10 pass, 0 fail |
| The owner's checkers (`/home/user/gsheet/tools`, run on `src/`) | see below | all clean |

- **Unit tests** (`test/reportify.test.mjs`, 25 tests) run the server code in the mock runtime with the fake Docs and Slides of `test/reportify-fakes.mjs`. They cover: the menu in `AuthMode.NONE` without storing anything; `getSheetData` sent through `callFromClient` (a `Date` would arrive as `null`), blank rows, a bad range, an empty header row, a missing sheet; templates (link or ID, validation, list, delete); placeholder extraction (body, header, footer, duplicates, section markers ignored); generation (body, header, case and spacing, a placeholder without a column, the template untouched, values as displayed); `$` and `\` in data; the batch size, the rows left over and the saved default; the Drive folder reused across runs and renamed in Settings; Slides; a missing template file (the row fails with its number, the run continues); email (MailApp only, a PDF per valid row, the invalid address listed, a line break in the subject flattened, nothing sent unless asked); conditional sections (omitted, kept, placeholder text, slides, preview); the history (newest first, spreadsheet time zone, bounded to 9 KB, no row data); settings (reading writes nothing, validation); the schedule (one trigger per user and document, replaced on save, the same user's schedule in another spreadsheet never replaced, counted or removed, spreadsheet time zone, removed on disable, invalid hour, day, zone and template); a scheduled run (generated, logged once, text kept as text), skipped runs; the dialogs open; the manifest (UTC, `script.send_mail`, no Gmail scope, no `GmailApp` in the code).
- **Browser flow tests** (`test-ui/reportify-flows.test.mjs`, 5 tests) drive the real pages at the 300 px sidebar width with `google.script.run` wired to the server code: data and template selection, Validate Setup, generation with email (confirmation text, links, rows left over, unmatched placeholders, folder link, emails sent, a declined confirmation sends nothing, analytics time text), a bad and a good range, the Schedule tab (the spreadsheet zone is the default, one trigger after saving twice, an email confirmation, Disable), Template Manager (detect, save, delete, an unreadable file), the History dialog and the Settings dialog (a batch size of 60 is refused, a valid save is stored). No page errors, console errors, failed server calls or unsendable values are allowed.
- **Generic tests** (`test/static.test.mjs`, `test/smoke.test.mjs`, `test-ui/ui.test.mjs`) are shared with every add-on: syntax, wiring, every menu item, every button clicked in every dialog.

## The owner's checkers

All run with the final `src/` as `layout/Reportify`: `wiring`, `smoke`, `ux`, `xss`, `honesty`, `callgraph`, `scopes`, `apisig`, `run`, `idtest`, `crud`, `formula`, `injection`, `undo`, `finance`, `logic`, `tz`, `locale`, `silent`, `stub`, `dead`, `blast`, `preview`, `addon`: 0 findings in every one. Where they disagree with ours: the owner's `scopes` checker accepts `gmail.send` for `GmailApp`, but `GmailApp` needs `https://mail.google.com/` (restricted); MailApp with `script.send_mail` is correct, so Reportify uses it.

## Mock gaps worked around

- The shared mock stubs `DocumentApp` (an empty body, no `replaceText`) and has no `SlidesApp`; the tests install small fakes in the VM (`reportify-fakes.mjs`) that model only what Reportify calls. Their `replaceText` follows the Java replacement rules (`\x` literal, `$n` group, a bare `$` is an error). That the real service follows the same rules is an assumption; see the manual checklist.
- The mock does not copy the content of a file on `makeCopy`; the fakes clone the template content on copy.
- `Utilities.formatDate` in the mock accepts an unknown time zone name; the code validates the name format itself and the test uses an obviously invalid name.
- The mock returns empty PDF blobs; the tests check that one PDF is attached per mail, not its contents.
- The mock holds a single spreadsheet, so the cross-spreadsheet test marks its other trigger as belonging to another spreadsheet. As in an add-on, the mock's `ScriptApp.getUserTriggers(spreadsheet)` returns only the triggers made in that spreadsheet, while `getProjectTriggers()` returns them all; manual check 7 confirms the real behaviour.

## Known limitations

- A run creates at most 50 reports and stops before the Apps Script limit of 6 minutes; the result says which rows remain (run again on those rows).
- Time-driven triggers run within a window around the chosen hour, not at an exact minute. A scheduled run has no one to answer a prompt, so it never asks.
- The `drive` scope is restricted (see the README); Marketplace publication needs Google's security assessment for it.
- Placeholders in text boxes or drawings of a Doc are not merged (body, header, footer and tables are).
- Charts are not embedded in reports.

## Manual checklist for real Google Sheets

1. Install, open a new spreadsheet: Extensions > Reportify appears before any use (`onInstall`/`onOpen` in AuthMode.NONE). Every menu item gives visible feedback.
2. Make a Doc with `{{Client}}`, `{{Amount}}` and `{{Due}}` in the body, header and footer; make a sheet with a client named `Smith & Sons <b>`, an amount of `$1,200`, a value `C:\temp` and a date. Generate: the copies show the values as displayed, the template is unchanged. This also confirms the `replaceText` escaping assumption (`$` and `\` appear as typed, no error).
3. Repeat with a Slides template: formatting is kept.
4. Set the spreadsheet locale and time zone to a different region than the script's; check the dates in the report and the times in History and the run log use the spreadsheet zone.
5. Generate more than the batch size: the message names the rows left over. Rename the folder in Settings: a new folder is used next time; the old one stays.
6. Email: with two rows (your own two addresses), tick Email reports and confirm; both arrive with a PDF. A row with no address is listed, not sent.
7. Schedule: save a daily schedule for the next hour; Extensions > Apps Script > Triggers shows exactly one trigger for `runScheduledReportify`. Save again: still one. After the hour a row appears in Reportify Run Log. Disable: the trigger is gone. Then save a schedule in a second spreadsheet and disable the one in the first: the second spreadsheet's schedule is still listed and still runs. Have a second Google account install the add-on in the same file and confirm it gets its own trigger.
8. Conditional section: a section tied to an empty range disappears from the Doc; with rows it stays. Check the paragraph spacing around it.
9. A cell value starting with `=` in the data appears in the report as text; the run log shows an error text starting with `=` as text.
10. Save a schedule with an unusual zone from the list (for example Asia/Kolkata): it is accepted and the trigger shows it.
11. History after many runs: still lists the newest runs (the property stays under 9 KB).
12. Open all dialogs in a browser window narrower than 800 px; the sidebar is 300 px wide.
