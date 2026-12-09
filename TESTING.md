# Reportify test report

Version 1.2.0, tested 2026-12-09. Version 1.2.0 replaces the restricted `drive` permission with `drive.file` and lets the user choose the template file in Google's file picker (see the next section). The sections from "Version 1.1.0" on are the report of the first full review and are kept as they were: their test totals and limitations describe 1.1.0.

## Version 1.2.0: drive.file and Google's file picker

### What changed

- **Scope:** the manifest asks for `drive.file` instead of `drive`; no other scope changed. `marketplace.json` lists exactly the manifest's scopes, with new reasons for `drive.file` (and small wording changes for `script.container.ui`, `documents` and `presentations`), new data-use lines about the picker and the token, and `apis.google.com` and `docs.google.com` as external services (Google's own).
- **Template Manager** (800x600 dialog): the "Template document ID" box and the Type list are gone. **Pick template file** opens Google's picker inside the same dialog: a `DocsView` limited to the Google Docs and Google Slides types, one file, folders shown for browsing but not pickable, no navigation pane or title bar, with the token, API key and app ID from `getPickerConfig()`, `setOrigin(google.script.host.origin)` and `setSize(798, 598)` (the dialog size, passed to the page with template scriptlets, minus 2 pixels). After a pick the file name is shown as text, the type is taken from the MIME type, and the ID is kept in memory for Detect Placeholders and Save Template. `api.js` loads with `onload` and `onerror`; a failed load is retried on the next click. Errors and the "not set up" message are shown as text and the buttons work again. The token is used only for `setOAuthToken`; it is never shown, logged or stored.
- **`getPickerConfig()`** reads the script properties `PICKER_API_KEY` and `PICKER_APP_ID` (trimmed). If either is missing or blank it throws exactly: "The file picker is not set up yet. The add-on's publisher needs to add PICKER_API_KEY and PICKER_APP_ID to the script properties (see PUBLISHING.md)." Nothing else depends on it.
- **Server checks** (`checkTemplateFile_`, used by `createReportTemplate`, `validateTemplateConfig` and `updateTemplateSource`): the file ID must match `/^[A-Za-z0-9_-]{10,}$/` (links and other text are refused before Drive is asked), `DriveApp.getFileById` must open it (with `drive.file` this is true only for picked files and files Reportify created), its MIME type must match the template type, and DocumentApp or SlidesApp must open it. Every failure gets a plain message; Drive's own error is never shown. `extractFileId_` (link parsing) is gone, and `extractPlaceholders` accepts only a file ID.
- **Templates saved by 1.1.0:** `generateReports` opens the template file with DriveApp before it reads data or creates anything (`openTemplateSource_`), and reuses that file for every row. A template whose file does not open fails the run with: Reportify cannot open the template file of "name". Open Template Manager and click "Pick file again" for this template. No folder, copy, email or history entry is created, and the usage count does not change. A scheduled run logs the same message as Failed.
- **Pick file again** (one per saved template) opens the picker and calls the new `updateTemplateSource(templateId, fileId)`: the template ID must be a saved `template_...` ID, the file passes the same checks as a new template (with the template's own type), and `sourceId` and the placeholders are updated under the document lock. Name, description, sections, usage and schedule are kept.
- **Validate Setup** in the sidebar calls the new `getTemplatePlaceholders(templateId)` instead of reading the template through DocumentApp: the template ID must be a saved `template_...` ID, the file is opened with DriveApp first (`openTemplateSource_`, as generation does), then the placeholders are read. A 1.1.0 template therefore gets the same "Pick file again" message from Validate Setup as from Generate, instead of passing. (DocumentApp alone would pass it: the `documents` scope opens any Doc the user can open.)
- **Nothing else needs wider Drive access.** DriveApp is used only for `getFileById` (the template, and the report copy for the PDF), `getFolderById` (the reports folder Reportify created) and `createFolder`; nothing lists or searches Drive. Copies are made by Reportify, so `drive.file` covers them, their PDF export and the folder. A scheduled run uses the same user's grant. A reports folder saved by 1.1.0 that no longer opens is replaced by a new folder with the same name.
- **Version** 1.2.0 in `REPORTIFY_VERSION` (shown in About, which now also says what Reportify can open in Drive) and in the CHANGELOG. The listing's screenshot set-up now creates an example Doc and saves a template from it (an invented ID would be refused).

### How it was tested

| Suite | Command | Result |
|---|---|---|
| Static checks | `npm run check` | 0 errors, 0 warnings |
| Static + runtime smoke + unit tests | `npm test` | 56 tests, 56 pass, 0 fail (`reportify.test.mjs` 41, `smoke.test.mjs` 12, `static.test.mjs` 3) |
| Browser tests (headless Chromium) | `npm run test:ui` | 13 tests, 13 pass, 0 fail (`reportify-flows.test.mjs` 8; `ui.test.mjs` 1 test with 4 pages) |

- **drive.file model.** `restrictToPickedFiles(rt)` in `test/reportify-fakes.mjs` (adapted from FileFlow's `restrictToPickedItems`) puts a proxy in front of the mock's `DriveApp`, which can open everything. `getFileById` and `getFolderById` open only the files the test "picked" and the files and folders the script created (`createFolder`, `createFile`, `makeCopy`); anything else throws Drive's "No item with the given ID could be found..." error. Calls that list or search Drive are refused and recorded, and every Drive call is logged so tests can check what was asked and in which order. Template files made by the tests are the user's own (created through the full DriveApp), so Reportify can open them only once they are picked. Every unit test and the browser flow tests run with this model.
- **New unit tests** (`test/reportify.test.mjs`):
  - static: the manifest's exact scope list (with `drive.file`, without `drive`); `marketplace.json` scopes equal the manifest's, in order; the external services are exactly `apis.google.com` and `docs.google.com`; no Drive listing or search call, Drive REST call or `UrlFetchApp` in `src/`; DriveApp methods are only `getFileById`, `getFolderById` and `createFolder`; no API key or token strings; `getOAuthToken` in one place, and no `console`, `Logger`, `setProperty` or `CacheService` call in `getPickerConfig`; no log line mentions the token; the dialog loads `api.js` with `onload` and `onerror`, builds the picker with the token, key, app ID, origin and size, has no `console`, `localStorage`, `sessionStorage` or cookies, uses `config.token` only to check that it is there and for `setOAuthToken`, sets the picked name with `textContent` and has no ID or Type field;
  - `getPickerConfig`: neither property, only the key, only the app ID, a blank key and a blank app ID all give the exact message; values are trimmed; after a whole round (picker config, template, generation with email, schedule, scheduled run, Template Manager) the token is in no log, alert, page, email, property, sheet or history entry, and the script properties hold only the two values;
  - everything except the picker (generation, schedule, scheduled run, the sidebar and the dialogs) works with no picker properties;
  - templates from a picked Doc and a picked Slides file; a file that was not picked (and a deleted one) gets the plain message, not Drive's, and nothing is saved, and once picked the same file is accepted; Slides as a Doc, a Doc as Slides and a picked PDF are refused by type; a link, short text, spaces, HTML, a leading space, a trailing newline, a path, a number, an array, an object and `true` get the "not a Drive file ID" message, missing values the "pick first" message, and Drive is never asked;
  - `updateTemplateSource`: a picked file updates `sourceId` and placeholders and keeps everything else, and generation then uses the new file; an unknown template ID or a malformed one (`list`, `null`, an object), values that are not file IDs (a link, short text, a number, an object), a missing file ID, a file that was not picked and a file of the other type are refused with the template unchanged, and Drive is not asked about values that are not IDs; the write happens while the document lock is held;
  - a 1.1.0 template: generation with folder and email on fails with the exact message, Drive is asked only for the template file, and no copy, folder, email, history entry or saved folder ID is created and the usage count stays the same; a template whose `sourceId` is a link gets the same message without a Drive call; after Pick file again (the same file) generation works; a file deleted after it was picked gets the same message;
  - a picked template: the template file is opened first, then the folder is created, then three copies are made from the template; the two PDFs come from the copies and are emailed; the folder is reused on the next run; no Drive listing call; a reports folder saved by 1.1.0 that does not open is replaced;
  - Validate Setup (`getTemplatePlaceholders`): a 1.1.0 template gets the exact "Pick file again" message (Drive is asked only for that file); a deleted template, `list` (the stored list of template IDs), other keys, an empty string, a number, `null` and an object are refused as not found; a template whose `sourceId` is a link gets the message without asking Drive; after Pick file again it returns the placeholders;
  - scheduled runs: a picked template generates three reports and emails two PDFs from a weekly schedule; a 1.1.0 template is logged as Failed with the plain message and creates nothing, then generates after Pick file again;
  - the Template Manager is an 800x600 modal with the size on the page, the `api.js` tag and the Pick button, no scriptlet left and no ID field; About shows v1.2.0 and the Drive text; `REPORTIFY_VERSION` equals the CHANGELOG's newest version.
- **Browser flow tests** (`test-ui/reportify-flows.test.mjs`) run the Template Manager at its real 800x600 size against a stand-in for Google's `api.js` and picker (the one from OCRExtract's tests: same names and constants, every call recorded, `window.__pick(action, docs)` answers like the picker). Picking a file in the stand-in also grants access to it in the drive.file model.
  - Pick a Doc named `<img src=x onerror=window.__xss=1> Letter`: the exact picker call list (Docs and Slides MIME types, folders not selectable, list mode, `navHidden`, no title bar, the token, `test-picker-key`, app ID `123456789012`, origin `https://docs.google.com`, size 798x598, no multi-select), the name shown as text with no element created and no script run, the type "Google Doc", Detect Placeholders, Save (saved with type `doc`, the picked ID and the placeholders); a Slides pick saves type `slides`; a fresh token is fetched for each pick and never appears in the page or the console; Delete works.
  - Not set up: the exact message as text, the picker not built, the button usable again; after the properties are set the next click opens the picker. Cancel keeps the picked file, the type and the form, and makes no server call (opening the picker only fetched the picker config). With `api.js` blocked: the load message as text, a retry loads it again, and once it loads the pick and the save work.
  - Pick file again on a 1.1.0 template: a Slides file named `<img src=x onerror=window.__xss=2> deck` is refused with the server's message shown as text (no element, no script, template unchanged); then a Doc is accepted, the success message names the template and the file, the list reloads, the template's file and placeholders are updated and generation works.
  - Should the picker return another kind of file (a PDF), the page shows "Pick a Google Doc or a Google Slides file." as an error, keeps no file, lets the user pick again and saves nothing.
  - Validate Setup in the sidebar on a 1.1.0 template named `Old <b>invoice</b>`: the exact "Pick file again" message as text (no element made from the name), one `getTemplatePlaceholders` call with the template ID, nothing created.
  - The existing sidebar, History and Settings flows run with the drive.file model too. No page errors, console errors, unexpected server errors or unsendable values are allowed.

### Mutation check

Each fault was put into the code on its own, the tests were run, and the file was restored from a copy (checked by SHA-256). All 23 were caught.

| # | Fault | Caught by |
|---|---|---|
| 1 | `getPickerConfig` without the missing-properties check | unit: getPickerConfig; unit: everything works without the properties; UI: "not set up" |
| 2 | An invalid ID accepted (the file ID pattern not anchored, so a link passes) | unit: only a Drive file ID is accepted; unit: Pick file again refusals |
| 3 | The DriveApp access check skipped (a refused `getFileById` ignored) | unit: a file that was not picked; unit: Pick file again refusals |
| 4 | The MIME type check skipped | unit: type mismatch; unit: Pick file again refusals; UI: Pick file again with a Slides file |
| 5 | The token logged by `getPickerConfig` (`console.log` of the config) | unit: static drive.file test; unit: getPickerConfig round trip |
| 5b | The token logged in the dialog (`console.log(config)` in `showPicker`) | unit: static drive.file test; UI: pick a Doc (token in the console) |
| 6 | The `drive` scope put back in the manifest | unit: static drive.file test (`npm run check` stays at 0 errors and 0 warnings: the shared checker accepts `drive` for DriveApp) |
| 7 | Drive's raw error shown for a 1.1.0 template | unit: 1.1.0 template; unit: deleted file; unit: scheduled 1.1.0 run |
| 8 | No access check before copying (each row opens the template after the folder is created) | unit: 1.1.0 template; unit: picked generation order; unit: deleted file; unit: scheduled 1.1.0 run |
| 8b | The access check moved after the reports folder is created | the same four tests |
| 9 | `innerHTML` for the picked name | unit: static; UI: pick a Doc (element created, script ran) |
| 10 | `setOrigin` removed | unit: static; UI: pick a Doc (call list) |
| 11 | `updateTemplateSource` without validation | unit: Pick file again (both tests); UI: Pick file again with a Slides file |
| 12 | `marketplace.json` scopes out of step with the manifest | unit: static drive.file test |
| 13 | `setAppId` removed | unit: static; UI: pick a Doc |
| 14 | Multi-select enabled | UI: pick a Doc (call list) |
| 15 | `updateTemplateSource` writing without the document lock | unit: the lock test |
| 16 | Picker properties not trimmed (a blank key accepted) | unit: getPickerConfig |
| 17 | Cancel clears the picked file | UI: not set up, blocked api.js and Cancel |
| 18 | Save sends a fixed type instead of the picked file's | UI: pick a Doc, then Slides |
| 19 | The `api.js` `onerror` handler removed | unit: static; unit: Template Manager dialog; UI: blocked api.js |
| 20 | The picker size not fitted to the dialog | unit: static; UI: pick a Doc |
| 21 | Generation asks Drive for any `sourceId` (no ID check first) | unit: 1.1.0 template |

In review, ten more faults were tried the same way. Nine were caught at once; "the dialog treats any picked file type as a Doc" was not (the server refuses such a file when the template is saved, so nothing broke), and the PDF assertion above was added, after which it was caught too:

| Fault | Caught by |
|---|---|
| Validate Setup without the DriveApp check | unit: Validate Setup |
| Validate Setup accepts any record key (so `list` is read as a template) | unit: Validate Setup |
| The sidebar's Validate Setup back on `extractPlaceholders` (DocumentApp only) | UI: Validate Setup on a 1.1.0 template |
| The MIME type check skipped | unit: type mismatch; unit: Pick file again refusals |
| The picker config handed out before it is set up | unit: getPickerConfig; unit: everything works without the properties |
| `innerHTML` for the picked name | UI: pick a Doc |
| `innerHTML` for the picker status | UI: Pick file again with a Slides file |
| The dialog treats any picked file type as a Doc | UI: pick a Doc, then Slides, then a PDF |
| `setAppId` removed | UI: pick a Doc (call list) |
| The Pick button stays enabled while a picker is open | UI: pick a Doc; UI: Pick file again |

### Mock gaps (the mock is unchanged; worked around in the tests)

- The mock's `DriveApp` opens every file: it has no `drive.file` rules. The tests use the `restrictToPickedFiles` model above. It encodes Google's documented rules as we understand them; the mock cannot show that real Drive behaves this way (see Known limitations).
- The mock's `DocumentApp` (and the Docs and Slides fakes) open any ID. In real Apps Script the `documents` and `presentations` scopes also open any file the user can access, which is why the access check uses DriveApp, the same service that copies the file.
- Google's picker cannot load in the tests (all network requests are blocked); the flow tests use the stand-in described above. Its names and constants are the ones OCRExtract and FileFlow use.
- The test bridge for `google.script.run` passes a server error to the failure handler as `error.message`; the real format of that message was not checked.
- `ScriptApp.getOAuthToken()` returns a fixed `mock-oauth-token`, which the tests look for everywhere it must not be.
- The lock test wraps the mock's `LockService` and the document properties to see whether the lock is held when the template is written.

### Known limitations

- **Not verified against real Google services.** The Picker calls were written from memory and from the patterns in OCRExtract and FileFlow; none of them ran against Google's real `api.js` here: `gapi.load('picker', {callback, onerror, timeout, ontimeout})`, `google.picker.DocsView(ViewId.DOCS)` with `setMimeTypes`, `setIncludeFolders`, `setSelectFolderEnabled` and `setMode(DocsViewMode.LIST)`, `PickerBuilder` with `addView`, `enableFeature(Feature.NAV_HIDDEN)`, `hideTitleBar`, `setOAuthToken`, `setDeveloperKey`, `setAppId`, `setOrigin`, `setSize`, `setCallback`, `build().setVisible(true)`, and the `Response`, `Action` and `Document` constants. The manual checklist covers them.
- **Drive behaviour under `drive.file` that the mock cannot show:** that `DriveApp.getFileById` refuses a file that was not picked even though the `documents` scope lets DocumentApp open it; that a picked file can be copied into the folder Reportify created and the copy exported to PDF; that the grant from the picker holds in time-driven trigger runs; whether templates and the reports folder from 1.1.0 still open after the script moves to a standard Cloud project (the code assumes they may not); Drive's exact error text.
- The picker needs the publisher's set-up: a standard Cloud project with the Google Picker API, an API key, and the script properties `PICKER_API_KEY` and `PICKER_APP_ID`. Until then no template can be added; generation from templates that were already picked works.
- A template saved by 1.1.0 needs Pick file again once. Until then Validate Setup and Generate both show the "Pick file again" message.
- A template file that was deleted, moved out of reach or hit by a passing Drive error gets the same "Pick file again" message: Reportify cannot tell these apart and does not show Drive's error.
- A reports folder created by 1.1.0 that does not open is replaced by a new folder with the same name; the old folder and its reports stay in Drive.
- Which files the picker lists (My Drive, Shared with me, shared drives) was not checked against Google. `setEnableDrives(true)` is not used, so files in shared drives may not appear.
- Pick file again shows both Docs and Slides files; a file of the other type is refused with a message.
- If `PICKER_APP_ID` is wrong, Google is expected not to give Reportify access to the picked file (not verified). Save and Pick file again would then say that Reportify can only use files you pick, and point the publisher to `PICKER_APP_ID`.

### Manual checklist for 1.2.0 (real Google Sheets)

1. **Picker set-up.** Install the test deployment before setting anything: the consent screen asks for access only to the specific Drive files used with the app, not the whole Drive. Template Manager > Pick template file shows the "not set up" message. Set up the picker as in the README (standard Cloud project, Google Picker API, an API key restricted to it, `PICKER_API_KEY` and `PICKER_APP_ID`), reload, and click Pick template file: Google's picker fills the Template Manager, shows only Google Docs and Slides files (and folders to open), and lets you pick one file. Press its Cancel button once: nothing changes.
2. **A Doc template.** Pick a Google Doc with placeholders in the body, header and footer: its name and "Google Doc" appear. Detect Placeholders, name it, Save Template: it is listed with Pick file again.
3. **A Slides template.** Pick a Google Slides file: "Google Slides" appears; save it.
4. **Generate.** In Open Report Builder generate from each template with "Save the reports in the Reportify folder" on: the reports open, the folder is created, the templates are unchanged.
5. **Email a PDF.** Put two of your own addresses in the data's email column and generate again with "Email reports after generation" on: both PDFs arrive and open.
6. **A 1.1.0 template.** In a spreadsheet with a template saved by 1.1.0, generate from it: the message "Reportify cannot open the template file of ..." appears and no folder or copy is created. In the Template Manager click Pick file again for it and pick the same file: "... now uses the file ..." appears. Generate again: it works, with its sections.
7. **A scheduled run.** Schedule a picked template for the next hour (with email to yourself) and use the menu's Run Scheduled Report Now: the Reportify Run Log shows Generated, the reports exist and the email arrives. Then leave it for a real trigger run, which must also show Generated.
8. **Wrong app ID.** Set `PICKER_APP_ID` to another number, pick a file and save: the message about files you pick and `PICKER_APP_ID` appears. Restore the right number.
9. **No token in sight.** With the browser's developer tools open while picking, the console shows no token, and the Template Manager's page source has no token.

## Version 1.1.0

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
