# Reportify

**Author:** [Isreal Oyarinde](https://github.com/Primus-Izzy)

Merge the rows of a Google Sheet into Google Docs or Google Slides templates: one personalised report per row, saved in your Drive, optionally emailed as a PDF, on demand or on a schedule.

## Features

- **Templates in Google Docs or Slides** with `{{column_name}}` placeholders. Placeholders match the column headers of your data, ignoring capitalisation and spaces inside the braces (`{{Client}}`, `{{ client }}`). In Docs the body, header and footer are merged.
- **One report per row.** Values are inserted as they appear in the sheet (dates, currency and zeros as displayed). Blank rows are skipped. Up to 50 reports per run (the default is set in Settings); the result tells you how many rows were left and which `{{placeholders}}` no column provides.
- **Template Manager** (Extensions > Reportify > Template Manager): add a template from the ID or the link of a Doc or Slides file, detect its placeholders, define conditional sections and delete templates.
- **Conditional sections**: mark a block with `{{#section:Name}}` ... `{{/section:Name}}` in a Doc (or put `{{#section:Name}}` on a slide) and tie it to a range of the spreadsheet. When the range has no data rows the block is removed from the report, or replaced by text you choose.
- **Drive folder**: reports are saved in a folder in your Drive (default `Reportify Reports`; the name is set in Settings). The folder is created once and reused.
- **Email**: optionally send each report as a PDF to the address in its own row (any column whose header contains "email", or the column you name). Subject and message can use `{{placeholders}}`. Rows without a valid address are listed, not skipped silently.
- **Schedule**: daily, weekly or monthly runs of a template on a time-driven trigger, in a time zone you choose (the spreadsheet's by default). Each run, including skipped and failed runs, is written to the **Reportify Run Log** sheet.
- **Report History** and **Analytics**: the newest runs with links to their reports; template counts and usage.
- **Settings**: default batch size and Drive folder name, stored with the spreadsheet.

Not included: charts from the sheet are not embedded in reports (a chart you paste into the template stays exactly as it is), and the only outputs are Docs, Slides and PDF by email.

## Install

Google Workspace Marketplace: coming soon.

### Try it from source

**Without tools**

1. Create a spreadsheet and open Extensions > Apps Script.
2. Copy each file from `src/` into the project (`Code.gs`, `Sidebar.html`, `TemplateManager.html`, `History.html`, `Settings.html`) and replace the manifest: Project Settings > "Show appsscript.json in editor", then paste `src/appsscript.json`.
3. Save and reload the spreadsheet. Extensions > Reportify appears; the first use asks for permission.

**With clasp**

1. `npm install`
2. `npm run deploy -- login`
3. `npm run deploy -- setup`
4. `npm run deploy -- push`
5. In the Apps Script editor choose Deploy > Test deployments > Install.

## Usage

1. Make a template in Google Docs or Slides and write placeholders such as `{{Client}}` and `{{Amount}}` where the data belongs. The column headers in the first row of your data are the placeholder names.
2. Open Extensions > Reportify > Template Manager.
3. Add the template: paste its ID or link, pick Doc or Slides, click Detect Placeholders, give it a name and click Save Template.
4. Open Extensions > Reportify > Open Report Builder. Check the data range (leave it empty for the whole sheet, or enter one such as `A1:E100` including the header row), choose the template and click Validate Setup to see placeholders without a matching column.
5. Choose the batch size, whether to save the reports in the Reportify folder, and whether to email them, then click Generate Reports. Links to the reports appear in the list.
6. To run automatically, open the Schedule tab, choose the template, sheet, range, frequency, hour and time zone, and click Save & Enable. Check results in the Reportify Run Log sheet (Extensions > Reportify > Open Run Log). A schedule runs under your account; you can Disable it at any time.
7. Report History shows earlier runs and Settings holds the default batch size and the folder name.

## Permissions

| Scope | Why |
|---|---|
| `spreadsheets.currentonly` | Reads the data you point at, reads the ranges of conditional sections, and writes the Reportify Run Log sheet, in the current spreadsheet only. |
| `script.container.ui` | The menu, the sidebar and the dialogs. |
| `documents` | Opens the Google Docs template and the copies Reportify makes, and replaces the placeholders in the copies. |
| `presentations` | The same for Google Slides. |
| `drive` | Copies your template file (chosen by its ID), creates the reports folder and saves copies in it, and exports a report to PDF for email. This is a restricted scope: `drive.file` only covers files an add-on created itself, so it cannot copy a template you pick by ID. Public Marketplace publication needs Google's security assessment for this scope. |
| `script.send_mail` | Sends report PDFs with `MailApp`, only when you tick "Email reports" and only to the address in each row. It is not Gmail access: it cannot read mail. |
| `script.scriptapp` | Creates and removes the time-driven trigger for a schedule. At most one trigger is created for each user and spreadsheet. |

## Privacy

Everything stays in your Google account. Reportify reads your spreadsheet, copies your template in Drive and writes the merged copies there; templates, settings, history and the schedule are stored in the spreadsheet's document properties (the schedule and the folder ID in your user properties). The history keeps report names, links and counts, never the rows. Email is sent through Google (`MailApp`). Reportify calls no external service.

## Development

```
npm test            # static checks, runtime smoke tests and unit tests
npm run test:ui     # sidebar and dialogs in headless Chromium
npm run check       # static check report
```

Layout: `src/` (the add-on), `test/` (unit tests; `reportify-fakes.mjs` fakes Docs and Slides, which the shared mock does not model), `test-ui/` (browser tests), `tools/` (shared test tooling), `specs/` (the owner's design documents).

## Contributing

Issues and pull requests are welcome on GitHub: https://github.com/Primus-Izzy/Reportify. Website: https://primus-izzy.github.io/Reportify/

## License

MIT
