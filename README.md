# Reportify

**Author:** [Isreal Oyarinde](https://github.com/Primus-Izzy)

Merge the rows of a Google Sheet into Google Docs or Google Slides templates: one personalised report per row, saved in your Drive, optionally emailed as a PDF, on demand or on a schedule.

## Features

- **Templates in Google Docs or Slides** with `{{column_name}}` placeholders. Placeholders match the column headers of your data, ignoring capitalisation and spaces inside the braces (`{{Client}}`, `{{ client }}`). In Docs the body, header and footer are merged.
- **One report per row.** Values are inserted as they appear in the sheet (dates, currency and zeros as displayed). Blank rows are skipped. Up to 50 reports per run (the default is set in Settings); the result tells you how many rows were left and which `{{placeholders}}` no column provides.
- **Template Manager** (Extensions > Reportify > Template Manager): pick the template's Doc or Slides file in Google's file picker, detect its placeholders, define conditional sections, choose a template's file again (**Pick file again**) and delete templates.
- **Conditional sections**: mark a block with `{{#section:Name}}` ... `{{/section:Name}}` in a Doc (or put `{{#section:Name}}` on a slide) and tie it to a range of the spreadsheet. When the range has no data rows the block is removed from the report, or replaced by text you choose.
- **Drive folder**: reports are saved in a folder in your Drive (default `Reportify Reports`; the name is set in Settings). The folder is created once and reused.
- **Email**: optionally send each report as a PDF to the address in its own row (any column whose header contains "email", or the column you name). Subject and message can use `{{placeholders}}`. Rows without a valid address are listed, not skipped silently.
- **Schedule**: daily, weekly or monthly runs of a template on a time-driven trigger, in a time zone you choose (the spreadsheet's by default). Each run, including skipped and failed runs, is written to the **Reportify Run Log** sheet.
- **Report History** and **Analytics**: the newest runs with links to their reports; template counts and usage.
- **Settings**: default batch size and Drive folder name, stored with the spreadsheet.

Not included: charts from the sheet are not embedded in reports (a chart you paste into the template stays exactly as it is), and the only outputs are Docs, Slides and PDF by email.

## What Reportify can open in your Drive

Reportify asks for the `drive.file` permission, not for access to your whole Drive. With it, Reportify can open the template files you pick in Google's file picker (Google's own window: you see your Drive there, Reportify does not) and the files and folder it creates itself: the reports and the reports folder. It cannot list or search the rest of your Drive.

So there is no box for a Drive link or file ID: pick the template file instead. Google gives Reportify access to the file you pick only, and the picker shows Google Docs and Slides files only.

## Install

Google Workspace Marketplace: coming soon.

### Try it from source

**Without tools**

1. Create a spreadsheet and open Extensions > Apps Script.
2. Copy each file from `src/` into the project (`Code.gs`, `Sidebar.html`, `TemplateManager.html`, `History.html`, `Settings.html`) and replace the manifest: Project Settings > "Show appsscript.json in editor", then paste `src/appsscript.json`.
3. Save and reload the spreadsheet. Extensions > Reportify appears; the first use asks for permission.
4. To add templates, set up the file picker (below). Until then the Template Manager says that the file picker is not set up yet.

**With clasp**

1. `npm install`
2. `npm run deploy -- login`
3. `npm run deploy -- setup`
4. `npm run deploy -- push`
5. In the Apps Script editor choose Deploy > Test deployments > Install.
6. Set up the file picker (below).

### Set up the file picker (once, by the publisher)

The picker is Google's: it needs an API key and the number of the Google Cloud project behind the script. They are kept in **script properties**, never in the code, so they are not in this repository.

1. Give the Apps Script project a standard Google Cloud project: in the editor, **Project Settings > Google Cloud Platform (GCP) Project > Change project**, and enter the project number. The default project cannot enable APIs. Google asks you to set up the project's OAuth consent screen first.
2. In that Cloud project, enable the **Google Picker API** (APIs & Services > Library).
3. Create an **API key** (APIs & Services > Credentials > Create credentials > API key) and restrict it to the Google Picker API.
4. In the Apps Script editor, **Project Settings > Script properties > Add script property**:
   - `PICKER_API_KEY`: the API key;
   - `PICKER_APP_ID`: the Cloud project number (shown on the project's dashboard; digits only).
5. Reload the spreadsheet, open **Extensions > Reportify > Template Manager** and click **Pick template file**: Google's picker opens inside the Template Manager and shows your Google Docs and Slides files.

If the app ID does not match the project whose OAuth client the script uses, the picker still opens but Google does not give Reportify access to the picked file; Reportify then says it can only use files you pick and points to `PICKER_APP_ID`.

Everything except picking a file works without this set-up, including generating from templates that were already picked.

## Usage

1. Make a template in Google Docs or Slides and write placeholders such as `{{Client}}` and `{{Amount}}` where the data belongs. The column headers in the first row of your data are the placeholder names.
2. Open Extensions > Reportify > Template Manager.
3. Add the template: click **Pick template file** and choose the Doc or Slides file in Google's file picker (Reportify takes the type from the file), click Detect Placeholders, give it a name and click Save Template.
4. Open Extensions > Reportify > Open Report Builder. Check the data range (leave it empty for the whole sheet, or enter one such as `A1:E100` including the header row), choose the template and click Validate Setup to see placeholders without a matching column.
5. Choose the batch size, whether to save the reports in the Reportify folder, and whether to email them, then click Generate Reports. Links to the reports appear in the list.
6. To run automatically, open the Schedule tab, choose the template, sheet, range, frequency, hour and time zone, and click Save & Enable. Check results in the Reportify Run Log sheet (Extensions > Reportify > Open Run Log). A schedule runs under your account; you can Disable it at any time.
7. Report History shows earlier runs and Settings holds the default batch size and the folder name.

**Templates added with version 1.1.0** were added from a pasted ID or link, which `drive.file` does not cover. Validate Setup and Generate Reports then show the message below, and generating stops before anything is created: *Reportify cannot open the template file of "name". Open Template Manager and click "Pick file again" for this template.* Click **Pick file again** next to the template in the Template Manager and choose its file once; the template keeps its name, sections and schedule. A reports folder created by 1.1.0 may not open either: Reportify then creates a new folder with the same name.

## Permissions

| Scope | Why |
|---|---|
| `spreadsheets.currentonly` | Reads the data you point at, reads the ranges of conditional sections, and writes the Reportify Run Log sheet, in the current spreadsheet only. |
| `script.container.ui` | The menu, the sidebar and the dialogs, including Google's file picker in the Template Manager. |
| `documents` | Opens the Google Docs template you picked and the copies Reportify makes, and replaces the placeholders in the copies. |
| `presentations` | The same for Google Slides. |
| `drive.file` | Opens only the template files you pick in Google's file picker, copies them, creates the reports folder and saves the copies in it, and exports a report it created to PDF for email. It gives no access to the rest of your Drive: Reportify cannot list or search other files. The picker also uses your sign-in (an access token passed to Google's picker in the Template Manager) to show you your Drive; Reportify does not store or log it. |
| `script.send_mail` | Sends report PDFs with `MailApp`, only when you tick "Email reports" and only to the address in each row. It is not Gmail access: it cannot read mail. |
| `script.scriptapp` | Creates and removes the time-driven trigger for a schedule. At most one trigger is created for each user and spreadsheet. |

## Privacy

Everything stays in your Google account. Reportify reads your spreadsheet, copies your template in Drive and writes the merged copies there; templates, settings, history and the schedule are stored in the spreadsheet's document properties (the schedule and the folder ID in your user properties). The history keeps report names, links and counts, never the rows. Email is sent through Google (`MailApp`). The file picker is Google's own (loaded from `apis.google.com` and shown from `docs.google.com`): it shows your Drive to you, and Reportify receives only the ID, name and type of the file you pick. Reportify calls no service outside Google.

## Development

```
npm test            # static checks, runtime smoke tests and unit tests
npm run test:ui     # sidebar and dialogs in headless Chromium
npm run check       # static check report
```

Layout: `src/` (the add-on), `test/` (unit tests; `reportify-fakes.mjs` fakes Docs and Slides, which the shared mock does not model, and puts a model of the `drive.file` scope in front of the mock's Drive), `test-ui/` (browser tests, with a stand-in for Google's file picker), `tools/` (shared test tooling), `specs/` (the owner's design documents).

## Contributing

Issues and pull requests are welcome on GitHub: https://github.com/Primus-Izzy/Reportify. Website: https://primus-izzy.github.io/Reportify/

## License

MIT
