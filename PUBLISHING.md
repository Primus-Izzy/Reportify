# Publishing Reportify on the Google Workspace Marketplace

This guide takes Reportify from this repository to a public listing on the
[Google Workspace Marketplace](https://workspace.google.com/marketplace). Steps 1 to 3 are done once
per Google account; the rest once per add-on. Google's reference:
[Publish an add-on](https://developers.google.com/workspace/add-ons/how-tos/publish-add-on-overview),
[Configure the Marketplace SDK](https://developers.google.com/workspace/marketplace/enable-configure-sdk),
[Create a store listing](https://developers.google.com/workspace/marketplace/create-listing).

**OAuth verification needed:** yes, sensitive-scope verification (free; Google asks for a demo video and it typically takes up to about 10 days).
Check the classification Google shows for each scope on the consent screen's Data Access page; it is authoritative.

## 1. Prepare your computer (once)

1. Install [Node.js](https://nodejs.org) 22 or later and [Git](https://git-scm.com).
2. Turn on the Apps Script API for your Google account: <https://script.google.com/home/usersettings>.
3. In this folder: `npm install`, then `npm run deploy -- login` (opens a browser to sign in).

## 2. Website and domain (once for all add-ons)

The listing needs a homepage, privacy policy, terms of service and support URL. They are already
written for Reportify and served by GitHub Pages:

| Page | URL |
|---|---|
| Homepage | https://primus-izzy.github.io/Reportify/ |
| Privacy policy | https://primus-izzy.github.io/Reportify/privacy.html |
| Terms of service | https://primus-izzy.github.io/Reportify/terms.html |
| Support | https://github.com/Primus-Izzy/Reportify/issues |

They are published from the `Primus-Izzy.github.io` repository (Settings > Pages > Deploy from
branch `main`, folder `/`). For the OAuth consent screen, Google must see that you own the domain:
in [Google Search Console](https://search.google.com/search-console) add the URL-prefix property
`https://primus-izzy.github.io/`, choose *HTML file* verification, and put the downloaded file in `publish/site-extra/` of
the GSheet-Addons repository (the website is rebuilt from that repository each time it is published,
so a file committed straight to `Primus-Izzy.github.io` would be removed). Once the website has been
published again with the file, press Verify. One verification covers all add-ons.

## 3. Create the Apps Script project

```bash
npm run deploy -- setup
npm run deploy -- push
```

`setup` creates a standalone Apps Script project called "Reportify" and writes `.clasp.json`
(keep it; it is ignored by git). To try the add-on before publishing: `npm run deploy -- open`, then
in the Apps Script editor **Deploy > Test deployments > Install**, open any spreadsheet and use
**Extensions > Reportify**.
The file picker works only after step 4, which sets it up.

## 4. Google Cloud project

1. In the [Google Cloud console](https://console.cloud.google.com/projectcreate) create a project
   named `reportify`. Note its **project number** (Dashboard).
   Publishing needs this *standard* project; the default one Apps Script creates cannot be used.
2. In the Apps Script editor: **Project Settings > Google Cloud Platform (GCP) Project > Change
   project**, paste the project number, and confirm.
3. The file picker. Reportify asks only for the files people pick with the Google Picker, so it needs
   the Picker API and two script properties:
   - **APIs & Services > Library**: enable **Google Picker API**.
   - **APIs & Services > Credentials > Create credentials > API key**. Edit the key and, under
     **API restrictions**, choose *Restrict key* and select only **Google Picker API**. This key is
     sent to people's browsers with the picker, so it must not be able to call anything else.
   - In the Apps Script editor: **Project Settings > Script properties > Add script property**, add
     `PICKER_API_KEY` (the API key) and `PICKER_APP_ID` (the project number from step 1). Script
     properties stay in your Apps Script project and are not part of this repository.

## 5. OAuth consent screen (Google Auth Platform)

In the Cloud console open **Google Auth Platform** (formerly *OAuth consent screen*):

- **Branding**: App name `Reportify` (50 characters max, must not contain "Google"); user support
  email; app logo `docs/assets/logo-120.png`; app homepage, privacy policy and terms links from the
  table above; authorized domain `primus-izzy.github.io`; developer contact email.
- **Audience**: User type **External**, then **Publish app** so the status is *In production* (an app
  left in *Testing* or set to *Internal* is a common rejection reason).
- **Data access**: add exactly these scopes (the same list as `src/appsscript.json`):

| Scope | What users see | Justification to paste |
|---|---|---|
| `https://www.googleapis.com/auth/spreadsheets.currentonly` | View and manage the spreadsheet you use the add-on in | Reads the data the user points at and the ranges of conditional sections, and writes the Reportify Run Log sheet, in the spreadsheet where the add-on is used. |
| `https://www.googleapis.com/auth/script.container.ui` | Display and run third-party web content in prompts and sidebars inside Google applications | Shows the Reportify menu, the sidebar and the Template Manager (with Google's file picker), History and Settings dialogs inside Google Sheets. |
| `https://www.googleapis.com/auth/documents` | See, edit, create, and delete your Google Docs documents | Opens the Google Docs template the user picked and the copies Reportify makes, and replaces the placeholders in the copies (body, header and footer). |
| `https://www.googleapis.com/auth/presentations` | See, edit, create, and delete your Google Slides presentations | Opens the Google Slides template the user picked and the copies Reportify makes, and replaces the placeholders in the copies. |
| `https://www.googleapis.com/auth/drive.file` | See, edit, create, and delete only the specific Google Drive files the add-on uses | Lets the add-on open only the Google Docs or Slides template files the user picks in Google's file picker in the Template Manager, and the files and folder it creates: it copies the picked template, creates the reports folder and saves the copies in it, and exports a report it created to PDF for email. It cannot list or search the user's Drive. The user's access token is passed to Google's picker in the Template Manager so that the picker can show the user's Drive; it is not stored or logged. |
| `https://www.googleapis.com/auth/script.send_mail` | Send email as you | Sends the report PDFs with MailApp when the user ticks Email reports, only to the address in each row. It gives no access to the user's mailbox. |
| `https://www.googleapis.com/auth/script.scriptapp` | Allow the add-on to run when you are not present (triggers) | Creates and removes the single time-driven trigger of a schedule (one per user and spreadsheet). |

- **Verification**: submit the app for verification. Record a short screen video (unlisted YouTube
  link) that shows installing Reportify, the consent screen with the scopes above, and each feature
  that uses them.
  You can configure the Marketplace listing while verification is pending, but cannot publish until
  it is approved.

## 6. Google Workspace Marketplace SDK

1. **APIs & Services > Library**: enable **Google Workspace Marketplace SDK**.
2. Create a version to publish:
   ```bash
   npm run deploy -- release "Reportify 1.2.0"
   ```
   It prints the **Script ID** and **version number**.
3. Marketplace SDK > **App Configuration**:
   - App visibility: **Public**. This choice is permanent.
   - Installation settings: Individual + Admin install.
   - App integration: **Google Workspace add-on > Editor add-on > Sheets add-on**: enter the Script
     ID and the version number.
   - OAuth scopes: the same scopes as in step 5.
   - Developer information: name, website `https://primus-izzy.github.io/Reportify/`, email.
4. Marketplace SDK > **Store Listing**:

| Field | Value |
|---|---|
| App name | Reportify |
| Short description (200 characters max) | Turn each row of a sheet into a personalised Google Doc or Slides report from a template. Save them in Drive, email them as PDFs, or run on a schedule. |
| Detailed description | the `description` text in `marketplace.json` (copy below) |
| Category | Office applications |
| Application icon 128x128 | `docs/assets/icon-128.png` |
| Application icon 32x32 | `docs/assets/icon-32.png` |
| Card banner 220x140 | `docs/assets/banner-220x140.png` |
| Screenshots (1280x800) | `docs/assets/screenshot-1.png`; add real screenshots from your own spreadsheets too |
| Terms of service URL | https://primus-izzy.github.io/Reportify/terms.html |
| Privacy policy URL | https://primus-izzy.github.io/Reportify/privacy.html |
| Support URL | https://github.com/Primus-Izzy/Reportify/issues |

Detailed description to paste:

```text
Reportify merges the rows of a Google Sheet into a Google Docs or Google Slides template. Write placeholders such as {{Client}} and {{Amount}} in the template, point Reportify at your data, and it creates one report per row, saved in a Drive folder of your choice.

Values are inserted as they are displayed in the sheet, so dates, currency and zeros look the same in the report. Reportify tells you which placeholders have no matching column and how many rows were left over when a run is limited by the batch size, and it never changes the template itself.

Conditional sections let a report drop a block (a Doc section or a slide) when a range in the spreadsheet is empty, or show a text you choose instead. Reports can be emailed as PDFs to the address in each row, after a confirmation, and rows without a valid address are listed.

A daily, weekly or monthly schedule runs a template on a time-driven trigger in the time zone you choose, and every run is recorded in a Reportify Run Log sheet, including runs that were skipped or failed. A history of recent runs, simple analytics and settings for the default batch size and the Drive folder are included.

Everything stays inside your Google account. Reportify does not ask for access to your whole Drive: it works only with the template files you pick in Google's file picker and the reports and the folder it creates, and it cannot list or search the rest of your Drive. It uses no service outside Google, and email goes through Google.

Features:
- One Google Doc or Slides report per spreadsheet row, from a template with {{column}} placeholders
- Placeholders ignore capitalisation and spacing; Docs body, header and footer are merged
- Values appear as displayed in the sheet (dates, currency, zeros); blank rows are skipped
- Template Manager: pick the template file in Google's file picker, detect placeholders, define sections, delete
- Conditional sections that drop out (or show your text) when their spreadsheet range is empty
- Reports saved in a Drive folder you name; the folder is created once and reused
- Optional PDF email to the address in each row, with a confirmation and a list of rows without an address
- Daily, weekly or monthly schedule in the time zone you choose, with a Reportify Run Log sheet
- Run summary: rows left over, placeholders without a column, sections omitted, email result
- Report history with links, analytics, and settings for batch size and folder

How to use:
1. Make a template in Google Docs or Slides and write placeholders such as {{Client}} and {{Amount}} that match the column headers in the first row of your data.
2. Open Extensions > Reportify > Template Manager, click Pick template file and choose the Doc or Slides file in Google's file picker, click Detect Placeholders, name the template and click Save Template.
3. Open Extensions > Reportify > Open Report Builder, check the data range (empty means the whole sheet) and select the template.
4. Click Validate Setup to see placeholders without a matching column, then choose the batch size, the Drive folder and email options.
5. Click Generate Reports; links to the new reports appear in the list.
6. To run automatically, open the Schedule tab, choose the template, frequency, hour and time zone and click Save & Enable; read results in the Reportify Run Log sheet.
7. Open Report History and Settings from the Extensions > Reportify menu.

Reportify is free and open source: https://github.com/Primus-Izzy/Reportify
```

5. Press **Publish**. Google reviews the listing (and the OAuth verification if needed) and emails
   you the result.

## 7. Releasing updates

```bash
npm test && npm run test:ui
npm run deploy -- release "What changed"
```

Then change the version number on the Marketplace SDK **App Configuration** page and save. Do not
create a new *deployment* for updates; editor add-ons are published by version number.
