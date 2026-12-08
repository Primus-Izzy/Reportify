# Reportify

**Author:** [Isreal Oyarinde](https://github.com/Primus-Izzy)

## 1. Summary

Reportify is a Google Sheets add-on that automates the creation of reports in Google Docs and Google Slides. It allows you to merge data from a Google Sheet into a template, creating personalized documents and presentations for each row of data. This is ideal for generating things like monthly client reports, project status updates, or personalized sales proposals.

## 2. Core Features

*   **Template-Based Generation:**
    *   Create templates in Google Docs and Google Slides with placeholders for your data (e.g., `{{client_name}}`, `{{sales_amount}}`).
    *   The add-on will merge data from your Google Sheet into these templates.
*   **Chart & Narrative Integration:**
    *   Embed charts from your Google Sheet directly into your reports.
    *   Combine charts with narrative text to create comprehensive and easy-to-understand reports.
*   **Bulk Generation:**
    *   Generate a separate document or presentation for each row of data in your sheet.
*   **Email Distribution:**
    *   Automatically email the generated reports to a list of recipients.

## 3. Technical Stack

*   **Backend:** Google Apps Script, using the `Docs` and `Slides` Advanced Services, as well as the `Gmail` API.
*   **Frontend:** A sidebar built with HTML Service for managing templates and running the report generation process.
*   **Templates:** Google Docs and Google Slides will be used for the report templates.
*   **Data Storage:** All data will be stored in the user's Google Sheet. Template configurations will be stored in `PropertiesService`.

## 4. Implementation Roadmap

### Phase 1: Core Document Generation (MVP)
*   Implement the core functionality of generating Google Docs from a Google Sheet template.
*   Create a simple sidebar UI for selecting the template and the data range.

### Phase 2: Slides Generation
*   Add support for generating Google Slides presentations.

### Phase 3: Chart Integration
*   Implement the ability to embed charts from the Google Sheet into the generated reports.

### Phase 4: Email Distribution
*   Add the email distribution feature.
*   Allow users to customize the email subject and body.

## 5. Market and Competition

*   **Target Audience:** Business analysts, sales teams, and anyone who needs to create recurring reports.
*   **Key Competitors:** There are several document generation add-ons for Google Workspace, such as Autocrat and Document Studio.
*   **Competitive Advantage:**
    *   **Focus on Reporting:** A specific focus on creating data-driven reports with charts and narrative.
    *   **Modern UX:** A clean and modern user experience.
    *   **Cost-Effective:** A free or low-cost alternative to paid document generation tools.

## 6. Go-To-Market Strategy

*   **Positioning:** "Create beautiful reports from your Google Sheets data in minutes."
*   **Distribution:** Publish on the Google Workspace Marketplace.
*   **Content:** Create tutorials on how to create effective reports for different business functions.

## 7. Technical Feasibility and Quotas

*   The application is technically feasible using Google Apps Script.
*   **Quotas to consider:**
    *   **Document/Slides API usage:** The number of documents and presentations that can be created per day is limited.
    *   **Email quota:** The number of emails that can be sent per day is limited.
    *   **Script runtime:** Generating a large number of reports could be slow.
