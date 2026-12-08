/**
 * Reportify - Automated Report Generation for Google Sheets
 * Author: Isreal Oyarinde
 * 
 * A Google Sheets add-on that automates the creation of reports 
 * in Google Docs and Google Slides by merging spreadsheet data into templates.
 */

// Global constants
const REPORTIFY_VERSION = '1.0.0';
const MAX_REPORTS_PER_BATCH = 50;
const PLACEHOLDER_PATTERN = /\{\{([^}]+)\}\}/g;

// --- Scheduling ---------------------------------------------------------
// The one top-level function Apps Script calls from the time-driven trigger.
const SCHEDULE_HANDLER = 'runScheduledReportify';
const SCHEDULE_CONFIG_KEY = 'reportify_schedule_config';
const SCHEDULE_LOCK_WAIT_MS = 2000;
const RUN_LOG_SHEET_NAME = 'Reportify Run Log';
const RUN_LOG_HEADERS = [
  'Run Time', 'Timezone', 'Trigger / Source', 'Schedule', 'Outcome',
  'Detail', 'Reports Produced', 'Sections Omitted', 'Error'
];

// Date patterns the user can choose between for anything Reportify writes.
const REPORTIFY_DATE_PATTERNS = {
  iso: 'yyyy-MM-dd',
  dmy: 'dd/MM/yyyy',
  mdy: 'MM/dd/yyyy'
};

// Index 0 is Sunday so the position matches Date#getUTCDay().
const WEEK_DAY_KEYS = [
  'SUNDAY', 'MONDAY', 'TUESDAY', 'WEDNESDAY', 'THURSDAY', 'FRIDAY', 'SATURDAY'
];

// A starting list of IANA zones offered in the schedule UI. The user's own
// script/spreadsheet zones are added on top of this at request time, and any
// zone the user already stored is kept, so this list never limits the choice.
const TIMEZONE_CHOICES = [
  'Etc/UTC',
  'Africa/Abidjan', 'Africa/Cairo', 'Africa/Johannesburg', 'Africa/Lagos', 'Africa/Nairobi',
  'America/Anchorage', 'America/Argentina/Buenos_Aires', 'America/Bogota', 'America/Chicago',
  'America/Denver', 'America/Los_Angeles', 'America/Mexico_City', 'America/New_York',
  'America/Sao_Paulo', 'America/Toronto',
  'Asia/Bangkok', 'Asia/Dhaka', 'Asia/Dubai', 'Asia/Hong_Kong', 'Asia/Jakarta',
  'Asia/Jerusalem', 'Asia/Karachi', 'Asia/Kolkata', 'Asia/Manila', 'Asia/Riyadh',
  'Asia/Seoul', 'Asia/Shanghai', 'Asia/Singapore', 'Asia/Tokyo',
  'Australia/Melbourne', 'Australia/Perth', 'Australia/Sydney',
  'Europe/Amsterdam', 'Europe/Athens', 'Europe/Berlin', 'Europe/Dublin', 'Europe/Istanbul',
  'Europe/Lisbon', 'Europe/London', 'Europe/Madrid', 'Europe/Moscow', 'Europe/Paris',
  'Europe/Rome', 'Europe/Stockholm', 'Europe/Warsaw', 'Europe/Zurich',
  'Pacific/Auckland', 'Pacific/Honolulu'
];

/**
 * Returns the spreadsheet UI, or null where there is none (time-driven
 * triggers run with no UI at all). Every alert/prompt goes through this.
 */
function getUiSafe_() {
  try {
    return SpreadsheetApp.getUi();
  } catch (e) {
    return null;
  }
}

/**
 * Creates the menu when the spreadsheet is opened
 */
function onOpen() {
  try {
    const ui = SpreadsheetApp.getUi();
    ui.createAddonMenu()
      .addItem('Open Report Builder', 'openReportBuilder')
      .addItem('Template Manager', 'openTemplateManager')
      .addSeparator()
      .addItem('Generate Reports', 'generateReportsFromMenu')
      .addSeparator()
      .addItem('Run Scheduled Report Now', 'runScheduledReportNow')
      .addItem('Open Run Log', 'openRunLog')
      .addSeparator()
      .addItem('Report History', 'openReportHistory')
      .addItem('Settings', 'openSettings')
      .addSeparator()
      .addItem('About', 'showAbout')
      .addToUi();
  } catch (error) {
    console.error('Error creating menu:', error);
  }
}

/**
 * Opens the main report builder sidebar
 */
function openReportBuilder() {
  try {
    const html = HtmlService.createHtmlOutputFromFile('Sidebar')
      .setTitle('Reportify - Report Builder')
      .setWidth(400);
    SpreadsheetApp.getUi().showSidebar(html);
  } catch (error) {
    console.error('Error opening report builder:', error);
    SpreadsheetApp.getUi().alert('Error opening report builder. Please try again.');
  }
}

/**
 * Opens the template manager dialog
 */
function openTemplateManager() {
  try {
    const html = HtmlService.createHtmlOutputFromFile('TemplateManager')
      .setTitle('Template Manager')
      .setWidth(800)
      .setHeight(600);
    SpreadsheetApp.getUi().showModalDialog(html, 'Template Manager');
  } catch (error) {
    console.error('Error opening template manager:', error);
    SpreadsheetApp.getUi().alert('Error opening template manager. Please try again.');
  }
}

/**
 * Resolves the sheet a report should read from. A scheduled run has no
 * "active" sheet the user is looking at, so the schedule stores a sheet name.
 */
function resolveDataSheet_(sheetName) {
  const name = String(sheetName || '').trim();
  if (!name) {
    return SpreadsheetApp.getActiveSheet();
  }
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sheet) {
    throw new Error('Sheet "' + name + '" was not found in this spreadsheet.');
  }
  return sheet;
}

/**
 * Lists the sheets in this spreadsheet so the schedule can name one.
 */
function getSheetNames() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const names = ss.getSheets().map(function (sheet) { return sheet.getName(); });
    return {
      success: true,
      names: names,
      active: SpreadsheetApp.getActiveSheet().getName()
    };
  } catch (error) {
    console.error('Error listing sheets:', error);
    return { success: false, error: error.message, names: [], active: '' };
  }
}

/**
 * Gets data from a sheet for report generation
 */
function getSheetData(rangeNotation = null, sheetName = null) {
  try {
    const sheet = resolveDataSheet_(sheetName);
    let range;

    if (rangeNotation) {
      range = sheet.getRange(rangeNotation);
    } else {
      range = sheet.getDataRange();
    }
    
    if (!range || range.getNumRows() === 0) {
      throw new Error('No data found in the specified range.');
    }
    
    const values = range.getValues();
    const headers = values[0];
    const data = values.slice(1);
    
    return {
      success: true,
      headers: headers,
      data: data,
      rangeInfo: {
        sheet: sheet.getName(),
        range: range.getA1Notation(),
        numRows: values.length,
        numCols: headers.length
      }
    };
    
  } catch (error) {
    console.error('Error getting sheet data:', error);
    return {
      success: false,
      error: error.message
    };
  }
}

/**
 * Creates a new report template configuration
 */
function createReportTemplate(templateConfig) {
  try {
    // Validate template configuration
    const validation = validateTemplateConfig(templateConfig);
    if (!validation.isValid) {
      throw new Error(validation.error);
    }
    
    const templateId = `template_${new Date().getTime()}`;
    
    const template = {
      id: templateId,
      name: templateConfig.name,
      description: templateConfig.description || '',
      type: templateConfig.type, // 'doc' or 'slides'
      sourceId: templateConfig.sourceId,
      placeholders: templateConfig.placeholders || [],
      sections: normaliseSections_(templateConfig.sections),
      emailSettings: templateConfig.emailSettings || {},
      created: new Date().toISOString(),
      lastUsed: null,
      usageCount: 0
    };
    
    // Save template
    saveReportTemplate(templateId, template);
    
    return {
      success: true,
      templateId: templateId,
      template: template
    };
    
  } catch (error) {
    console.error('Error creating report template:', error);
    return {
      success: false,
      error: error.message
    };
  }
}

/**
 * Validates template configuration
 */
function validateTemplateConfig(config) {
  if (!config.name || config.name.trim() === '') {
    return { isValid: false, error: 'Template name is required' };
  }
  
  if (!config.type || !['doc', 'slides'].includes(config.type)) {
    return { isValid: false, error: 'Template type must be "doc" or "slides"' };
  }
  
  if (!config.sourceId || config.sourceId.trim() === '') {
    return { isValid: false, error: 'Template source ID is required' };
  }
  
  // Validate that the source document exists and is accessible
  try {
    if (config.type === 'doc') {
      DocumentApp.openById(config.sourceId);
    } else if (config.type === 'slides') {
      SlidesApp.openById(config.sourceId);
    }
  } catch (error) {
    return { isValid: false, error: 'Cannot access template document. Check permissions.' };
  }
  
  return { isValid: true };
}

/**
 * Saves report template to PropertiesService
 */
function saveReportTemplate(templateId, template) {
  try {
    const properties = PropertiesService.getDocumentProperties();
    properties.setProperty(`reportify_template_${templateId}`, JSON.stringify(template));
    
    // Update template list
    const templateListKey = 'reportify_template_list';
    let templateList = [];
    
    try {
      const existingList = properties.getProperty(templateListKey);
      if (existingList) {
        templateList = JSON.parse(existingList);
      }
    } catch (e) {
      console.warn('Could not parse existing template list, creating new one');
    }
    
    // Add new template to list if not already present
    if (!templateList.includes(templateId)) {
      templateList.push(templateId);
      properties.setProperty(templateListKey, JSON.stringify(templateList));
    }
    
    return true;
  } catch (error) {
    console.error('Error saving template:', error);
    throw new Error('Failed to save template configuration');
  }
}

/**
 * Gets all saved templates
 */
function getAllTemplates() {
  try {
    const properties = PropertiesService.getDocumentProperties();
    const templateListKey = 'reportify_template_list';
    const templateListStr = properties.getProperty(templateListKey);
    
    if (!templateListStr) {
      return [];
    }
    
    const templateList = JSON.parse(templateListStr);
    const templates = [];
    
    for (const templateId of templateList) {
      const template = getReportTemplate(templateId);
      if (template) {
        templates.push(template);
      }
    }
    
    return templates;
  } catch (error) {
    console.error('Error getting all templates:', error);
    return [];
  }
}

/**
 * Gets report template by ID
 */
function getReportTemplate(templateId) {
  try {
    const properties = PropertiesService.getDocumentProperties();
    const templateStr = properties.getProperty(`reportify_template_${templateId}`);
    
    if (!templateStr) {
      return null;
    }
    
    return JSON.parse(templateStr);
  } catch (error) {
    console.error('Error getting template:', error);
    return null;
  }
}

/**
 * Deletes a report template
 */
function deleteReportTemplate(templateId) {
  try {
    const properties = PropertiesService.getDocumentProperties();
    
    // Remove template
    properties.deleteProperty(`reportify_template_${templateId}`);
    
    // Update template list
    const templateListKey = 'reportify_template_list';
    const templateListStr = properties.getProperty(templateListKey);
    
    if (templateListStr) {
      let templateList = JSON.parse(templateListStr);
      templateList = templateList.filter(id => id !== templateId);
      properties.setProperty(templateListKey, JSON.stringify(templateList));
    }
    
    return { success: true };
  } catch (error) {
    console.error('Error deleting template:', error);
    return { success: false, error: error.message };
  }
}

/**
 * Extracts placeholders from a template document
 */
function extractPlaceholders(templateId, templateType) {
  try {
    let content = '';
    
    if (templateType === 'doc') {
      const doc = DocumentApp.openById(templateId);
      content = doc.getBody().getText();
    } else if (templateType === 'slides') {
      const presentation = SlidesApp.openById(templateId);
      const slides = presentation.getSlides();
      content = slides.map(slide => 
        slide.getShapes().map(shape => {
          try {
            return shape.getText().asString();
          } catch (e) {
            return '';
          }
        }).join(' ')
      ).join(' ');
    }
    
    // Extract all placeholders
    const placeholders = [];
    let match;
    
    while ((match = PLACEHOLDER_PATTERN.exec(content)) !== null) {
      const placeholder = match[1].trim();
      // {{#section:Name}} / {{/section:Name}} delimit conditional sections;
      // they are structure, not a data column.
      if (placeholder.charAt(0) === '#' || placeholder.charAt(0) === '/') {
        continue;
      }
      if (!placeholders.includes(placeholder)) {
        placeholders.push(placeholder);
      }
    }
    
    // Reset regex lastIndex
    PLACEHOLDER_PATTERN.lastIndex = 0;
    
    return {
      success: true,
      placeholders: placeholders
    };
    
  } catch (error) {
    console.error('Error extracting placeholders:', error);
    return {
      success: false,
      error: error.message
    };
  }
}

/**
 * Generates reports based on template and data
 */
function generateReports(templateId, dataRange, options = {}) {
  try {
    const template = getReportTemplate(templateId);
    if (!template) {
      throw new Error('Template not found');
    }
    
    const sheetData = getSheetData(dataRange, options.sheetName || null);
    if (!sheetData.success) {
      throw new Error(sheetData.error);
    }

    const headers = sheetData.headers;
    const data = sheetData.data;

    // Decide which conditional sections survive this run. Evaluated once,
    // because a section is bound to a range in the spreadsheet rather than to
    // an individual data row.
    const resolvedSections = resolveTemplateSections_(template);
    const omittedSections = resolvedSections
      .filter(function (section) { return section.omit; })
      .map(function (section) { return { name: section.name, reason: section.reason }; });

    // Limit batch size (explicit option, then user's saved default, capped at the hard limit)
    const userSettings = getUserSettings();
    const requestedBatch = options.batchSize || userSettings.defaultBatchSize || MAX_REPORTS_PER_BATCH;
    const batchSize = Math.min(data.length, requestedBatch, MAX_REPORTS_PER_BATCH);
    const reportJobs = [];
    const failedJobs = [];
    const sectionNotes = [];

    for (let i = 0; i < batchSize; i++) {
      const rowData = data[i];

      // Create mapping object
      const dataMap = {};
      headers.forEach((header, index) => {
        dataMap[header] = rowData[index] || '';
      });

      // Generate individual report
      const reportResult = generateSingleReport(template, dataMap, i + 1, resolvedSections);
      (reportResult.sectionNotes || []).forEach(function (note) {
        if (sectionNotes.indexOf(note) === -1) sectionNotes.push(note);
      });
      if (reportResult.success) {
        reportJobs.push(reportResult);
      } else {
        failedJobs.push(reportResult);
      }
    }

    // Update template usage
    updateTemplateUsage(templateId);

    // Save generation history. Failures are kept alongside successes so the
    // history never overstates what was produced.
    saveReportHistory({
      templateId: templateId,
      templateName: template.name,
      dataRange: dataRange,
      reportCount: reportJobs.length,
      failureCount: failedJobs.length,
      sectionsOmitted: omittedSections,
      timestamp: new Date().toISOString(),
      results: reportJobs.concat(failedJobs)
    });

    // Honour the "Email reports after generation" option collected by the sidebar.
    let emailSummary = null;
    if (options.emailReports && options.emailConfig) {
      emailSummary = emailGeneratedReports_(reportJobs, options.emailConfig);
    }

    return {
      success: true,
      reportsGenerated: reportJobs.length,
      reportsFailed: failedJobs.length,
      reports: reportJobs.concat(failedJobs),
      failures: failedJobs,
      sectionsOmitted: omittedSections,
      sectionNotes: sectionNotes,
      emailSummary: emailSummary
    };

  } catch (error) {
    console.error('Error generating reports:', error);
    return {
      success: false,
      error: error.message
    };
  }
}

/**
 * Generates a single report from template and data
 */
function generateSingleReport(template, dataMap, index, resolvedSections) {
  const sections = resolvedSections || [];
  let sectionNotes = [];
  try {
    let generatedDoc;
    let reportUrl;
    let reportName;

    if (template.type === 'doc') {
      // Copy the template document
      const sourceDoc = DriveApp.getFileById(template.sourceId);
      reportName = `${template.name} - Report ${index}`;
      const copiedFile = sourceDoc.makeCopy(reportName);
      
      // Open the copied document
      generatedDoc = DocumentApp.openById(copiedFile.getId());
      const body = generatedDoc.getBody();

      // Conditional sections are resolved before the data merge, so an omitted
      // block never has placeholders substituted into it.
      sectionNotes = applyDocSections_(body, sections);

      // Replace placeholders
      for (const [key, value] of Object.entries(dataMap)) {
        body.replaceText(`{{${key}}}`, String(value));
      }

      reportUrl = generatedDoc.getUrl();

    } else if (template.type === 'slides') {
      // Copy the template presentation
      const sourcePresentation = DriveApp.getFileById(template.sourceId);
      reportName = `${template.name} - Presentation ${index}`;
      const copiedFile = sourcePresentation.makeCopy(reportName);
      
      // Open the copied presentation
      generatedDoc = SlidesApp.openById(copiedFile.getId());

      // Remove or annotate section slides first, then merge data into what is left.
      sectionNotes = applySlideSections_(generatedDoc, sections);

      const slides = generatedDoc.getSlides();

      // Replace placeholders in all slides
      slides.forEach(slide => {
        slide.getShapes().forEach(shape => {
          try {
            const textRange = shape.getText();
            let text = textRange.asString();
            
            for (const [key, value] of Object.entries(dataMap)) {
              text = text.replace(new RegExp(`{{${key}}}`, 'g'), String(value));
            }
            
            textRange.setText(text);
          } catch (e) {
            // Shape might not have text
          }
        });
      });
      
      reportUrl = generatedDoc.getUrl();
    }
    
    return {
      success: true,
      reportId: generatedDoc.getId(),
      reportName: reportName,
      reportUrl: reportUrl,
      sectionNotes: sectionNotes,
      dataUsed: dataMap
    };

  } catch (error) {
    console.error('Error generating single report:', error);
    return {
      success: false,
      error: error.message,
      sectionNotes: sectionNotes,
      dataUsed: dataMap
    };
  }
}

/**
 * Updates template usage statistics
 */
function updateTemplateUsage(templateId) {
  try {
    const template = getReportTemplate(templateId);
    if (template) {
      template.lastUsed = new Date().toISOString();
      template.usageCount = (template.usageCount || 0) + 1;
      saveReportTemplate(templateId, template);
    }
  } catch (error) {
    console.error('Error updating template usage:', error);
  }
}

/**
 * Saves report generation history
 */
function saveReportHistory(historyEntry) {
  try {
    const properties = PropertiesService.getDocumentProperties();
    const historyKey = 'reportify_history';
    let history = [];
    
    try {
      const existingHistory = properties.getProperty(historyKey);
      if (existingHistory) {
        history = JSON.parse(existingHistory);
      }
    } catch (e) {
      console.warn('Could not parse existing history, creating new one');
    }
    
    // Add new entry to beginning of history
    history.unshift(historyEntry);
    
    // Keep only last 100 entries
    if (history.length > 100) {
      history = history.slice(0, 100);
    }
    
    properties.setProperty(historyKey, JSON.stringify(history));
  } catch (error) {
    console.error('Error saving report history:', error);
  }
}

/**
 * Gets report generation history
 */
function getReportHistory(limit = 50) {
  try {
    const properties = PropertiesService.getDocumentProperties();
    const historyKey = 'reportify_history';
    const historyStr = properties.getProperty(historyKey);
    
    if (!historyStr) {
      return [];
    }
    
    const history = JSON.parse(historyStr);
    return history.slice(0, limit);
  } catch (error) {
    console.error('Error getting report history:', error);
    return [];
  }
}

/**
 * Substitutes {{column}} placeholders in email subject/body from a data row.
 */
function renderPlaceholders_(text, dataMap) {
  if (!text) return '';
  let out = String(text);
  Object.keys(dataMap || {}).forEach(key => {
    out = out.split(`{{${key}}}`).join(String(dataMap[key]));
  });
  return out;
}

/**
 * Finds the data column holding recipient addresses (any header containing "email").
 */
function findEmailColumn_(reportJobs) {
  for (let i = 0; i < reportJobs.length; i++) {
    const dataUsed = reportJobs[i].dataUsed;
    if (!dataUsed) continue;
    const match = Object.keys(dataUsed).filter(key => /e-?mail/i.test(key))[0];
    if (match) return match;
  }
  return '';
}

/**
 * Emails each generated report to the address in its own data row, using the
 * existing emailReports() backend. Reports without a usable address are
 * reported back rather than silently dropped.
 */
function emailGeneratedReports_(reportJobs, emailConfig) {
  const recipientColumn = (emailConfig.recipientColumn || '').trim() || findEmailColumn_(reportJobs);
  const summary = {
    recipientColumn: recipientColumn,
    sent: 0,
    failed: 0,
    skipped: 0,
    errors: []
  };

  if (!recipientColumn) {
    summary.skipped = reportJobs.length;
    summary.errors.push('No recipient column found. Add a column of email addresses to your data (e.g. "Email"), or name the column in Email Settings.');
    return summary;
  }

  reportJobs.forEach(job => {
    const recipient = String((job.dataUsed && job.dataUsed[recipientColumn]) || '').trim();

    if (!recipient || !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(recipient)) {
      summary.skipped++;
      summary.errors.push(`${job.reportName}: no valid address in "${recipientColumn}"`);
      return;
    }

    const result = emailReports([job.reportId], {
      recipient: recipient,
      subject: renderPlaceholders_(emailConfig.subject, job.dataUsed) || `Report: ${job.reportName}`,
      body: renderPlaceholders_(emailConfig.body, job.dataUsed) || 'Please find the attached report.'
    });

    const entry = result.results && result.results[0];
    if (result.success && entry && entry.success) {
      summary.sent++;
    } else {
      summary.failed++;
      summary.errors.push(`${job.reportName}: ${(entry && entry.error) || result.error || 'send failed'}`);
    }
  });

  return summary;
}

/**
 * Sends generated reports via email
 */
function emailReports(reportIds, emailConfig) {
  try {
    const results = [];

    for (const reportId of reportIds) {
      try {
        // Get the report file. getBlob() fails on native Docs/Slides, so the
        // report is exported to PDF before it is attached.
        const file = DriveApp.getFileById(reportId);
        const blob = file.getAs(MimeType.PDF).setName(`${file.getName()}.pdf`);

        // Send email
        GmailApp.sendEmail(
          emailConfig.recipient,
          emailConfig.subject || `Report: ${file.getName()}`,
          emailConfig.body || 'Please find the attached report.',
          {
            attachments: [blob],
            htmlBody: emailConfig.htmlBody
          }
        );
        
        results.push({
          reportId: reportId,
          recipient: emailConfig.recipient,
          success: true
        });
        
      } catch (error) {
        results.push({
          reportId: reportId,
          recipient: emailConfig.recipient,
          success: false,
          error: error.message
        });
      }
    }
    
    return {
      success: true,
      results: results
    };
    
  } catch (error) {
    console.error('Error emailing reports:', error);
    return {
      success: false,
      error: error.message
    };
  }
}

/**
 * Gets user settings for Reportify
 */
function getUserSettings() {
  try {
    const properties = PropertiesService.getDocumentProperties();
    const settingsStr = properties.getProperty('reportify_user_settings');
    
    if (!settingsStr) {
      // Return default settings
      const defaultSettings = {
        defaultBatchSize: 25,
        autoSaveReports: true,
        emailNotifications: true,
        reportFolder: null,
        defaultTemplate: null,
        lastDataRange: null
      };
      
      // Save default settings
      properties.setProperty('reportify_user_settings', JSON.stringify(defaultSettings));
      return defaultSettings;
    }
    
    return JSON.parse(settingsStr);
  } catch (error) {
    console.error('Error getting user settings:', error);
    return {
      defaultBatchSize: 25,
      autoSaveReports: true,
      emailNotifications: true,
      reportFolder: null,
      defaultTemplate: null,
      lastDataRange: null
    };
  }
}

/**
 * Updates user settings
 */
function updateUserSettings(newSettings) {
  try {
    const properties = PropertiesService.getDocumentProperties();
    const currentSettings = getUserSettings();
    
    // Merge settings
    const updatedSettings = { ...currentSettings, ...newSettings };
    
    properties.setProperty('reportify_user_settings', JSON.stringify(updatedSettings));
    
    return { success: true, settings: updatedSettings };
  } catch (error) {
    console.error('Error updating user settings:', error);
    return { success: false, error: error.message };
  }
}

/**
 * Gets analytics data for the add-on
 */
function getAnalyticsData() {
  try {
    const templates = getAllTemplates();
    const history = getReportHistory(100);
    
    const analytics = {
      totalTemplates: templates.length,
      totalReportsGenerated: history.reduce((sum, entry) => sum + entry.reportCount, 0),
      templateUsage: {},
      recentActivity: history.slice(0, 10),
      mostUsedTemplate: null,
      averageReportsPerSession: 0
    };
    
    // Calculate template usage statistics
    templates.forEach(template => {
      analytics.templateUsage[template.name] = template.usageCount || 0;
    });
    
    // Find most used template
    let maxUsage = 0;
    templates.forEach(template => {
      if ((template.usageCount || 0) > maxUsage) {
        maxUsage = template.usageCount || 0;
        analytics.mostUsedTemplate = template.name;
      }
    });
    
    // Calculate average reports per session
    if (history.length > 0) {
      analytics.averageReportsPerSession = Math.round(
        analytics.totalReportsGenerated / history.length
      );
    }
    
    return analytics;
  } catch (error) {
    console.error('Error getting analytics data:', error);
    return {
      totalTemplates: 0,
      totalReportsGenerated: 0,
      templateUsage: {},
      recentActivity: [],
      mostUsedTemplate: null,
      averageReportsPerSession: 0
    };
  }
}

/* =======================================================================
 * Scheduled report generation
 * ---------------------------------------------------------------------
 * A single Apps Script time-driven trigger calls runScheduledReportify().
 * Everything the sidebar shows about the schedule is read back from
 * ScriptApp.getProjectTriggers(), not from a stored "enabled" flag.
 * ======================================================================= */

/**
 * The timezone Apps Script itself runs this project in.
 */
function scriptTimezone_() {
  try {
    return userTimeZone_();
  } catch (e) {
    return 'Etc/UTC';
  }
}

/**
 * This spreadsheet's own timezone, offered as a choice. It is not assumed to
 * be the zone the user wants their reports scheduled in.
 */
function spreadsheetTimezone_() {
  try {
    return SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone() || '';
  } catch (e) {
    return '';
  }
}

/**
 * Date pattern for a stored format key, defaulting to ISO.
 */
function datePattern_(formatKey) {
  return Object.prototype.hasOwnProperty.call(REPORTIFY_DATE_PATTERNS, formatKey)
    ? REPORTIFY_DATE_PATTERNS[formatKey]
    : REPORTIFY_DATE_PATTERNS.iso;
}

/**
 * Formats an instant as wall-clock time in an explicit IANA timezone.
 */
function formatInZone_(date, timezone, formatKey) {
  return Utilities.formatDate(date, timezone, datePattern_(formatKey) + ' HH:mm:ss');
}

function padTwo_(value) {
  const n = Number(value) || 0;
  return (n < 10 ? '0' : '') + n;
}

function addDaysUtc_(date, days) {
  return new Date(date.getTime() + days * 24 * 60 * 60 * 1000);
}

/**
 * The timezone choices the schedule UI offers: the script zone (the default),
 * this spreadsheet's zone, and a spread of IANA zones.
 */
function getScheduleTimezoneOptions() {
  const scriptTz = scriptTimezone_();
  const sheetTz = spreadsheetTimezone_();
  const zones = [];
  const add = function (zone) {
    if (zone && zones.indexOf(zone) === -1) zones.push(zone);
  };
  add(scriptTz);
  add(sheetTz);
  const stored = getScheduleConfig_();
  if (stored) add(stored.timezone);
  TIMEZONE_CHOICES.forEach(add);
  return {
    success: true,
    defaultTimezone: scriptTz,
    scriptTimezone: scriptTz,
    spreadsheetTimezone: sheetTz,
    zones: zones
  };
}

/**
 * Reads the stored schedule configuration, or null when there is none.
 */
function getScheduleConfig_() {
  try {
    const raw = PropertiesService.getDocumentProperties().getProperty(SCHEDULE_CONFIG_KEY);
    if (!raw) return null;
    return JSON.parse(raw);
  } catch (e) {
    console.error('Could not read the Reportify schedule configuration:', e);
    return null;
  }
}

function saveScheduleConfig_(config) {
  PropertiesService.getDocumentProperties()
    .setProperty(SCHEDULE_CONFIG_KEY, JSON.stringify(config));
}

function clearScheduleConfig_() {
  PropertiesService.getDocumentProperties().deleteProperty(SCHEDULE_CONFIG_KEY);
}

/**
 * Validates and normalises what the sidebar submitted.
 * @return {{ok: boolean, config: Object, error: string}}
 */
function normaliseScheduleConfig_(input) {
  const raw = input || {};
  const frequency = String(raw.frequency || '').toLowerCase();
  if (['daily', 'weekly', 'monthly'].indexOf(frequency) === -1) {
    return { ok: false, config: null, error: 'Choose a frequency of daily, weekly or monthly.' };
  }

  const hour = parseInt(raw.hour, 10);
  if (isNaN(hour) || hour < 0 || hour > 23) {
    return { ok: false, config: null, error: 'Choose an hour between 0 and 23.' };
  }

  const timezone = String(raw.timezone || '').trim() || scriptTimezone_();
  // Utilities.formatDate rejects an unknown zone, so an invalid choice is
  // caught here rather than at the first trigger run.
  try {
    Utilities.formatDate(new Date(), timezone, 'yyyy-MM-dd');
  } catch (e) {
    return { ok: false, config: null, error: '"' + timezone + '" is not a timezone Apps Script recognises.' };
  }

  const templateId = String(raw.templateId || '').trim();
  if (!templateId) {
    return { ok: false, config: null, error: 'Choose the template the scheduled run should use.' };
  }
  if (!getReportTemplate(templateId)) {
    return { ok: false, config: null, error: 'That template no longer exists. Pick another one.' };
  }

  const config = {
    frequency: frequency,
    hour: hour,
    timezone: timezone,
    templateId: templateId,
    sheetName: String(raw.sheetName || '').trim(),
    dataRange: String(raw.dataRange || '').trim(),
    dateFormat: Object.prototype.hasOwnProperty.call(REPORTIFY_DATE_PATTERNS, raw.dateFormat)
      ? raw.dateFormat
      : 'iso',
    emailReports: !!raw.emailReports,
    emailConfig: null,
    weekDay: 'MONDAY',
    monthDay: 1
  };

  if (frequency === 'weekly') {
    const weekDay = String(raw.weekDay || '').toUpperCase();
    if (WEEK_DAY_KEYS.indexOf(weekDay) === -1) {
      return { ok: false, config: null, error: 'Choose a day of the week for a weekly schedule.' };
    }
    config.weekDay = weekDay;
  }

  if (frequency === 'monthly') {
    const monthDay = parseInt(raw.monthDay, 10);
    // 1-28 only: day 29-31 does not exist in every month, so a schedule set
    // there would silently skip months.
    if (isNaN(monthDay) || monthDay < 1 || monthDay > 28) {
      return { ok: false, config: null, error: 'Choose a day of the month between 1 and 28.' };
    }
    config.monthDay = monthDay;
  }

  const batchSize = parseInt(raw.batchSize, 10);
  config.batchSize = (isNaN(batchSize) || batchSize < 1)
    ? (getUserSettings().defaultBatchSize || MAX_REPORTS_PER_BATCH)
    : Math.min(batchSize, MAX_REPORTS_PER_BATCH);

  if (config.emailReports) {
    const email = raw.emailConfig || {};
    config.emailConfig = {
      recipientColumn: String(email.recipientColumn || '').trim(),
      subject: String(email.subject || '').trim(),
      body: String(email.body || '').trim()
    };
  }

  return { ok: true, config: config, error: '' };
}

/**
 * A one-line, timezone-explicit description of a schedule.
 */
function describeSchedule_(config) {
  if (!config) return '';
  const at = ' at about ' + padTwo_(config.hour) + ':00 ' + config.timezone;
  if (config.frequency === 'daily') return 'Every day' + at;
  if (config.frequency === 'weekly') return 'Every ' + config.weekDay + at;
  return 'Day ' + config.monthDay + ' of every month' + at;
}

/**
 * The next wall-clock time this schedule is due, expressed in the schedule's
 * own timezone. Apps Script publishes no next-run time for a trigger, so this
 * is computed from the stored schedule; Google fires within a window around it.
 */
function nextRunAt_(config) {
  try {
    const timezone = config.timezone || scriptTimezone_();
    const parts = Utilities.formatDate(new Date(), timezone, 'yyyy-MM-dd-HH').split('-');
    const year = Number(parts[0]);
    const month = Number(parts[1]);
    const day = Number(parts[2]);
    const hourNow = Number(parts[3]);
    const hour = Number(config.hour);

    // Calendar arithmetic is done on the wall-clock fields in UTC space, so no
    // offset is ever applied to them.
    let candidate = new Date(Date.UTC(year, month - 1, day));

    if (config.frequency === 'daily') {
      if (hourNow >= hour) candidate = addDaysUtc_(candidate, 1);
    } else if (config.frequency === 'weekly') {
      const target = WEEK_DAY_KEYS.indexOf(config.weekDay);
      let guard = 0;
      while (guard < 10 && (candidate.getUTCDay() !== target || (guard === 0 && hourNow >= hour))) {
        candidate = addDaysUtc_(candidate, 1);
        guard++;
      }
    } else {
      const monthDay = Number(config.monthDay);
      if (day > monthDay || (day === monthDay && hourNow >= hour)) {
        candidate = new Date(Date.UTC(year, month, monthDay));
      } else {
        candidate = new Date(Date.UTC(year, month - 1, monthDay));
      }
    }

    return Utilities.formatDate(candidate, 'Etc/UTC', datePattern_(config.dateFormat)) +
      ' ' + padTwo_(hour) + ':00 ' + timezone;
  } catch (e) {
    console.error('Could not work out the next scheduled run:', e);
    return '';
  }
}

/**
 * This project's report triggers, read live from Apps Script.
 */
function scheduleTriggers_() {
  try {
    return ScriptApp.getProjectTriggers().filter(function (trigger) {
      return trigger.getHandlerFunction() === SCHEDULE_HANDLER;
    });
  } catch (e) {
    console.error('Could not read project triggers:', e);
    return [];
  }
}

/**
 * Deletes every trigger this project owns for scheduled reports, so repeated
 * saves never leave duplicates behind.
 * @return {number} how many were deleted
 */
function deleteScheduleTriggers_() {
  let removed = 0;
  scheduleTriggers_().forEach(function (trigger) {
    try {
      ScriptApp.deleteTrigger(trigger);
      removed++;
    } catch (e) {
      console.error('Could not delete a Reportify trigger:', e);
    }
  });
  return removed;
}

/**
 * Installs the time-driven trigger for a validated schedule.
 */
function createScheduleTrigger_(config) {
  const builder = ScriptApp.newTrigger(SCHEDULE_HANDLER).timeBased();

  if (config.frequency === 'daily') {
    builder.everyDays(1).atHour(config.hour);
  } else if (config.frequency === 'weekly') {
    builder.everyWeeks(1)
      .onWeekDay(ScriptApp.WeekDay[config.weekDay])
      .atHour(config.hour);
  } else {
    builder.onMonthDay(config.monthDay).atHour(config.hour);
  }

  return builder.inTimezone(config.timezone).create();
}

/**
 * Creates (or replaces) the scheduled report trigger.
 */
function createReportSchedule(scheduleConfig) {
  try {
    const normalised = normaliseScheduleConfig_(scheduleConfig);
    if (!normalised.ok) {
      return { success: false, error: normalised.error };
    }

    const config = normalised.config;
    const replaced = deleteScheduleTriggers_();
    const trigger = createScheduleTrigger_(config);

    config.triggerId = trigger.getUniqueId();
    config.updated = new Date().toISOString();
    saveScheduleConfig_(config);

    return {
      success: true,
      replacedTriggers: replaced,
      triggerId: config.triggerId,
      description: describeSchedule_(config),
      status: getScheduleStatus()
    };
  } catch (error) {
    console.error('Error creating report schedule:', error);
    return { success: false, error: error.message || String(error) };
  }
}

/**
 * Turns the schedule off: deletes the trigger and forgets the configuration.
 */
function disableReportSchedule() {
  try {
    const removed = deleteScheduleTriggers_();
    clearScheduleConfig_();
    return {
      success: true,
      removedTriggers: removed,
      status: getScheduleStatus()
    };
  } catch (error) {
    console.error('Error disabling report schedule:', error);
    return { success: false, error: error.message || String(error) };
  }
}

/**
 * The real state of the schedule, reconciled between the saved configuration
 * and the triggers Apps Script actually holds.
 */
function getScheduleStatus() {
  try {
    const config = getScheduleConfig_();
    const triggers = scheduleTriggers_();
    const status = {
      success: true,
      handler: SCHEDULE_HANDLER,
      state: 'none',
      message: '',
      description: '',
      nextRun: '',
      triggerCount: triggers.length,
      triggerIds: triggers.map(function (trigger) { return trigger.getUniqueId(); }),
      config: config,
      templateName: '',
      templateMissing: false,
      timezone: (config && config.timezone) || scriptTimezone_(),
      scriptTimezone: scriptTimezone_(),
      spreadsheetTimezone: spreadsheetTimezone_(),
      runLogSheet: RUN_LOG_SHEET_NAME,
      timingNote: 'Apps Script fires time-driven triggers inside a window around the chosen hour, not at an exact minute.'
    };

    if (!config && !triggers.length) {
      status.state = 'none';
      status.message = 'No schedule is installed. Reports are only produced when you generate them yourself.';
      return status;
    }

    if (config && !triggers.length) {
      status.state = 'config-without-trigger';
      status.description = describeSchedule_(config);
      status.message = 'Settings are saved but no Apps Script trigger exists for them, so nothing will run. Save the schedule again to install the trigger.';
      return status;
    }

    if (!config && triggers.length) {
      status.state = 'trigger-without-config';
      status.message = triggers.length + ' trigger(s) call ' + SCHEDULE_HANDLER + ' but no settings are saved, so every run will be logged as skipped. Save a schedule, or disable it to remove the trigger(s).';
      return status;
    }

    const template = getReportTemplate(config.templateId);
    status.templateName = template ? template.name : '';
    status.templateMissing = !template;
    status.description = describeSchedule_(config);
    status.nextRun = nextRunAt_(config);

    if (triggers.length > 1) {
      status.state = 'active-duplicate';
      status.message = triggers.length + ' triggers are installed for one schedule, so a run may happen more than once. Save the schedule again to reduce it to one.';
      return status;
    }

    status.state = 'active';
    status.message = status.templateMissing
      ? 'The trigger is installed, but its template has been deleted, so runs will be logged as skipped until you pick another template.'
      : 'The trigger is installed and runs under your Google account, against your Apps Script quotas.';
    return status;
  } catch (error) {
    console.error('Error reading schedule status:', error);
    return { success: false, error: error.message || String(error), state: 'unknown', triggerCount: 0 };
  }
}

/**
 * Everything the Schedule tab needs in a single call.
 */
function getScheduleSetupData() {
  try {
    return {
      success: true,
      status: getScheduleStatus(),
      templates: getAllTemplates().map(function (template) {
        return { id: template.id, name: template.name, type: template.type };
      }),
      sheets: getSheetNames(),
      timezones: getScheduleTimezoneOptions(),
      weekDays: WEEK_DAY_KEYS,
      dateFormats: Object.keys(REPORTIFY_DATE_PATTERNS).map(function (key) {
        return { key: key, pattern: REPORTIFY_DATE_PATTERNS[key] };
      }),
      maxBatchSize: MAX_REPORTS_PER_BATCH
    };
  } catch (error) {
    console.error('Error building schedule setup data:', error);
    return { success: false, error: error.message || String(error) };
  }
}

/* --- Run log ---------------------------------------------------------- */

/**
 * Returns the run-log sheet, creating it with headers if it is absent.
 * Never clears anything that is already there.
 */
function ensureRunLogSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(RUN_LOG_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(RUN_LOG_SHEET_NAME);
  }
  if (sheet.getLastRow() < 1) {
    const header = sheet.getRange(1, 1, 1, RUN_LOG_HEADERS.length);
    header.setValues([RUN_LOG_HEADERS]);
    header.setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/**
 * Appends one row describing exactly what a run did. Called for every run,
 * including the ones that produced nothing.
 */
function logScheduleRun_(entry) {
  try {
    const timezone = entry.timezone || scriptTimezone_();
    const sheet = ensureRunLogSheet_();
    sheet.appendRow([
      formatInZone_(entry.at || new Date(), timezone, entry.dateFormat),
      timezone,
      entry.source || '',
      entry.schedule || '',
      entry.outcome || '',
      entry.detail || '',
      entry.produced || '',
      entry.sectionsOmitted || '',
      entry.error || ''
    ]);
    return true;
  } catch (e) {
    console.error('Could not write the Reportify run log:', e);
    return false;
  }
}

/**
 * Reads the most recent run-log rows, newest first.
 */
function getScheduleRunLog(limit = 25) {
  try {
    const requested = parseInt(limit, 10);
    const max = Math.min(Math.max(isNaN(requested) ? 25 : requested, 1), 200);
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(RUN_LOG_SHEET_NAME);

    if (!sheet) {
      return { success: true, exists: false, totalRuns: 0, entries: [], sheetName: RUN_LOG_SHEET_NAME };
    }

    const lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      return { success: true, exists: true, totalRuns: 0, entries: [], sheetName: RUN_LOG_SHEET_NAME };
    }

    const start = Math.max(2, lastRow - max + 1);
    const values = sheet.getRange(start, 1, lastRow - start + 1, RUN_LOG_HEADERS.length).getValues();
    const entries = values.map(function (row) {
      return {
        at: String(row[0]),
        timezone: String(row[1]),
        source: String(row[2]),
        schedule: String(row[3]),
        outcome: String(row[4]),
        detail: String(row[5]),
        produced: String(row[6]),
        sectionsOmitted: String(row[7]),
        error: String(row[8])
      };
    }).reverse();

    return {
      success: true,
      exists: true,
      totalRuns: lastRow - 1,
      entries: entries,
      sheetName: RUN_LOG_SHEET_NAME
    };
  } catch (error) {
    console.error('Error reading the run log:', error);
    return { success: false, error: error.message || String(error), entries: [], sheetName: RUN_LOG_SHEET_NAME };
  }
}

/**
 * Names the sheets that are about to lose data and asks the user to confirm.
 * Reference implementation: ReviewFlow/Code.gs confirmDestructiveSetup_.
 */
function confirmDestructiveSetup_(spreadsheet, sheetNames) {
  const populated = [];

  sheetNames.forEach(function (name) {
    const sheet = spreadsheet.getSheetByName(name);
    if (!sheet) return;
    const rows = sheet.getLastRow() - 1;
    if (rows > 0) {
      populated.push('• ' + name + ' — ' + rows + ' row' + (rows === 1 ? '' : 's'));
    }
  });

  if (populated.length === 0) {
    return { proceed: true, message: '' };
  }

  const ui = getUiSafe_();
  if (!ui) {
    return {
      proceed: false,
      message: 'Aborted: data was found and there is no UI available to confirm erasing it.'
    };
  }

  const response = ui.alert('Existing data will be erased',
    'The following rows will be permanently erased:\n\n' +
    populated.join('\n') +
    '\n\nThis cannot be undone. Continue?',
    ui.ButtonSet.YES_NO);

  if (response !== ui.Button.YES) {
    return { proceed: false, message: 'Cancelled. Nothing was erased.' };
  }

  return { proceed: true, message: '' };
}

/**
 * Erases the run-log rows after a confirmation naming the sheet and row count.
 */
function clearScheduleRunLog() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(RUN_LOG_SHEET_NAME);
    if (!sheet) {
      return { success: false, error: 'There is no "' + RUN_LOG_SHEET_NAME + '" sheet to clear.' };
    }

    const rows = sheet.getLastRow() - 1;
    if (rows < 1) {
      return { success: true, cleared: 0, message: 'The run log was already empty.' };
    }

    const confirmation = confirmDestructiveSetup_(ss, [RUN_LOG_SHEET_NAME]);
    if (!confirmation.proceed) {
      return { success: false, cancelled: true, error: confirmation.message };
    }

    sheet.getRange(2, 1, rows, RUN_LOG_HEADERS.length).clearContent();
    return { success: true, cleared: rows, message: 'Cleared ' + rows + ' run log row(s).' };
  } catch (error) {
    console.error('Error clearing the run log:', error);
    return { success: false, error: error.message || String(error) };
  }
}

/**
 * Opens (creating if needed) the run-log sheet.
 */
function openRunLog() {
  try {
    ensureRunLogSheet_().activate();
    return { success: true, sheetName: RUN_LOG_SHEET_NAME };
  } catch (error) {
    console.error('Error opening the run log:', error);
    const ui = getUiSafe_();
    if (ui) {
      ui.alert('Could not open the run log: ' + (error.message || error));
    }
    return { success: false, error: error.message || String(error) };
  }
}

/* --- The scheduled run ------------------------------------------------ */

/**
 * Time-driven trigger handler. Apps Script calls this with no UI attached, so
 * nothing on this path prompts or calls SpreadsheetApp.getUi() directly.
 * @param {Object} e Apps Script clock event ({triggerUid: ...})
 */
function runScheduledReportify(e) {
  executeScheduledReportRun_((e && e.triggerUid) ? String(e.triggerUid) : '', 'trigger');
}

/**
 * Menu entry point: runs the saved schedule immediately, then reports the
 * same outcome that was written to the run log.
 */
function runScheduledReportNow() {
  const result = executeScheduledReportRun_('', 'manual');
  const ui = getUiSafe_();
  if (ui) {
    ui.alert('Reportify scheduled run',
      result.outcome.toUpperCase() + '\n\n' + (result.detail || result.error || '') +
      '\n\nThe full record is in the "' + RUN_LOG_SHEET_NAME + '" sheet.',
      ui.ButtonSet.OK);
  }
  return result;
}

/**
 * Runs the saved schedule once and records precisely what happened.
 * Returns, never throws; every exit writes exactly one run-log row.
 */
function executeScheduledReportRun_(triggerUid, source) {
  const config = getScheduleConfig_();
  const timezone = (config && config.timezone) || scriptTimezone_();
  const dateFormat = (config && config.dateFormat) || 'iso';
  const sourceLabel = source === 'manual'
    ? 'Manual run from the Reportify menu'
    : 'Trigger ' + (triggerUid || SCHEDULE_HANDLER);

  const record = function (outcome, detail, produced, sectionsOmitted, errorText) {
    logScheduleRun_({
      at: new Date(),
      timezone: timezone,
      dateFormat: dateFormat,
      source: sourceLabel,
      schedule: describeSchedule_(config),
      outcome: outcome,
      detail: detail,
      produced: produced || '',
      sectionsOmitted: sectionsOmitted || '',
      error: errorText || ''
    });
  };

  if (!config) {
    const noConfig = 'No Reportify schedule is saved for this spreadsheet, so nothing was generated.';
    record('Skipped', noConfig, '', '', '');
    return { success: false, outcome: 'skipped', detail: noConfig };
  }

  const lock = LockService.getDocumentLock();
  let locked = false;
  try {
    locked = lock.tryLock(SCHEDULE_LOCK_WAIT_MS);
  } catch (lockError) {
    locked = false;
  }

  if (!locked) {
    const busy = 'Another Reportify run held the document lock, so this run was skipped rather than write the same report twice.';
    record('Skipped', busy, '', '', '');
    return { success: false, outcome: 'skipped', detail: busy };
  }

  try {
    const template = getReportTemplate(config.templateId);
    if (!template) {
      const missing = 'The scheduled template (' + config.templateId + ') no longer exists.';
      record('Skipped', missing, '', '', '');
      return { success: false, outcome: 'skipped', detail: missing };
    }

    const result = generateReports(config.templateId, config.dataRange || null, {
      batchSize: config.batchSize,
      sheetName: config.sheetName,
      emailReports: !!config.emailReports,
      emailConfig: config.emailConfig
    });

    if (!result.success) {
      record('Failed', 'Report generation returned an error.', '', '', String(result.error));
      return { success: false, outcome: 'failed', error: result.error, detail: String(result.error) };
    }

    const omitted = (result.sectionsOmitted || []).map(function (section) {
      return section.name + ' (' + section.reason + ')';
    }).join('; ');
    const failureText = (result.failures || []).map(function (job) {
      return String(job.error);
    }).join(' | ');

    if (result.reportsGenerated === 0) {
      const nothing = result.reportsFailed
        ? 'No report was produced: all ' + result.reportsFailed + ' attempt(s) failed.'
        : 'No report was produced: the data range held no rows to report on.';
      record(result.reportsFailed ? 'Failed' : 'Skipped', nothing, '', omitted, failureText);
      return {
        success: false,
        outcome: result.reportsFailed ? 'failed' : 'skipped',
        detail: nothing,
        error: failureText
      };
    }

    const produced = (result.reports || [])
      .filter(function (job) { return job.success; })
      .map(function (job) { return job.reportName; })
      .join('; ');

    let detail = result.reportsGenerated + ' report(s) created from template "' + template.name + '".';
    if (result.emailSummary) {
      detail += ' Email: ' + result.emailSummary.sent + ' sent, ' +
        result.emailSummary.failed + ' failed, ' + result.emailSummary.skipped + ' skipped.';
    }

    if (result.reportsFailed) {
      record('Generated with errors', detail + ' ' + result.reportsFailed + ' report(s) failed.', produced, omitted, failureText);
      return {
        success: true,
        outcome: 'generated with errors',
        detail: detail,
        reportsGenerated: result.reportsGenerated,
        reportsFailed: result.reportsFailed,
        error: failureText
      };
    }

    record('Generated', detail, produced, omitted, '');
    return {
      success: true,
      outcome: 'generated',
      detail: detail,
      reportsGenerated: result.reportsGenerated
    };
  } catch (error) {
    const message = String(error && error.message ? error.message : error);
    record('Failed', 'Report generation threw an error.', '', '', message);
    return { success: false, outcome: 'failed', error: message, detail: message };
  } finally {
    try {
      lock.releaseLock();
    } catch (releaseError) {
      console.error('Could not release the Reportify document lock:', releaseError);
    }
  }
}

/* =======================================================================
 * Conditional report sections
 * ---------------------------------------------------------------------
 * A section is a block of a template marked with {{#section:Name}} and
 * {{/section:Name}} (Docs), or a slide carrying {{#section:Name}} (Slides),
 * bound to a range in this spreadsheet. When that range holds no data rows a
 * conditional section is dropped from the output entirely — unless the user
 * chose to keep it and show their own placeholder text instead.
 * ======================================================================= */

function normaliseSections_(sections) {
  const out = [];
  (sections || []).forEach(function (section) {
    if (!section) return;
    const name = String(section.name || '').trim();
    if (!name) return;
    out.push({
      name: name,
      sheetName: String(section.sheetName || '').trim(),
      rangeNotation: String(section.rangeNotation || '').trim(),
      hasHeader: section.hasHeader !== false,
      conditional: section.conditional !== false,
      emptyBehaviour: section.emptyBehaviour === 'placeholder' ? 'placeholder' : 'omit',
      placeholderText: String(section.placeholderText || '').trim()
    });
  });
  return out;
}

/**
 * Counts the data rows a section's range actually resolves to.
 */
function countSectionRows_(section) {
  try {
    const sheet = resolveDataSheet_(section.sheetName);
    const range = section.rangeNotation
      ? sheet.getRange(section.rangeNotation)
      : sheet.getDataRange();
    const values = range.getValues();

    let filled = 0;
    for (let r = 0; r < values.length; r++) {
      const row = values[r];
      for (let c = 0; c < row.length; c++) {
        if (row[c] !== '' && row[c] !== null && row[c] !== undefined) {
          filled++;
          break;
        }
      }
    }
    if (section.hasHeader && filled > 0) filled--;

    return { rows: filled, error: '' };
  } catch (e) {
    return { rows: -1, error: e.message || String(e) };
  }
}

/**
 * Decides, once per generation run, what happens to each section.
 */
function resolveTemplateSections_(template) {
  return normaliseSections_(template && template.sections).map(function (section) {
    const counted = countSectionRows_(section);
    const rangeLabel = section.rangeNotation || 'its data range';
    const resolved = {
      name: section.name,
      conditional: section.conditional,
      emptyBehaviour: section.emptyBehaviour,
      placeholderText: section.placeholderText || ('No rows found in ' + rangeLabel + '.'),
      rows: counted.rows,
      error: counted.error,
      omit: false,
      reason: ''
    };

    if (counted.error) {
      resolved.reason = 'kept: its data range could not be read (' + counted.error + ')';
    } else if (!section.conditional) {
      resolved.reason = 'kept: not marked conditional';
    } else if (counted.rows > 0) {
      resolved.reason = 'kept: ' + counted.rows + ' data row(s) in ' + rangeLabel;
    } else if (section.emptyBehaviour === 'placeholder') {
      resolved.reason = 'kept with the placeholder text you chose: 0 data rows in ' + rangeLabel;
    } else {
      resolved.omit = true;
      resolved.reason = 'omitted: 0 data rows in ' + rangeLabel;
    }

    return resolved;
  });
}

function sectionStartMarker_(name) {
  return '{{#section:' + name + '}}';
}

function sectionEndMarker_(name) {
  return '{{/section:' + name + '}}';
}

function childText_(child) {
  try {
    if (child && typeof child.getText === 'function') return String(child.getText());
    if (child && typeof child.asText === 'function') return String(child.asText().getText());
  } catch (e) {
    console.error('Could not read a template element:', e);
  }
  return '';
}

function setChildText_(child, text) {
  try {
    if (child && typeof child.setText === 'function') child.setText(text);
  } catch (e) {
    console.error('Could not rewrite a template element:', e);
  }
}

function stripMarker_(child, marker) {
  const text = childText_(child);
  if (text.indexOf(marker) === -1) return;
  setChildText_(child, text.split(marker).join('').trim());
}

/**
 * Removes children[fromIndex..toIndex] from a Docs body, keeping the body
 * legal (Apps Script refuses to remove the very last paragraph).
 */
function removeBodyChildren_(body, children, fromIndex, toIndex, notes, sectionName) {
  if (toIndex < fromIndex) return 0;
  const count = toIndex - fromIndex + 1;
  if (body.getNumChildren() <= count) {
    body.appendParagraph('');
  }
  let removed = 0;
  for (let i = fromIndex; i <= toIndex; i++) {
    try {
      body.removeChild(children[i]);
      removed++;
    } catch (e) {
      notes.push(sectionName + ': one element could not be removed (' + (e.message || e) + ')');
    }
  }
  return removed;
}

/**
 * Applies the resolved sections to a generated Google Doc.
 * @return {string[]} one note per section describing what was done
 */
function applyDocSections_(body, resolvedSections) {
  const notes = [];
  (resolvedSections || []).forEach(function (section) {
    try {
      const startMarker = sectionStartMarker_(section.name);
      const endMarker = sectionEndMarker_(section.name);

      const children = [];
      const total = body.getNumChildren();
      for (let i = 0; i < total; i++) children.push(body.getChild(i));

      let startIndex = -1;
      let endIndex = -1;
      for (let i = 0; i < children.length; i++) {
        const text = childText_(children[i]);
        if (startIndex === -1) {
          if (text.indexOf(startMarker) !== -1) {
            startIndex = i;
            if (text.indexOf(endMarker) !== -1) {
              endIndex = i;
              break;
            }
          }
        } else if (text.indexOf(endMarker) !== -1) {
          endIndex = i;
          break;
        }
      }

      if (startIndex === -1) {
        notes.push(section.name + ': ' + startMarker + ' was not found in the template');
        return;
      }
      if (endIndex === -1) {
        notes.push(section.name + ': ' + endMarker + ' was not found, so the section was left as written');
        stripMarker_(children[startIndex], startMarker);
        return;
      }

      if (section.omit) {
        removeBodyChildren_(body, children, startIndex, endIndex, notes, section.name);
        notes.push(section.name + ' ' + section.reason);
        return;
      }

      const showPlaceholder = section.conditional && !section.error &&
        section.rows === 0 && section.emptyBehaviour === 'placeholder';

      if (showPlaceholder) {
        removeBodyChildren_(body, children, startIndex + 1, endIndex, notes, section.name);
        setChildText_(children[startIndex], section.placeholderText);
      } else {
        stripMarker_(children[startIndex], startMarker);
        if (endIndex !== startIndex) stripMarker_(children[endIndex], endMarker);
      }
      notes.push(section.name + ' ' + section.reason);
    } catch (e) {
      notes.push(section.name + ': could not be processed (' + (e.message || e) + ')');
    }
  });
  return notes;
}

function slideText_(slide) {
  let text = '';
  try {
    slide.getShapes().forEach(function (shape) {
      try {
        text += shape.getText().asString() + '\n';
      } catch (e) {
        // Not every shape holds text.
      }
    });
  } catch (e) {
    console.error('Could not read a slide:', e);
  }
  return text;
}

function replaceSlideText_(slide, marker, replacement) {
  try {
    slide.getShapes().forEach(function (shape) {
      try {
        const textRange = shape.getText();
        const value = textRange.asString();
        if (value.indexOf(marker) === -1) return;
        textRange.setText(value.split(marker).join(replacement));
      } catch (e) {
        // Not every shape holds text.
      }
    });
  } catch (e) {
    console.error('Could not rewrite a slide:', e);
  }
}

/**
 * Applies the resolved sections to a generated Google Slides presentation.
 * A slide carrying {{#section:Name}} belongs to that section.
 * @return {string[]} one note per section describing what was done
 */
function applySlideSections_(presentation, resolvedSections) {
  const notes = [];
  (resolvedSections || []).forEach(function (section) {
    const startMarker = sectionStartMarker_(section.name);
    const endMarker = sectionEndMarker_(section.name);
    let matched = 0;

    presentation.getSlides().forEach(function (slide) {
      if (slideText_(slide).indexOf(startMarker) === -1) return;
      matched++;

      if (section.omit) {
        try {
          slide.remove();
        } catch (e) {
          notes.push(section.name + ': a slide could not be removed (' + (e.message || e) + ')');
        }
        return;
      }

      const showPlaceholder = section.conditional && !section.error &&
        section.rows === 0 && section.emptyBehaviour === 'placeholder';
      replaceSlideText_(slide, startMarker, showPlaceholder ? section.placeholderText : '');
      replaceSlideText_(slide, endMarker, '');
    });

    notes.push(matched
      ? section.name + ' ' + section.reason + ' (' + matched + ' slide(s))'
      : section.name + ': ' + startMarker + ' was not found on any slide');
  });
  return notes;
}

/**
 * Replaces the conditional sections stored against a template.
 */
function updateTemplateSections(templateId, sections) {
  try {
    const template = getReportTemplate(templateId);
    if (!template) {
      return { success: false, error: 'Template not found' };
    }
    template.sections = normaliseSections_(sections);
    saveReportTemplate(templateId, template);
    return { success: true, sections: template.sections };
  } catch (error) {
    console.error('Error updating template sections:', error);
    return { success: false, error: error.message || String(error) };
  }
}

/**
 * Evaluates a template's sections against the data as it stands right now, so
 * the user can see what a run would omit before scheduling it.
 */
function previewTemplateSections(templateId) {
  try {
    const template = getReportTemplate(templateId);
    if (!template) {
      return { success: false, error: 'Template not found' };
    }
    return {
      success: true,
      sections: resolveTemplateSections_(template).map(function (section) {
        return {
          name: section.name,
          rows: section.rows,
          omit: section.omit,
          reason: section.reason,
          error: section.error
        };
      })
    };
  } catch (error) {
    console.error('Error previewing template sections:', error);
    return { success: false, error: error.message || String(error) };
  }
}

/**
 * Shows about dialog
 */
function showAbout() {
  const ui = SpreadsheetApp.getUi();
  ui.alert(
    'About Reportify',
    `Reportify v${REPORTIFY_VERSION}\n\n` +
    'Automated Report Generation for Google Sheets\n' +
    'Created by Isreal Oyarinde\n\n' +
    'Features:\n' +
    '• Template-based report generation\n' +
    '• Google Docs and Slides integration\n' +
    '• Bulk report creation\n' +
    '• Email distribution\n' +
    '• Scheduled runs on Apps Script time-driven triggers,\n' +
    '  in a timezone you choose, logged to the\n' +
    '  "' + RUN_LOG_SHEET_NAME + '" sheet\n' +
    '• Conditional sections that drop out when their data is empty\n' +
    '• Usage analytics and generation history',
    ui.ButtonSet.OK
  );
}

/**
 * Menu function to generate reports
 */
function generateReportsFromMenu() {
  SpreadsheetApp.getUi().alert(
    'Generate Reports',
    'Please use the Report Builder sidebar to generate reports with more options and control.',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

/**
 * Opens the report history dialog
 */
function openReportHistory() {
  try {
    const html = HtmlService.createHtmlOutputFromFile('History')
      .setTitle('Report History')
      .setWidth(800)
      .setHeight(600);
    SpreadsheetApp.getUi().showModalDialog(html, 'Report Generation History');
  } catch (error) {
    console.error('Error opening history:', error);
    SpreadsheetApp.getUi().alert('Error opening history. Please try again.');
  }
}

/**
 * Opens the settings dialog
 */
function openSettings() {
  try {
    const html = HtmlService.createHtmlOutputFromFile('Settings')
      .setTitle('Reportify Settings')
      .setWidth(600)
      .setHeight(500);
    SpreadsheetApp.getUi().showModalDialog(html, 'Settings');
  } catch (error) {
    console.error('Error opening settings:', error);
    SpreadsheetApp.getUi().alert('Error opening settings. Please try again.');
  }
}

/**
 * Include external HTML files
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Gets version information
 */
function getVersion() {
  return {
    version: REPORTIFY_VERSION,
    name: 'Reportify',
    author: 'Isreal Oyarinde'
  };
}

/**
 * The timezone the user is actually looking at.
 *
 * Session.getScriptTimeZone() returns whatever the manifest pins, which is one
 * fixed zone for everyone. Rendering a date with it shows the wrong time to
 * every user outside that zone, and near midnight the wrong DAY — a wrong
 * invoice date, a wrong due date. The spreadsheet's own timezone is the one the
 * user set and the one the sheet displays, so dates are rendered in that.
 *
 * The script zone is used only where there is no active spreadsheet at all (an
 * installable trigger, an API execution), because nothing better exists there.
 */
function userTimeZone_() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (ss) return ss.getSpreadsheetTimeZone();
  } catch (error) {
    // no active spreadsheet; fall back below
  }
  return Session.getScriptTimeZone();
}


/**
 * Runs once, the moment the add-on is installed.
 *
 * Without this the menu only appears the next time the file is opened, so a
 * new user installs the add-on, looks at an unchanged spreadsheet, and
 * reasonably concludes it is broken. onOpen builds the same menu, so this
 * simply runs it now.
 */
function onInstall(e) {
  onOpen(e);
}
