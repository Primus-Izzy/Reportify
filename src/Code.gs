/**
 * Reportify - Automated Report Generation for Google Sheets
 * Author: Isreal Oyarinde
 * 
 * A Google Sheets add-on that automates the creation of reports 
 * in Google Docs and Google Slides by merging spreadsheet data into templates.
 */

/*
 * Version 1.2.0 note. Reportify asks only for the drive.file scope: with DriveApp it can open the
 * template files the user picks in Google's file picker (in the Template Manager) and the files and
 * folders it creates itself (the report copies and the reports folder), nothing else in Drive. It
 * never lists or searches Drive. The picker needs two script properties, set once by the publisher:
 * PICKER_API_KEY and PICKER_APP_ID (see getPickerConfig). A template saved by 1.1.0 from a pasted ID
 * does not open under drive.file until its file is picked again ("Pick file again").
 */

// Global constants
const REPORTIFY_VERSION = '1.2.0';
const MAX_REPORTS_PER_BATCH = 50;
const PLACEHOLDER_PATTERN = /\{\{([^}]+)\}\}/g;
const DEFAULT_REPORT_FOLDER = 'Reportify Reports';
/** Reports are created one by one; stop before the 6-minute Apps Script limit and say how many are left. */
const GENERATION_TIME_BUDGET_MS = 270000;
/** A document property holds at most 9 KB, so the history keeps the newest runs that fit in this many characters. */
const HISTORY_MAX_CHARS = 8000;
const HISTORY_RESULTS_PER_RUN = 10;
const HISTORY_KEY = 'reportify_history';
const REPORT_FOLDER_IDS_KEY = 'reportify_folder_ids';

// --- Template files, picked with Google's file picker (drive.file) -------
/** A Drive file ID as Google's file picker returns it; links, names and other text are refused. */
const TEMPLATE_FILE_ID = /^[A-Za-z0-9_-]{10,}$/;
/** Saved template IDs: 'template_' and a UUID (a number of milliseconds in the oldest versions). */
const TEMPLATE_RECORD_ID = /^template_[A-Za-z0-9-]+$/;
/** The Drive type a template file must have, for each template type. */
const TEMPLATE_FILE_TYPES = {
  doc: { mimeType: 'application/vnd.google-apps.document', label: 'Google Doc' },
  slides: { mimeType: 'application/vnd.google-apps.presentation', label: 'Google Slides presentation' }
};
const PICKER_NOT_SET_UP = 'The file picker is not set up yet. The add-on\'s publisher needs to add PICKER_API_KEY and PICKER_APP_ID to the script properties (see PUBLISHING.md).';
/** The Template Manager dialog. Google's file picker opens inside it, 2 pixels smaller for the border. */
const TEMPLATE_MANAGER_DIALOG = { width: 800, height: 600 };

// --- Scheduling ---------------------------------------------------------
// The one top-level function Apps Script calls from the time-driven trigger.
const SCHEDULE_HANDLER = 'runScheduledReportify';
// The schedule is stored per user and per spreadsheet (an add-on trigger belongs to one user in one document).
const SCHEDULE_CONFIG_KEY_PREFIX = 'reportify_schedule_config:';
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

// A starting list of IANA zones offered in the schedule UI. The spreadsheet's own zone is always
// offered first (and is the default), and any zone the user already stored is kept, so this list
// never limits the choice.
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
 * Creates the menu when the spreadsheet is opened. Only builds the menu: in AuthMode.NONE
 * (installed, not yet used in this file) nothing else is allowed.
 */
function onOpen(e) {
  try {
    const ui = SpreadsheetApp.getUi();
    ui.createAddonMenu()
      .addItem('Open Report Builder', 'openReportBuilder')
      .addItem('Template Manager', 'openTemplateManager')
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
      .setTitle('Reportify - Report Builder');
    SpreadsheetApp.getUi().showSidebar(html);
  } catch (error) {
    console.error('Error opening report builder:', error);
    SpreadsheetApp.getUi().alert('Error opening report builder: ' + error.message);
  }
}

/**
 * Opens the template manager dialog. Google's file picker for the template file opens inside this
 * dialog (only one modal dialog can be open), so the page is told the dialog's size.
 */
function openTemplateManager() {
  try {
    const template = HtmlService.createTemplateFromFile('TemplateManager');
    template.dialogWidth = TEMPLATE_MANAGER_DIALOG.width;
    template.dialogHeight = TEMPLATE_MANAGER_DIALOG.height;
    const html = template.evaluate()
      .setWidth(TEMPLATE_MANAGER_DIALOG.width)
      .setHeight(TEMPLATE_MANAGER_DIALOG.height);
    SpreadsheetApp.getUi().showModalDialog(html, 'Template Manager');
  } catch (error) {
    console.error('Error opening template manager:', error);
    SpreadsheetApp.getUi().alert('Error opening template manager: ' + error.message);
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
 * Reads the report data: the first row holds the column headers and every
 * later row that is not completely empty is one record. Values are read as
 * they are displayed in the sheet (dates, currency and zeros included), so
 * what lands in a report is what the user sees.
 */
function readReportData_(rangeNotation, sheetName) {
  const sheet = resolveDataSheet_(sheetName);
  const notation = String(rangeNotation || '').trim();
  let range;
  try {
    range = notation ? sheet.getRange(notation) : sheet.getDataRange();
  } catch (error) {
    throw new Error('"' + notation + '" is not a valid range. Use a range such as A1:E100.');
  }
  const values = range.getDisplayValues();
  const headers = (values[0] || []).map(function (header) { return String(header).trim(); });
  if (!headers.some(function (header) { return header !== ''; })) {
    throw new Error('The first row of the data is empty. Put the column names in the first row and one record per row below it.');
  }
  const rows = values.slice(1).filter(function (row) {
    return row.some(function (cell) { return String(cell).trim() !== ''; });
  });
  return {
    sheet: range.getSheet().getName(),
    range: range.getA1Notation(),
    headers: headers,
    rows: rows,
    blankRows: values.length - 1 - rows.length
  };
}

/**
 * Describes the data for the sidebar: headers and counts (plain text only).
 */
function getSheetData(rangeNotation, sheetName) {
  try {
    const data = readReportData_(rangeNotation, sheetName);
    return {
      success: true,
      headers: data.headers,
      rowCount: data.rows.length,
      rangeInfo: {
        sheet: data.sheet,
        range: data.range,
        numRows: data.rows.length + 1,
        numCols: data.headers.length,
        blankRows: data.blankRows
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
 * Checks a template file the user picked: a Drive file ID (no link or other text), a file DriveApp
 * can open, of the template's type, that Docs or Slides can open. With drive.file, DriveApp opens
 * only the files the user picked and the files Reportify created, and generation copies the file
 * with DriveApp, so this is exactly the access generation needs. Drive's own error is never shown.
 * @param {*} fileId the ID the file picker returned
 * @param {string} type 'doc' or 'slides'
 * @param {string} pickButton the button that picks the file, named in the messages
 * @return {{file: Object, error: string}} the opened Drive file, or an error for the user
 */
function checkTemplateFile_(fileId, type, pickButton) {
  if (!Object.prototype.hasOwnProperty.call(TEMPLATE_FILE_TYPES, type)) {
    return { file: null, error: 'Template type must be "doc" or "slides"' };
  }
  const kind = TEMPLATE_FILE_TYPES[type];
  if (fileId === undefined || fileId === null || fileId === '') {
    return { file: null, error: 'Pick the template file first: click ' + pickButton + '.' };
  }
  if (typeof fileId !== 'string' || !TEMPLATE_FILE_ID.test(fileId)) {
    return { file: null, error: 'That is not a Google Drive file ID. Reportify can only use template files you pick. Click ' + pickButton + ' and choose the file.' };
  }
  let file;
  try {
    file = DriveApp.getFileById(fileId);
  } catch (error) {
    return {
      file: null,
      error: 'Reportify can only use template files you pick. Click ' + pickButton + ' and choose it. ' +
        'If this keeps happening with a file you picked, the add-on\'s publisher needs to check the PICKER_APP_ID script property (see PUBLISHING.md).'
    };
  }
  const name = String(file.getName());
  if (String(file.getMimeType()) !== kind.mimeType) {
    return { file: null, error: '"' + name + '" is not a ' + kind.label + '. Pick a ' + kind.label + ' as the template file.' };
  }
  try {
    if (type === 'doc') {
      DocumentApp.openById(fileId);
    } else {
      SlidesApp.openById(fileId);
    }
  } catch (error) {
    return { file: null, error: 'Cannot open "' + name + '" as a ' + kind.label + '. Check that you can open the file, then pick it again.' };
  }
  return { file: file, error: '' };
}

/**
 * Creates a new report template configuration. The template file must be one the user picked in
 * the Template Manager (its Drive file ID); a pasted link or ID is refused.
 */
function createReportTemplate(templateConfig) {
  try {
    const config = Object.assign({}, templateConfig || {});

    // Validate template configuration
    const validation = validateTemplateConfig(config);
    if (!validation.isValid) {
      throw new Error(validation.error);
    }
    
    const templateId = 'template_' + Utilities.getUuid();
    
    const template = {
      id: templateId,
      name: String(config.name).trim(),
      description: String(config.description || '').trim(),
      type: config.type, // 'doc' or 'slides'
      sourceId: config.sourceId,
      placeholders: config.placeholders || [],
      sections: normaliseSections_(config.sections),
      emailSettings: config.emailSettings || {},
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
  if (!config || !config.name || String(config.name).trim() === '') {
    return { isValid: false, error: 'Template name is required' };
  }
  
  if (!config.type || ['doc', 'slides'].indexOf(config.type) === -1) {
    return { isValid: false, error: 'Template type must be "doc" or "slides"' };
  }
  
  // The file must be a picked file of the template's type that Reportify can open and copy.
  const check = checkTemplateFile_(config.sourceId, config.type, 'Pick template file');
  if (check.error) {
    return { isValid: false, error: check.error };
  }
  
  return { isValid: true };
}

/**
 * Runs a read-modify-write of document properties one user at a time.
 */
function withDocumentLock_(work) {
  const lock = LockService.getDocumentLock();
  if (!lock) return work();
  lock.waitLock(10000);
  try {
    return work();
  } finally {
    lock.releaseLock();
  }
}

/**
 * Saves report template to PropertiesService
 */
function saveReportTemplate(templateId, template) {
  try {
    withDocumentLock_(function () {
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
    });

    return true;
  } catch (error) {
    console.error('Error saving template:', error);
    throw new Error('Failed to save the template: ' + error.message +
      ' (a template with very many sections or a very long description can exceed the 9 KB storage limit)');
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
    withDocumentLock_(function () {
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
    });
    
    return { success: true };
  } catch (error) {
    console.error('Error deleting template:', error);
    return { success: false, error: error.message };
  }
}

/**
 * Points a saved template at a file the user picked again ("Pick file again" in the Template
 * Manager). A template saved by 1.1.0 holds a pasted ID that drive.file does not open; picking the
 * file gives Reportify access to it. The file is checked as for a new template (a Drive file ID that
 * DriveApp opens, of the template's own type) before anything is saved, and the template is then
 * updated under the document lock.
 * @param {string} templateId the saved template
 * @param {string} fileId the Drive file ID the file picker returned
 * @return {{success: boolean, fileName: string, template: Object, error: string}}
 */
function updateTemplateSource(templateId, fileId) {
  try {
    const notFound = 'Template not found. It may have been deleted: click Refresh.';
    const template = typeof templateId === 'string' && TEMPLATE_RECORD_ID.test(templateId)
      ? getReportTemplate(templateId)
      : null;
    if (!template) {
      throw new Error(notFound);
    }
    const check = checkTemplateFile_(fileId, template.type, '"Pick file again"');
    if (check.error) {
      throw new Error(check.error);
    }
    const detected = extractPlaceholders(fileId, template.type);
    const updated = withDocumentLock_(function () {
      const current = getReportTemplate(templateId);
      if (!current) throw new Error(notFound);
      current.sourceId = fileId;
      current.placeholders = detected.success ? detected.placeholders : [];
      PropertiesService.getDocumentProperties()
        .setProperty(`reportify_template_${templateId}`, JSON.stringify(current));
      return current;
    });
    return { success: true, fileName: String(check.file.getName()), template: updated };
  } catch (error) {
    console.error('Error changing the template file:', error);
    return { success: false, error: error.message };
  }
}

/**
 * What Google's file picker in the Template Manager needs: the user's OAuth token (so the picker
 * opens without asking again), the publisher's API key (restricted to the Google Picker API) and the
 * Cloud project number, the app ID that receives access to the picked file. The token is only
 * returned to the dialog; it is never logged or stored.
 * @return {{token: string, apiKey: string, appId: string}}
 */
function getPickerConfig() {
  const properties = PropertiesService.getScriptProperties();
  const apiKey = String(properties.getProperty('PICKER_API_KEY') || '').trim();
  const appId = String(properties.getProperty('PICKER_APP_ID') || '').trim();
  if (!apiKey || !appId) throw new Error(PICKER_NOT_SET_UP);
  return { token: ScriptApp.getOAuthToken(), apiKey: apiKey, appId: appId };
}

/**
 * Text of every Slides shape and table cell on a slide (placeholders can sit in tables too).
 */
function slideTextParts_(slide) {
  const parts = [];
  slide.getShapes().forEach(function (shape) {
    try {
      parts.push(shape.getText().asString());
    } catch (e) {
      // Not every shape holds text.
    }
  });
  slide.getTables().forEach(function (table) {
    for (let r = 0; r < table.getNumRows(); r++) {
      for (let c = 0; c < table.getNumColumns(); c++) {
        try {
          parts.push(table.getCell(r, c).getText().asString());
        } catch (e) {
          // Merged or empty cell.
        }
      }
    }
  });
  return parts;
}

/**
 * Extracts placeholders from a template document. The first argument is the
 * template file's Drive file ID, as the file picker returns it.
 */
function extractPlaceholders(templateId, templateType) {
  try {
    const fileId = typeof templateId === 'string' ? templateId : '';
    if (!TEMPLATE_FILE_ID.test(fileId)) {
      throw new Error('That is not a Google Drive file ID. Click Pick template file and choose the template.');
    }
    let content = '';
    
    if (templateType === 'doc') {
      const doc = DocumentApp.openById(fileId);
      const parts = [doc.getBody().getText()];
      const header = doc.getHeader();
      const footer = doc.getFooter();
      if (header) parts.push(header.getText());
      if (footer) parts.push(footer.getText());
      content = parts.join('\n');
    } else if (templateType === 'slides') {
      const presentation = SlidesApp.openById(fileId);
      content = presentation.getSlides().map(slide => slideTextParts_(slide).join(' ')).join(' ');
    } else {
      throw new Error('Template type must be "doc" or "slides"');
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
    PLACEHOLDER_PATTERN.lastIndex = 0;
    return {
      success: false,
      error: error.message
    };
  }
}

/**
 * Validate Setup in the sidebar: the placeholders of a saved template, once Reportify can open its
 * file the way Generate Reports does. Docs and Slides can read any file the user can, but with
 * drive.file DriveApp (which copies the template) opens only files the user picked, so without
 * this check a template saved by 1.1.0 would pass Validate Setup and then fail in Generate Reports.
 * @param {string} templateId the saved template's ID
 * @return {{success: boolean, placeholders: string[]}|{success: boolean, error: string}}
 */
function getTemplatePlaceholders(templateId) {
  try {
    const template = typeof templateId === 'string' && TEMPLATE_RECORD_ID.test(templateId)
      ? getReportTemplate(templateId)
      : null;
    if (!template) {
      throw new Error('Template not found. It may have been deleted: choose another template.');
    }
    openTemplateSource_(template);
    return extractPlaceholders(template.sourceId, template.type);
  } catch (error) {
    return { success: false, error: error.message };
  }
}

/** Escapes text for use inside a regular expression. */
function escapeRegExp_(text) {
  return String(text).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

/**
 * The (case-insensitive, whitespace tolerant) pattern for one {{placeholder}}. Docs
 * replaceText takes an RE2 pattern string.
 */
function placeholderPattern_(key) {
  return '(?i)\\{\\{\\s*' + escapeRegExp_(key) + '\\s*\\}\\}';
}

/**
 * Docs replaceText treats $ and \ in the replacement as references; escape them so values such
 * as "$1,200" or "C:\temp" are inserted as they are.
 */
function escapeReplacement_(value) {
  return String(value).replace(/[\\$]/g, '\\$&');
}

/**
 * Replaces the {{placeholders}} in one text of a record (email subject, body).
 */
function renderPlaceholders_(text, dataMap) {
  if (!text) return '';
  const byName = {};
  Object.keys(dataMap || {}).forEach(function (key) { byName[key.trim().toLowerCase()] = String(dataMap[key]); });
  return String(text).replace(/\{\{\s*([^{}]+?)\s*\}\}/g, function (whole, name) {
    const key = name.toLowerCase();
    return Object.prototype.hasOwnProperty.call(byName, key) ? byName[key] : whole;
  });
}

/**
 * Generates reports based on template and data
 */
function generateReports(templateId, dataRange, options) {
  options = options || {};
  const started = Date.now();
  try {
    const template = getReportTemplate(templateId);
    if (!template) {
      throw new Error('Template not found. It may have been deleted: choose another template.');
    }
    // Opened before anything is created, so a template file Reportify cannot open (one saved by
    // 1.1.0 from a pasted ID, or deleted) creates no folder and no copy.
    const sourceFile = openTemplateSource_(template);

    const sheetData = readReportData_(dataRange, options.sheetName || null);
    const headers = sheetData.headers;
    const data = sheetData.rows;
    if (data.length === 0) {
      throw new Error('There are no data rows in ' + sheetData.sheet + '!' + sheetData.range + '. Put one record per row under the header row.');
    }

    // Decide which conditional sections survive this run. Evaluated once,
    // because a section is bound to a range in the spreadsheet rather than to
    // an individual data row.
    const resolvedSections = resolveTemplateSections_(template);
    const omittedSections = resolvedSections
      .filter(function (section) { return section.omit; })
      .map(function (section) { return { name: section.name, reason: section.reason }; });

    // Limit batch size (explicit option, then user's saved default, capped at the hard limit)
    const userSettings = getUserSettings();
    const requestedBatch = parseInt(options.batchSize, 10) || userSettings.defaultBatchSize || MAX_REPORTS_PER_BATCH;
    const batchSize = Math.min(data.length, Math.max(1, requestedBatch), MAX_REPORTS_PER_BATCH);
    const reportJobs = [];
    const failedJobs = [];
    const sectionNotes = [];
    const context = {
      stamp: Utilities.formatDate(new Date(), spreadsheetTimeZone_(), 'yyyy-MM-dd HHmm'),
      folder: options.saveToFolder ? getReportFolder_(userSettings.reportFolder) : null,
      sourceFile: sourceFile
    };
    let processed = 0;
    let timedOut = false;

    for (let i = 0; i < batchSize; i++) {
      if (i > 0 && Date.now() - started > GENERATION_TIME_BUDGET_MS) {
        timedOut = true;
        break;
      }
      const rowData = data[i];

      // Create mapping object
      const dataMap = {};
      headers.forEach((header, index) => {
        if (header) dataMap[header] = rowData[index] === undefined ? '' : rowData[index];
      });

      // Generate individual report
      const reportResult = generateSingleReport(template, dataMap, i + 1, resolvedSections, context);
      processed++;
      (reportResult.sectionNotes || []).forEach(function (note) {
        if (sectionNotes.indexOf(note) === -1) sectionNotes.push(note);
      });
      if (reportResult.success) {
        reportJobs.push(reportResult);
      } else {
        failedJobs.push(reportResult);
      }
    }

    // Rows that were not turned into reports are named, never dropped silently.
    const notProcessed = data.length - processed;
    let notProcessedReason = '';
    if (notProcessed > 0) {
      notProcessedReason = timedOut
        ? 'the run stopped before the Apps Script time limit'
        : 'a run creates at most ' + batchSize + ' report(s)';
    }

    // Placeholders of the template that no column provides stay as {{text}} in the reports.
    const unmatched = unmatchedPlaceholders_(template, headers);

    // Update template usage
    updateTemplateUsage(templateId);

    // Save generation history. Failures are kept alongside successes so the
    // history never overstates what was produced.
    saveReportHistory({
      templateId: templateId,
      templateName: template.name,
      dataRange: sheetData.sheet + '!' + sheetData.range,
      reportCount: reportJobs.length,
      failureCount: failedJobs.length,
      notProcessed: notProcessed,
      sectionsOmitted: omittedSections,
      timestamp: new Date().toISOString(),
      results: reportJobs.concat(failedJobs)
    });

    // Honour the "Email reports after generation" option collected by the sidebar.
    let emailSummary = null;
    if (options.emailReports && options.emailConfig) {
      emailSummary = emailGeneratedReports_(reportJobs, options.emailConfig);
    }

    const plain = function (job) {
      return {
        success: job.success,
        reportId: job.reportId,
        reportName: job.reportName,
        reportUrl: job.reportUrl,
        error: job.error,
        row: job.row
      };
    };

    return {
      success: true,
      reportsGenerated: reportJobs.length,
      reportsFailed: failedJobs.length,
      reports: reportJobs.concat(failedJobs).map(plain),
      failures: failedJobs.map(plain),
      notProcessed: notProcessed,
      notProcessedReason: notProcessedReason,
      unmatchedPlaceholders: unmatched,
      sectionsOmitted: omittedSections,
      sectionNotes: sectionNotes,
      emailSummary: emailSummary,
      folderName: context.folder ? context.folder.getName() : '',
      folderUrl: context.folder ? context.folder.getUrl() : ''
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
 * The template's file, opened with DriveApp as generation needs it. With drive.file this works for
 * a file the user picked. A template saved by 1.1.0 from a pasted ID (or whose file was deleted)
 * gets a plain message that names the template and says how to fix it; Drive's error is not shown.
 */
function openTemplateSource_(template) {
  const fileId = template.sourceId;
  if (typeof fileId === 'string' && TEMPLATE_FILE_ID.test(fileId)) {
    try {
      return DriveApp.getFileById(fileId);
    } catch (error) {
      // not picked (drive.file), or deleted: explained below
    }
  }
  throw new Error('Reportify cannot open the template file of "' + template.name + '". Open Template Manager and click "Pick file again" for this template.');
}

/**
 * Placeholders the template uses that no data column provides (compared without regard to case).
 */
function unmatchedPlaceholders_(template, headers) {
  try {
    const found = extractPlaceholders(template.sourceId, template.type);
    if (!found.success) return [];
    const available = {};
    headers.forEach(function (header) { available[header.toLowerCase()] = true; });
    return found.placeholders.filter(function (name) { return !available[name.toLowerCase()]; });
  } catch (error) {
    return [];
  }
}

/**
 * The Drive folder generated reports are saved in (created on first use).
 */
function getReportFolder_(name) {
  const folderName = String(name || '').trim() || DEFAULT_REPORT_FOLDER;
  const properties = PropertiesService.getUserProperties();
  let ids = {};
  try {
    ids = JSON.parse(properties.getProperty(REPORT_FOLDER_IDS_KEY) || '{}') || {};
  } catch (e) {
    ids = {};
  }
  if (ids[folderName]) {
    try {
      const saved = DriveApp.getFolderById(ids[folderName]);
      if (!saved.isTrashed()) return saved;
    } catch (e) {
      // deleted or no longer accessible: create it again below
    }
  }
  const folder = DriveApp.createFolder(folderName);
  ids[folderName] = folder.getId();
  properties.setProperty(REPORT_FOLDER_IDS_KEY, JSON.stringify(ids));
  return folder;
}

/**
 * Merges the data into a copy of a Google Doc (body, header and footer).
 */
function mergeIntoDoc_(doc, dataMap) {
  const containers = [doc.getBody()];
  const header = doc.getHeader();
  const footer = doc.getFooter();
  if (header) containers.push(header);
  if (footer) containers.push(footer);
  Object.keys(dataMap).forEach(function (key) {
    const pattern = placeholderPattern_(key);
    const value = escapeReplacement_(dataMap[key]);
    containers.forEach(function (container) { container.replaceText(pattern, value); });
  });
}

/**
 * Merges the data into a copy of a presentation. Slides replaces text literally and keeps its
 * formatting; {{Name}} and {{ Name }} are both recognised, in any letter case.
 */
function mergeIntoSlides_(presentation, dataMap) {
  Object.keys(dataMap).forEach(function (key) {
    const value = String(dataMap[key]);
    presentation.replaceAllText('{{' + key + '}}', value, false);
    presentation.replaceAllText('{{ ' + key + ' }}', value, false);
  });
}

/**
 * Generates a single report from template and data
 */
function generateSingleReport(template, dataMap, index, resolvedSections, context) {
  const sections = resolvedSections || [];
  const run = context || {};
  let sectionNotes = [];
  try {
    let generatedDoc;
    let reportUrl;
    let reportId;
    const kind = template.type === 'doc' ? 'Report' : 'Presentation';
    const reportName = `${template.name} - ${kind} ${index}` + (run.stamp ? ` (${run.stamp})` : '');
    const sourceFile = run.sourceFile || DriveApp.getFileById(template.sourceId);
    const copiedFile = run.folder ? sourceFile.makeCopy(reportName, run.folder) : sourceFile.makeCopy(reportName);

    if (template.type === 'doc') {
      // Open the copied document
      generatedDoc = DocumentApp.openById(copiedFile.getId());
      const body = generatedDoc.getBody();

      // Conditional sections are resolved before the data merge, so an omitted
      // block never has placeholders substituted into it.
      sectionNotes = applyDocSections_(body, sections);

      // Replace placeholders
      mergeIntoDoc_(generatedDoc, dataMap);

    } else if (template.type === 'slides') {
      // Open the copied presentation
      generatedDoc = SlidesApp.openById(copiedFile.getId());

      // Remove or annotate section slides first, then merge data into what is left.
      sectionNotes = applySlideSections_(generatedDoc, sections);
      mergeIntoSlides_(generatedDoc, dataMap);
    } else {
      throw new Error('Template type must be "doc" or "slides"');
    }

    reportId = generatedDoc.getId();
    reportUrl = generatedDoc.getUrl();
    // Save now: a PDF export for email reads the saved file, and unsaved edits would be missing.
    generatedDoc.saveAndClose();
    
    return {
      success: true,
      reportId: reportId,
      reportName: reportName,
      reportUrl: reportUrl,
      row: index,
      sectionNotes: sectionNotes,
      dataUsed: dataMap
    };

  } catch (error) {
    console.error('Error generating single report:', error);
    return {
      success: false,
      error: 'Row ' + index + ': ' + error.message,
      row: index,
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
 * The part of a run that is kept in the history: counts, and the first reports with their links.
 * Row data is never stored there.
 */
function compactHistoryEntry_(entry) {
  const results = (entry.results || []).slice(0, HISTORY_RESULTS_PER_RUN).map(function (result) {
    return result.success
      ? { success: true, reportName: result.reportName, reportUrl: result.reportUrl }
      : { success: false, error: String(result.error || '').slice(0, 200) };
  });
  return {
    templateId: entry.templateId,
    templateName: entry.templateName,
    dataRange: entry.dataRange,
    reportCount: entry.reportCount,
    failureCount: entry.failureCount || 0,
    notProcessed: entry.notProcessed || 0,
    sectionsOmitted: (entry.sectionsOmitted || []).map(function (section) { return section.name; }),
    timestamp: entry.timestamp,
    moreResults: Math.max(0, (entry.results || []).length - results.length),
    results: results
  };
}

/**
 * Saves report generation history: the newest runs that fit in one document property.
 */
function saveReportHistory(historyEntry) {
  try {
    withDocumentLock_(function () {
      const properties = PropertiesService.getDocumentProperties();
      let history = [];

      try {
        const existingHistory = properties.getProperty(HISTORY_KEY);
        if (existingHistory) {
          history = JSON.parse(existingHistory);
        }
      } catch (e) {
        console.warn('Could not parse existing history, creating new one');
      }

      // Add new entry to beginning of history, then drop the oldest until it fits.
      history.unshift(compactHistoryEntry_(historyEntry));
      if (history.length > 100) {
        history = history.slice(0, 100);
      }
      while (history.length > 1 && JSON.stringify(history).length > HISTORY_MAX_CHARS) {
        history.pop();
      }

      properties.setProperty(HISTORY_KEY, JSON.stringify(history));
    });
  } catch (error) {
    console.error('Error saving report history:', error);
  }
}

/**
 * Gets report generation history (times as text in the spreadsheet's time zone)
 */
function getReportHistory(limit) {
  try {
    const properties = PropertiesService.getDocumentProperties();
    const historyStr = properties.getProperty(HISTORY_KEY);
    
    if (!historyStr) {
      return [];
    }
    
    const timeZone = spreadsheetTimeZone_();
    const count = Math.max(1, parseInt(limit, 10) || 50);
    return JSON.parse(historyStr).slice(0, count).map(function (entry) {
      const when = new Date(entry.timestamp);
      return Object.assign({}, entry, {
        when: isNaN(when.getTime()) ? '' : Utilities.formatDate(when, timeZone, 'yyyy-MM-dd HH:mm')
      });
    });
  } catch (error) {
    console.error('Error getting report history:', error);
    return [];
  }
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
 * Emails each generated report to the address in its own data row. Reports
 * without a usable address are reported back rather than silently dropped,
 * and sending stops when the daily mail quota is used up.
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

  let remainingQuota = MailApp.getRemainingDailyQuota();

  reportJobs.forEach(job => {
    const recipient = String((job.dataUsed && job.dataUsed[recipientColumn]) || '').trim();

    if (!recipient || !/^[^@\s,;<>]+@[^@\s,;<>]+\.[^@\s,;<>]+$/.test(recipient)) {
      summary.skipped++;
      summary.errors.push(`${job.reportName}: no valid address in "${recipientColumn}"`);
      return;
    }

    if (remainingQuota <= 0) {
      summary.skipped++;
      summary.errors.push(`${job.reportName}: the daily email quota is used up`);
      return;
    }

    try {
      sendReportEmail_(job.reportId, {
        recipient: recipient,
        subject: renderPlaceholders_(emailConfig.subject, job.dataUsed) || `Report: ${job.reportName}`,
        body: renderPlaceholders_(emailConfig.body, job.dataUsed) || 'Please find the attached report.'
      });
      remainingQuota--;
      summary.sent++;
    } catch (error) {
      summary.failed++;
      summary.errors.push(`${job.reportName}: ${error.message || 'send failed'}`);
    }
  });

  return summary;
}

/**
 * Sends one generated report as a PDF attachment. Only reports created by Reportify in the
 * current run reach this function; it is not callable from the sidebar.
 */
function sendReportEmail_(reportId, message) {
  // getBlob() fails on native Docs/Slides, so the report is exported to PDF before it is attached.
  const file = DriveApp.getFileById(reportId);
  const blob = file.getAs(MimeType.PDF).setName(`${file.getName()}.pdf`);
  MailApp.sendEmail(
    message.recipient,
    String(message.subject).replace(/[\r\n]+/g, ' '),
    message.body,
    { attachments: [blob] }
  );
}

/**
 * Gets user settings for Reportify (stored with this spreadsheet; reading never writes)
 */
function getUserSettings() {
  const defaults = {
    defaultBatchSize: 25,
    reportFolder: DEFAULT_REPORT_FOLDER
  };
  try {
    const raw = PropertiesService.getDocumentProperties().getProperty('reportify_user_settings');
    const stored = raw ? JSON.parse(raw) : {};
    const settings = Object.assign({}, defaults);
    const batch = parseInt(stored.defaultBatchSize, 10);
    if (batch >= 1 && batch <= MAX_REPORTS_PER_BATCH) settings.defaultBatchSize = batch;
    const folder = String(stored.reportFolder || '').trim();
    if (folder && folder.length <= 100) settings.reportFolder = folder;
    return settings;
  } catch (error) {
    console.error('Error getting user settings:', error);
    return defaults;
  }
}

/**
 * Updates user settings
 */
function updateUserSettings(newSettings) {
  try {
    const input = newSettings || {};
    const settings = getUserSettings();
    if (input.defaultBatchSize !== undefined) {
      const batch = Number(input.defaultBatchSize);
      if (!Number.isInteger(batch) || batch < 1 || batch > MAX_REPORTS_PER_BATCH) {
        throw new Error('Default batch size must be a whole number from 1 to ' + MAX_REPORTS_PER_BATCH + '.');
      }
      settings.defaultBatchSize = batch;
    }
    if (input.reportFolder !== undefined) {
      const folder = String(input.reportFolder).trim();
      if (!folder) throw new Error('Enter a name for the Drive folder that holds the reports.');
      if (folder.length > 100) throw new Error('The folder name can be at most 100 characters.');
      settings.reportFolder = folder;
    }

    PropertiesService.getDocumentProperties().setProperty('reportify_user_settings', JSON.stringify(settings));
    
    return { success: true, settings: settings };
  } catch (error) {
    console.error('Error updating user settings:', error);
    return { success: false, error: error.message };
  }
}

/**
 * Gets analytics data for the add-on
 */
function getAnalyticsData() {
  const empty = {
    totalTemplates: 0,
    totalReportsGenerated: 0,
    templateUsage: {},
    recentActivity: [],
    mostUsedTemplate: null,
    averageReportsPerSession: 0
  };
  try {
    const templates = getAllTemplates();
    const history = getReportHistory(100);
    
    const analytics = {
      totalTemplates: templates.length,
      totalReportsGenerated: history.reduce((sum, entry) => sum + (entry.reportCount || 0), 0),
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
    
    // Calculate average reports per run
    if (history.length > 0) {
      analytics.averageReportsPerSession = Math.round(
        analytics.totalReportsGenerated / history.length
      );
    }
    
    return analytics;
  } catch (error) {
    console.error('Error getting analytics data:', error);
    return empty;
  }
}

/**
 * The timezone of the spreadsheet the user is looking at. Dates are always shown in it; the
 * script's own zone (fixed by the manifest) is only the fallback where there is no spreadsheet.
 */
function spreadsheetTimeZone_() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (ss) return ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone();
  } catch (error) {
    // no active spreadsheet; fall back below
  }
  return Session.getScriptTimeZone();
}

/* =======================================================================
 * Scheduled report generation
 * ---------------------------------------------------------------------
 * A single Apps Script time-driven trigger calls runScheduledReportify().
 * Everything the sidebar shows about the schedule is read back from
 * ScriptApp.getProjectTriggers(), not from a stored "enabled" flag.
 * ======================================================================= */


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
 * The timezone choices the schedule UI offers: this spreadsheet's zone (the
 * default), the one already saved, and a spread of IANA zones.
 */
function getScheduleTimezoneOptions() {
  const sheetTz = spreadsheetTimeZone_();
  const zones = [];
  const add = function (zone) {
    if (zone && zones.indexOf(zone) === -1) zones.push(zone);
  };
  add(sheetTz);
  const stored = getScheduleConfig_();
  if (stored) add(stored.timezone);
  TIMEZONE_CHOICES.forEach(add);
  return {
    success: true,
    defaultTimezone: sheetTz,
    spreadsheetTimezone: sheetTz,
    zones: zones
  };
}

/**
 * The user property that holds this user's schedule for this spreadsheet. An add-on trigger belongs
 * to one user in one document, so the schedule is stored the same way (another editor's schedule
 * is theirs, and never replaces this one).
 */
function scheduleConfigKey_() {
  return SCHEDULE_CONFIG_KEY_PREFIX + SpreadsheetApp.getActiveSpreadsheet().getId();
}

/**
 * Reads the stored schedule configuration, or null when there is none.
 */
function getScheduleConfig_() {
  try {
    const raw = PropertiesService.getUserProperties().getProperty(scheduleConfigKey_());
    if (!raw) return null;
    return JSON.parse(raw);
  } catch (e) {
    console.error('Could not read the Reportify schedule configuration:', e);
    return null;
  }
}

function saveScheduleConfig_(config) {
  PropertiesService.getUserProperties()
    .setProperty(scheduleConfigKey_(), JSON.stringify(config));
}

function clearScheduleConfig_() {
  PropertiesService.getUserProperties().deleteProperty(scheduleConfigKey_());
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

  const timezone = String(raw.timezone || '').trim() || spreadsheetTimeZone_();
  // Utilities.formatDate rejects an unknown zone, so an invalid choice is
  // caught here rather than at the first trigger run.
  try {
    if (!/^[A-Za-z][A-Za-z0-9_+-]*(\/[A-Za-z0-9_+-]+)*$/.test(timezone)) throw new Error('not an IANA zone name');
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
    saveToFolder: raw.saveToFolder !== false,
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
    const timezone = config.timezone || spreadsheetTimeZone_();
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
 * This spreadsheet's report triggers, read live from Apps Script.
 * In an add-on, getProjectTriggers() lists the user's triggers from every spreadsheet, so a trigger
 * counts here only if it is the one saved for this spreadsheet, or Apps Script lists it among this
 * spreadsheet's own triggers. The user's schedules in other spreadsheets are never touched.
 */
function scheduleTriggers_() {
  const found = {};
  try {
    const config = getScheduleConfig_();
    const savedId = config && config.triggerId ? String(config.triggerId) : '';
    if (savedId) {
      ScriptApp.getProjectTriggers().forEach(function (trigger) {
        if (trigger.getUniqueId() === savedId && trigger.getHandlerFunction() === SCHEDULE_HANDLER) {
          found[savedId] = trigger;
        }
      });
    }
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    if (spreadsheet) {
      ScriptApp.getUserTriggers(spreadsheet).forEach(function (trigger) {
        if (trigger.getHandlerFunction() === SCHEDULE_HANDLER) found[trigger.getUniqueId()] = trigger;
      });
    }
  } catch (e) {
    console.error('Could not read the report triggers:', e);
  }
  return Object.keys(found).map(function (id) { return found[id]; });
}

/**
 * Deletes this spreadsheet's report triggers, so repeated saves never leave
 * duplicates behind. Other spreadsheets' schedules are left alone.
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
      timezone: (config && config.timezone) || spreadsheetTimeZone_(),
      spreadsheetTimezone: spreadsheetTimeZone_(),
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

/** A run-log value stored as text, never as a date or a formula. */
function asLogText_(value) {
  return "'" + String(value);
}

/**
 * Appends one row describing exactly what a run did. Called for every run,
 * including the ones that produced nothing.
 */
function logScheduleRun_(entry) {
  try {
    const timezone = entry.timezone || spreadsheetTimeZone_();
    const sheet = ensureRunLogSheet_();
    // Every cell is written as text: Sheets would turn the time into a date and a text that starts
    // with = + - or @ into a formula (template and error texts come from the user's own data).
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
    ].map(asLogText_));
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
    const values = sheet.getRange(start, 1, lastRow - start + 1, RUN_LOG_HEADERS.length).getDisplayValues();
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
  const timezone = (config && config.timezone) || spreadsheetTimeZone_();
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

  // The document lock keeps two runs from writing the same reports; where Apps Script offers no
  // document lock (it returns null outside a document), the run goes ahead without one.
  const lock = LockService.getDocumentLock();
  let locked = !lock;
  if (lock) {
    try {
      locked = lock.tryLock(SCHEDULE_LOCK_WAIT_MS);
    } catch (lockError) {
      locked = false;
    }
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
      saveToFolder: config.saveToFolder !== false,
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
    if (result.notProcessed) {
      detail += ' ' + result.notProcessed + ' more row(s) were not turned into reports because ' + result.notProcessedReason + '.';
    }
    if (result.unmatchedPlaceholders && result.unmatchedPlaceholders.length) {
      detail += ' No column matches: ' + result.unmatchedPlaceholders.join(', ') + '.';
    }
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
      if (lock) lock.releaseLock();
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

/** Removes a paragraph that is empty (and not the last one in the body). */
function dropIfEmpty_(body, child) {
  try {
    if (childText_(child).trim() === '' && body.getNumChildren() > 1) body.removeChild(child);
  } catch (e) {
    console.error('Could not remove an empty marker paragraph:', e);
  }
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
        // A paragraph that held only a marker would leave an empty line behind: remove it.
        dropIfEmpty_(body, children[startIndex]);
        if (endIndex !== startIndex) dropIfEmpty_(body, children[endIndex]);
      }
      notes.push(section.name + ' ' + section.reason);
    } catch (e) {
      notes.push(section.name + ': could not be processed (' + (e.message || e) + ')');
    }
  });
  return notes;
}

function slideText_(slide) {
  try {
    return slideTextParts_(slide).join('\n');
  } catch (e) {
    console.error('Could not read a slide:', e);
    return '';
  }
}

/** Replaces a marker on one slide literally, keeping the text formatting of the rest. */
function replaceSlideText_(slide, marker, replacement) {
  try {
    slide.replaceAllText(marker, replacement, true);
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
    '• Email distribution (PDF attachments)\n' +
    '• Scheduled runs on Apps Script time-driven triggers,\n' +
    '  logged to the "' + RUN_LOG_SHEET_NAME + '" sheet\n' +
    '• Conditional sections that drop out when their data is empty\n' +
    '• Usage analytics and generation history\n\n' +
    'Google Drive: Reportify works only with the template files you pick in the Template Manager ' +
    'and the reports and the folder it creates. It cannot list or search the rest of your Drive.',
    ui.ButtonSet.OK
  );
}

/**
 * Opens the report history dialog
 */
function openReportHistory() {
  try {
    const html = HtmlService.createHtmlOutputFromFile('History')
      .setWidth(800)
      .setHeight(600);
    SpreadsheetApp.getUi().showModalDialog(html, 'Report Generation History');
  } catch (error) {
    console.error('Error opening history:', error);
    SpreadsheetApp.getUi().alert('Error opening history: ' + error.message);
  }
}

/**
 * Opens the settings dialog
 */
function openSettings() {
  try {
    const html = HtmlService.createHtmlOutputFromFile('Settings')
      .setWidth(600)
      .setHeight(500);
    SpreadsheetApp.getUi().showModalDialog(html, 'Settings');
  } catch (error) {
    console.error('Error opening settings:', error);
    SpreadsheetApp.getUi().alert('Error opening settings: ' + error.message);
  }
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
