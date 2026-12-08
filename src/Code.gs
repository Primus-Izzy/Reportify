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

/**
 * Creates the menu when the spreadsheet is opened
 */
function onOpen() {
  try {
    const ui = SpreadsheetApp.getUi();
    ui.createMenu('Reportify')
      .addItem('Open Report Builder', 'openReportBuilder')
      .addItem('Template Manager', 'openTemplateManager')
      .addSeparator()
      .addItem('Generate Reports', 'generateReportsFromMenu')
      .addItem('Schedule Reports', 'openScheduler')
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
 * Gets data from the active sheet for report generation
 */
function getSheetData(rangeNotation = null) {
  try {
    const sheet = SpreadsheetApp.getActiveSheet();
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
    
    const sheetData = getSheetData(dataRange);
    if (!sheetData.success) {
      throw new Error(sheetData.error);
    }
    
    const headers = sheetData.headers;
    const data = sheetData.data;
    
    // Limit batch size
    const batchSize = Math.min(data.length, options.batchSize || MAX_REPORTS_PER_BATCH);
    const reportJobs = [];
    
    for (let i = 0; i < batchSize; i++) {
      const rowData = data[i];
      
      // Create mapping object
      const dataMap = {};
      headers.forEach((header, index) => {
        dataMap[header] = rowData[index] || '';
      });
      
      // Generate individual report
      const reportResult = generateSingleReport(template, dataMap, i + 1);
      if (reportResult.success) {
        reportJobs.push(reportResult);
      }
    }
    
    // Update template usage
    updateTemplateUsage(templateId);
    
    // Save generation history
    saveReportHistory({
      templateId: templateId,
      templateName: template.name,
      dataRange: dataRange,
      reportCount: reportJobs.length,
      timestamp: new Date().toISOString(),
      results: reportJobs
    });
    
    return {
      success: true,
      reportsGenerated: reportJobs.length,
      reports: reportJobs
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
function generateSingleReport(template, dataMap, index) {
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
      dataUsed: dataMap
    };
    
  } catch (error) {
    console.error('Error generating single report:', error);
    return {
      success: false,
      error: error.message,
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
 * Sends generated reports via email
 */
function emailReports(reportIds, emailConfig) {
  try {
    const results = [];
    
    for (const reportId of reportIds) {
      try {
        // Get the report file
        const file = DriveApp.getFileById(reportId);
        const blob = file.getBlob();
        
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

/**
 * Creates a scheduled trigger for report generation
 */
function createReportSchedule(scheduleConfig) {
  try {
    // Delete existing triggers for this schedule
    if (scheduleConfig.triggerId) {
      deleteScheduledTrigger(scheduleConfig.triggerId);
    }
    
    // Create new trigger
    let trigger;
    
    switch (scheduleConfig.frequency) {
      case 'daily':
        trigger = ScriptApp.newTrigger('executeScheduledReports')
          .timeBased()
          .everyDays(1)
          .atHour(scheduleConfig.hour || 9)
          .create();
        break;
        
      case 'weekly':
        trigger = ScriptApp.newTrigger('executeScheduledReports')
          .timeBased()
          .everyWeeks(1)
          .onWeekDay(ScriptApp.WeekDay[scheduleConfig.weekDay || 'MONDAY'])
          .atHour(scheduleConfig.hour || 9)
          .create();
        break;
        
      case 'monthly':
        trigger = ScriptApp.newTrigger('executeScheduledReports')
          .timeBased()
          .onMonthDay(scheduleConfig.monthDay || 1)
          .atHour(scheduleConfig.hour || 9)
          .create();
        break;
        
      default:
        throw new Error('Unsupported frequency: ' + scheduleConfig.frequency);
    }
    
    // Save schedule configuration
    const scheduleId = `schedule_${new Date().getTime()}`;
    scheduleConfig.id = scheduleId;
    scheduleConfig.triggerId = trigger.getUniqueId();
    scheduleConfig.created = new Date().toISOString();
    
    saveScheduleConfig(scheduleId, scheduleConfig);
    
    return {
      success: true,
      scheduleId: scheduleId,
      triggerId: trigger.getUniqueId()
    };
    
  } catch (error) {
    console.error('Error creating report schedule:', error);
    return {
      success: false,
      error: error.message
    };
  }
}

/**
 * Saves schedule configuration
 */
function saveScheduleConfig(scheduleId, config) {
  try {
    const properties = PropertiesService.getDocumentProperties();
    properties.setProperty(`reportify_schedule_${scheduleId}`, JSON.stringify(config));
  } catch (error) {
    console.error('Error saving schedule config:', error);
    throw new Error('Failed to save schedule configuration');
  }
}

/**
 * Executes scheduled reports (trigger function)
 */
function executeScheduledReports() {
  try {
    // Implementation for scheduled report execution
    console.log('Executing scheduled reports...');
    
    // This would typically:
    // 1. Get active schedules
    // 2. Generate reports based on schedule configuration
    // 3. Email reports if configured
    // 4. Update execution history
    
  } catch (error) {
    console.error('Error executing scheduled reports:', error);
  }
}

/**
 * Deletes a scheduled trigger
 */
function deleteScheduledTrigger(triggerId) {
  try {
    const triggers = ScriptApp.getProjectTriggers();
    triggers.forEach(trigger => {
      if (trigger.getUniqueId() === triggerId) {
        ScriptApp.deleteTrigger(trigger);
      }
    });
  } catch (error) {
    console.error('Error deleting trigger:', error);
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
    '• Scheduled report generation\n' +
    '• Advanced analytics and tracking',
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
 * Opens the scheduler dialog
 */
function openScheduler() {
  try {
    const html = HtmlService.createHtmlOutputFromFile('Scheduler')
      .setTitle('Report Scheduler')
      .setWidth(600)
      .setHeight(500);
    SpreadsheetApp.getUi().showModalDialog(html, 'Schedule Reports');
  } catch (error) {
    console.error('Error opening scheduler:', error);
    SpreadsheetApp.getUi().alert('Error opening scheduler. Please try again.');
  }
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