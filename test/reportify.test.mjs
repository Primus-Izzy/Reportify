// Unit tests for Reportify through the mock runtime, with fake Docs/Slides (see reportify-fakes.mjs).
// Each test names the behaviour it protects; the ones marked "bug" guard a defect found in review.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { fileURLToPath } from 'node:url';
import { createReportifyRuntime, makeDoc, makeDeck, docText, deckText } from './reportify-fakes.mjs';

const SRC = fileURLToPath(new URL('../src/', import.meta.url));
// Values from the add-on's VM come from another realm: compare them as plain JSON.
const eq = (actual, expected) => assert.deepEqual(JSON.parse(JSON.stringify(actual)), expected);

const DATA = [
  ['Name', 'Amount', 'Email', 'Due'],
  ['Ada Lovelace', '$1,200', 'ada@example.com', new Date('2026-03-05T00:00:00Z')],
  ['Grace Hopper', 'C:\\temp', 'grace@example.com', new Date('2026-04-10T00:00:00Z')],
  ['', '', '', ''],
  ['Alan Turing', 12.5, 'not-an-address', new Date('2026-05-01T00:00:00Z')],
];

function setup(extra = {}) {
  const sheets = { Data: DATA, ...(extra.sheets || {}) };
  const rt = createReportifyRuntime(SRC, { timeZone: 'Pacific/Auckland', ...extra, spreadsheet: { name: 'Q1 report', sheets } });
  assert.equal(rt.loadError, null);
  return rt;
}

function docTemplate(rt, paragraphs = ['Dear {{Name}},', 'You owe {{ amount }} by {{Due}}.'], header = 'For {{Name}}', footer) {
  const fileId = makeDoc(rt, 'Invoice template', paragraphs, header, footer);
  const res = rt.call('createReportTemplate', { name: 'Invoice', type: 'doc', sourceId: fileId, placeholders: [] });
  assert.equal(res.success, true, res.error);
  return { fileId, id: res.templateId };
}

test('onOpen only builds the menu, also before the add-on is authorised', () => {
  const rt = setup();
  rt.open('NONE');
  const captions = rt.menuItems().map(i => i.caption);
  assert.ok(captions.includes('Open Report Builder'));
  assert.ok(captions.includes('Settings'));
  assert.equal(rt.state.properties.document.size, 0, 'nothing may be stored just by opening the file');
});

test('getSheetData reaches the sidebar as plain text: displayed values, header row and blank rows excluded', () => {
  const rt = setup();
  const data = rt.callFromClient('getSheetData', '', 'Data');
  assert.ok(data, 'google.script.run delivers null if the result contains a Date');
  assert.equal(data.success, true);
  eq(data.headers, ['Name', 'Amount', 'Email', 'Due']);
  assert.equal(data.rowCount, 3);
  assert.equal(data.rangeInfo.blankRows, 1);
  // bug (original): getValues() put Date objects in the reply, so the sidebar received null and crashed on load.
  assert.equal(JSON.stringify(data).includes('Invalid'), false);
});

test('getSheetData explains a bad range and an empty header row instead of throwing', () => {
  const rt = setup({ sheets: { Empty: [['', ''], ['x', 'y']] } });
  assert.match(rt.call('getSheetData', 'not a range', 'Data').error, /not a valid range/);
  assert.match(rt.call('getSheetData', '', 'Empty').error, /first row of the data is empty/);
  assert.match(rt.call('getSheetData', '', 'Missing').error, /was not found/);
});

test('templates accept a pasted Drive link, are validated, listed and deleted', () => {
  const rt = setup();
  const fileId = makeDoc(rt, 'T', ['{{Name}}']);
  const viaLink = rt.call('createReportTemplate', { name: ' Letter ', type: 'doc', sourceId: `https://docs.google.com/document/d/${fileId}/edit` });
  assert.equal(viaLink.success, true, viaLink.error);
  assert.equal(viaLink.template.sourceId, fileId);
  assert.equal(viaLink.template.name, 'Letter');
  assert.equal(rt.call('createReportTemplate', { name: '', type: 'doc', sourceId: fileId }).success, false);
  assert.equal(rt.call('createReportTemplate', { name: 'x', type: 'sheet', sourceId: fileId }).success, false);
  assert.equal(rt.callFromClient('getAllTemplates').length, 1);
  assert.equal(rt.call('deleteReportTemplate', viaLink.templateId).success, true);
  eq(rt.call('getAllTemplates'), []);
});

test('extractPlaceholders reads body, header and footer, de-duplicates, and ignores section markers', () => {
  const rt = setup();
  const fileId = makeDoc(rt, 'T', ['{{Name}} {{Name}}', '{{#section:Notes}}', '{{ Amount }}', '{{/section:Notes}}'], 'H {{Due}}', 'F {{Email}}');
  const res = rt.call('extractPlaceholders', fileId, 'doc');
  eq(res.placeholders.sort(), ['Amount', 'Due', 'Email', 'Name']);
  assert.equal(rt.call('extractPlaceholders', 'nope', 'doc').success, false);
});

test('generateReports fills a Doc copy (body, header, any case or spacing) from the values as shown in the sheet', () => {
  const rt = setup();
  const { id, fileId } = docTemplate(rt, ['Dear {{name}},', 'You owe {{ AMOUNT }} by {{Due}}.', 'Unknown: {{Nope}}']);
  const res = rt.callFromClient('generateReports', id, '', { sheetName: 'Data', saveToFolder: false });
  assert.equal(res.success, true, res.error);
  assert.equal(res.reportsGenerated, 3);
  const first = docText(rt, res.reports[0].reportId);
  assert.match(first.body, /^Dear Ada Lovelace,\nYou owe \$1,200 by /);
  assert.match(first.body, /Unknown: \{\{Nope\}\}/, 'a placeholder without a column is left visible');
  assert.equal(first.header, 'For Ada Lovelace');
  assert.equal(first.saved, true);
  eq(res.unmatchedPlaceholders, ['Nope']);
  assert.equal(docText(rt, fileId).body.includes('Ada'), false, 'the template itself is never changed');
});

test('bug: "$" and "\\" in the data land in the report as typed (replaceText treats them as references)', () => {
  const rt = setup();
  const { id } = docTemplate(rt, ['{{Amount}}']);
  const res = rt.call('generateReports', id, '', { sheetName: 'Data' });
  assert.equal(res.reportsFailed, 0, JSON.stringify(res.failures));
  assert.equal(docText(rt, res.reports[0].reportId).body, '$1,200');
  assert.equal(docText(rt, res.reports[1].reportId).body, 'C:\\temp');
});

test('a run is limited by the batch size and says how many rows were left', () => {
  const rt = setup();
  const { id } = docTemplate(rt);
  const res = rt.call('generateReports', id, '', { sheetName: 'Data', batchSize: 2 });
  assert.equal(res.reportsGenerated, 2);
  assert.equal(res.notProcessed, 1);
  assert.match(res.notProcessedReason, /at most 2/);
  assert.equal(rt.call('getReportHistory', 5)[0].notProcessed, 1);
});

test('the saved default batch size applies when the run does not choose one', () => {
  const rt = setup();
  const { id } = docTemplate(rt);
  assert.equal(rt.call('updateUserSettings', { defaultBatchSize: 1 }).success, true);
  const res = rt.call('generateReports', id, '', { sheetName: 'Data' });
  assert.equal(res.reportsGenerated, 1);
  assert.equal(res.notProcessed, 2);
});

test('reports go to one Reportify folder that is reused on later runs (safe to run twice)', () => {
  const rt = setup();
  const { id } = docTemplate(rt);
  const a = rt.call('generateReports', id, '', { sheetName: 'Data', saveToFolder: true, batchSize: 1 });
  const b = rt.call('generateReports', id, '', { sheetName: 'Data', saveToFolder: true, batchSize: 1 });
  assert.equal(a.folderName, 'Reportify Reports');
  assert.equal(a.folderUrl, b.folderUrl);
  assert.equal(rt.state.created.filter(c => c.type === 'driveFolder').length, 1);
  rt.call('updateUserSettings', { reportFolder: 'Quarterly PDFs' });
  assert.equal(rt.call('generateReports', id, '', { sheetName: 'Data', saveToFolder: true, batchSize: 1 }).folderName, 'Quarterly PDFs');
  assert.equal(rt.call('generateReports', id, '', { sheetName: 'Data', saveToFolder: false, batchSize: 1 }).folderUrl, '');
});

test('slides: placeholders are replaced literally on every slide', () => {
  const rt = setup();
  const deck = makeDeck(rt, 'Deck', [['Welcome {{Name}}', 'Total {{ Amount }}'], ['Contact {{Email}}']]);
  const tpl = rt.call('createReportTemplate', { name: 'Deck', type: 'slides', sourceId: deck });
  const res = rt.call('generateReports', tpl.templateId, '', { sheetName: 'Data', batchSize: 2 });
  assert.equal(res.reportsGenerated, 2, JSON.stringify(res.failures));
  eq(deckText(rt, res.reports[1].reportId), ['Welcome Grace Hopper | Total C:\\temp', 'Contact grace@example.com']);
  assert.match(res.reports[0].reportName, /Presentation 1/);
});

test('a missing template file fails that row with a readable error and the run continues', () => {
  const rt = setup();
  const { id } = docTemplate(rt);
  const bad = rt.call('getReportTemplate', id);
  rt.call('saveReportTemplate', id, { ...bad, sourceId: 'does-not-exist-1234' });
  const res = rt.call('generateReports', id, '', { sheetName: 'Data', batchSize: 2 });
  assert.equal(res.success, true);
  assert.equal(res.reportsFailed, 2);
  assert.match(res.failures[0].error, /^Row 1:/);
  assert.equal(rt.call('generateReports', 'template_missing', '', {}).success, false);
});

test('emailing: MailApp sends a PDF per valid row; invalid addresses are reported, not sent', () => {
  const rt = setup();
  const { id } = docTemplate(rt);
  const res = rt.call('generateReports', id, '', {
    sheetName: 'Data', emailReports: true,
    emailConfig: { subject: 'Invoice for {{Name}}\r\nBcc: x@evil.example', body: 'Hi {{Name}}' },
  });
  assert.equal(res.emailSummary.sent, 2);
  assert.equal(res.emailSummary.skipped, 1);
  assert.equal(res.emailSummary.recipientColumn, 'Email');
  assert.match(res.emailSummary.errors[0], /not-an-address|no valid address/);
  eq(rt.state.emails.map(m => m.service), ['MailApp', 'MailApp']);
  assert.equal(rt.state.emails[0].to, 'ada@example.com');
  assert.equal(rt.state.emails[0].subject, 'Invoice for Ada Lovelace Bcc: x@evil.example', 'a line break in a subject cannot add headers');
  assert.equal(rt.state.emails[0].attachments, 1);
  assert.equal(rt.state.emails.length, 2, 'nothing is emailed unless the run asks for it');
});

test('no email goes out when the run did not ask for it', () => {
  const rt = setup();
  const { id } = docTemplate(rt);
  rt.call('generateReports', id, '', { sheetName: 'Data', emailReports: false, emailConfig: { subject: 's', body: 'b' } });
  assert.equal(rt.state.emails.length, 0);
});

test('conditional sections: an empty section is dropped, a filled one is kept, and the preview says so', () => {
  const rt = setup({ sheets: { Notes: [['Note'], ['first']], Overdue: [['Item']] } });
  const { id } = docTemplate(rt, ['Intro {{Name}}', '{{#section:Notes}}', 'Notes block', '{{/section:Notes}}', '{{#section:Late}}', 'Late block', '{{/section:Late}}', 'Bye']);
  const set = rt.call('updateTemplateSections', id, [
    { name: 'Notes', sheetName: 'Notes', rangeNotation: 'A1:A5', hasHeader: true },
    { name: 'Late', sheetName: 'Overdue', rangeNotation: 'A1:A5', hasHeader: true },
  ]);
  assert.equal(set.success, true);
  const preview = rt.callFromClient('previewTemplateSections', id);
  eq(preview.sections.map(s => [s.name, s.omit]), [['Notes', false], ['Late', true]]);
  const res = rt.call('generateReports', id, '', { sheetName: 'Data', batchSize: 1 });
  eq(res.sectionsOmitted.map(s => s.name), ['Late']);
  assert.equal(docText(rt, res.reports[0].reportId).body, 'Intro Ada Lovelace\nNotes block\nBye');
});

test('conditional sections can show placeholder text instead, and slides carrying an empty section are removed', () => {
  const rt = setup({ sheets: { Overdue: [['Item']] } });
  const { id } = docTemplate(rt, ['{{#section:Late}}', 'Late block', '{{/section:Late}}']);
  rt.call('updateTemplateSections', id, [{ name: 'Late', sheetName: 'Overdue', rangeNotation: 'A1:A5', emptyBehaviour: 'placeholder', placeholderText: 'Nothing overdue.' }]);
  const res = rt.call('generateReports', id, '', { sheetName: 'Data', batchSize: 1 });
  assert.equal(docText(rt, res.reports[0].reportId).body, 'Nothing overdue.');

  const deck = makeDeck(rt, 'Deck', [['{{#section:Late}} Late {{/section:Late}}'], ['Summary {{Name}}']]);
  const tpl = rt.call('createReportTemplate', { name: 'Deck', type: 'slides', sourceId: deck });
  rt.call('updateTemplateSections', tpl.templateId, [{ name: 'Late', sheetName: 'Overdue', rangeNotation: 'A1:A5' }]);
  const out = rt.call('generateReports', tpl.templateId, '', { sheetName: 'Data', batchSize: 1 });
  eq(deckText(rt, out.reports[0].reportId), ['Summary Ada Lovelace']);
});

test('history: newest first, with times as text in the spreadsheet time zone, and it never outgrows a property', () => {
  const rt = setup();
  const { id } = docTemplate(rt);
  for (let i = 0; i < 40; i++) rt.call('generateReports', id, '', { sheetName: 'Data', batchSize: 3 });
  const history = rt.callFromClient('getReportHistory', 100);
  assert.ok(history, 'history must be sendable to the sidebar');
  assert.match(history[0].when, /^\d{4}-\d{2}-\d{2} \d{2}:\d{2}$/);
  assert.ok(history.length >= 10, 'at least the recent runs are kept');
  assert.ok(rt.state.properties.document.get('reportify_history').length <= 9000, 'a document property holds at most 9 KB');
  assert.equal(history[0].dataRange, 'Data!A1:D5');
  assert.equal(JSON.stringify(history).includes('ada@example.com'), false, 'row data is not kept in the history');
});

test('settings: reading writes nothing, saving validates, and values survive', () => {
  const rt = setup();
  eq(rt.callFromClient('getUserSettings'), { defaultBatchSize: 25, reportFolder: 'Reportify Reports' });
  assert.equal(rt.state.properties.document.size, 0);
  assert.match(rt.call('updateUserSettings', { defaultBatchSize: 0 }).error, /whole number from 1 to 50/);
  assert.match(rt.call('updateUserSettings', { defaultBatchSize: 51 }).error, /1 to 50/);
  assert.match(rt.call('updateUserSettings', { reportFolder: '  ' }).error, /name for the Drive folder/);
  assert.equal(rt.call('updateUserSettings', { defaultBatchSize: 10, reportFolder: ' Monthly ' }).success, true);
  eq(rt.call('getUserSettings'), { defaultBatchSize: 10, reportFolder: 'Monthly' });
});

test('schedule: one trigger per user and document, replaced on save, in the spreadsheet time zone by default', () => {
  const rt = setup();
  const { id } = docTemplate(rt);
  const base = { frequency: 'weekly', weekDay: 'friday', hour: 7, templateId: id, sheetName: 'Data' };
  const first = rt.callFromClient('createReportSchedule', base);
  assert.equal(first.success, true, first.error);
  const second = rt.call('createReportSchedule', { ...base, frequency: 'daily', hour: 9 });
  assert.equal(second.success, true, second.error);
  assert.equal(second.replacedTriggers, 1);
  assert.equal(rt.state.triggers.length, 1, 'never more than one clock trigger');
  assert.equal(rt.state.triggers[0]._spec.tz, 'Pacific/Auckland');
  assert.equal(rt.state.triggers[0].getHandlerFunction(), 'runScheduledReportify');
  const status = rt.callFromClient('getScheduleStatus');
  assert.equal(status.state, 'active');
  assert.equal(rt.call('disableReportSchedule').success, true);
  assert.equal(rt.state.triggers.length, 0);
  assert.equal(rt.call('getScheduleStatus').state, 'none');
});

test('schedule: the same user\'s schedule in another spreadsheet is never replaced, counted or removed', () => {
  const rt = setup();
  const { id } = docTemplate(rt);
  // An add-on's clock trigger belongs to the spreadsheet it was made in, but getProjectTriggers()
  // lists the user's triggers from every spreadsheet. Model one made elsewhere.
  const other = rt.eval("ScriptApp.newTrigger('runScheduledReportify').timeBased().everyDays(1).atHour(3).create()");
  other._spec.sourceId = 'another-spreadsheet-id';
  const base = { frequency: 'daily', hour: 7, templateId: id, sheetName: 'Data' };
  const first = rt.call('createReportSchedule', base);
  assert.equal(first.success, true, first.error);
  assert.equal(first.replacedTriggers, 0, 'the other spreadsheet\'s trigger is not replaced');
  const second = rt.call('createReportSchedule', { ...base, hour: 9 });
  assert.equal(second.replacedTriggers, 1);
  assert.equal(rt.state.triggers.length, 2);
  const status = rt.call('getScheduleStatus');
  assert.equal(status.triggerCount, 1, 'only this spreadsheet\'s trigger is counted');
  assert.equal(status.state, 'active');
  assert.equal(rt.call('disableReportSchedule').removedTriggers, 1);
  assert.deepEqual(rt.state.triggers.map(t => t.getUniqueId()), [other.getUniqueId()], 'the other spreadsheet\'s schedule survives');
});

test('schedule: invalid input gets a friendly message and creates nothing', () => {
  const rt = setup();
  const { id } = docTemplate(rt);
  assert.match(rt.call('createReportSchedule', { frequency: 'daily', hour: 30, templateId: id }).error, /hour/);
  assert.match(rt.call('createReportSchedule', { frequency: 'monthly', monthDay: 31, hour: 1, templateId: id }).error, /1 and 28/);
  assert.match(rt.call('createReportSchedule', { frequency: 'daily', hour: 1, templateId: id, timezone: 'Not a zone!' }).error, /not a timezone/);
  assert.match(rt.call('createReportSchedule', { frequency: 'daily', hour: 1, templateId: 'gone' }).error, /no longer exists/);
  assert.equal(rt.state.triggers.length, 0);
});

test('a scheduled run generates the reports and logs one row, with every cell stored as text', () => {
  const rt = setup();
  const { id } = docTemplate(rt);
  rt.call('createReportSchedule', { frequency: 'daily', hour: 6, templateId: id, sheetName: 'Data', batchSize: 2, saveToFolder: true });
  const result = rt.call('runScheduledReportify', { triggerUid: '=HYPERLINK("http://evil.example")' });
  assert.equal(result, undefined);
  const log = rt.values('Reportify Run Log');
  assert.equal(log.length, 2);
  assert.equal(log[1][4], 'Generated');
  assert.match(log[1][6], /Report 1.*Report 2/);
  assert.ok(String(log[1][2]).includes('HYPERLINK'), 'the trigger text is kept as text, not a formula');
  assert.equal(rt.state.created.filter(c => c.type === 'driveCopy').length, 2);
});

test('a scheduled run with no saved schedule, or a deleted template, is logged as skipped', () => {
  const rt = setup();
  assert.equal(rt.call('runScheduledReportNow').outcome, 'skipped');
  const { id } = docTemplate(rt);
  rt.call('createReportSchedule', { frequency: 'daily', hour: 6, templateId: id });
  rt.call('deleteReportTemplate', id);
  assert.equal(rt.call('runScheduledReportNow').outcome, 'skipped');
  assert.equal(rt.values('Reportify Run Log').length, 3);
});

test('dialogs open from the menu and the sidebar functions they call exist', () => {
  const rt = setup();
  rt.open('FULL');
  for (const fn of ['openReportBuilder', 'openTemplateManager', 'openReportHistory', 'openSettings', 'openRunLog']) {
    rt.call(fn);
    assert.ok(rt.lastUi(), `${fn} shows something`);
  }
});

test('the manifest asks only for what the code uses: MailApp not GmailApp, UTC, no restricted Gmail scope', () => {
  const manifest = JSON.parse(fs.readFileSync(new URL('../src/appsscript.json', import.meta.url), 'utf8'));
  assert.equal(manifest.timeZone, 'Etc/UTC');
  assert.ok(manifest.oauthScopes.includes('https://www.googleapis.com/auth/script.send_mail'));
  assert.equal(manifest.oauthScopes.some(s => /mail\.google\.com|gmail/.test(s)), false);
  const code = fs.readFileSync(new URL('../src/Code.gs', import.meta.url), 'utf8');
  assert.equal(/GmailApp/.test(code.replace(/\/\/.*$/gm, '').replace(/\/\*[\s\S]*?\*\//g, '')), false);
});
