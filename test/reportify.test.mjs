// Unit tests for Reportify through the mock runtime, with fake Docs/Slides (see reportify-fakes.mjs).
// Each test names the behaviour it protects; the ones marked "bug" guard a defect found in review.
//
// Reportify 1.2.0 asks for the drive.file scope. The mock's DriveApp can open everything, so every
// test runs with a model of drive.file in front of it (restrictToPickedFiles): Reportify can open
// only the template files the user picked in Google's file picker and the files and folders it
// created, and a call that lists or searches Drive is refused and recorded.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { fileURLToPath } from 'node:url';
import { createReportifyRuntime, restrictToPickedFiles, makeDoc, makeDeck, docText, deckText } from './reportify-fakes.mjs';

const SRC = fileURLToPath(new URL('../src/', import.meta.url));
// Values from the add-on's VM come from another realm: compare them as plain JSON.
const eq = (actual, expected, message) => assert.deepEqual(JSON.parse(JSON.stringify(actual)), expected, message);
const readText = rel => fs.readFileSync(new URL(rel, import.meta.url), 'utf8');
const stripComments = code => code.replace(/\/\*[\s\S]*?\*\//g, '').replace(/(^|[^:\\])\/\/.*$/gm, '$1');

const TOKEN = 'mock-oauth-token'; // what the mock's ScriptApp.getOAuthToken() returns
const NOT_SET_UP = 'The file picker is not set up yet. The add-on\'s publisher needs to add PICKER_API_KEY and PICKER_APP_ID to the script properties (see PUBLISHING.md).';
const NOT_PICKED = 'Reportify can only use template files you pick. Click Pick template file and choose it. If this keeps happening with a file you picked, the add-on\'s publisher needs to check the PICKER_APP_ID script property (see PUBLISHING.md).';
const NOT_AN_ID = 'That is not a Google Drive file ID. Reportify can only use template files you pick. Click Pick template file and choose the file.';
const NO_FILE = 'Pick the template file first: click Pick template file.';
const REPICK_NOT_PICKED = 'Reportify can only use template files you pick. Click "Pick file again" and choose it. If this keeps happening with a file you picked, the add-on\'s publisher needs to check the PICKER_APP_ID script property (see PUBLISHING.md).';
const REPICK_NOT_AN_ID = 'That is not a Google Drive file ID. Reportify can only use template files you pick. Click "Pick file again" and choose the file.';
const REPICK_NO_FILE = 'Pick the template file first: click "Pick file again".';
const NOT_FOUND = 'Template not found. It may have been deleted: click Refresh.';
const DRIVE_ERROR = /No item with the given ID|do not have permission/;
const legacyMessage = name => `Reportify cannot open the template file of "${name}". Open Template Manager and click "Pick file again" for this template.`;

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
  rt.drive = restrictToPickedFiles(rt);
  return rt;
}

/** A Google Doc in the user's Drive that the user picked in the Template Manager's file picker. */
function pickedDoc(rt, name, paragraphs, header, footer) {
  const fileId = makeDoc(rt, name, paragraphs, header, footer);
  rt.drive.pick([fileId]);
  return fileId;
}

function pickedDeck(rt, name, slides) {
  const fileId = makeDeck(rt, name, slides);
  rt.drive.pick([fileId]);
  return fileId;
}

function docTemplate(rt, paragraphs = ['Dear {{Name}},', 'You owe {{ amount }} by {{Due}}.'], header = 'For {{Name}}', footer) {
  const fileId = pickedDoc(rt, 'Invoice template', paragraphs, header, footer);
  const res = rt.call('createReportTemplate', { name: 'Invoice', type: 'doc', sourceId: fileId, placeholders: [] });
  assert.equal(res.success, true, res.error);
  return { fileId, id: res.templateId };
}

/** A template as Reportify 1.1.0 saved it: the ID of a file that was pasted, never picked. */
function legacyTemplate(rt, name = 'Old invoice') {
  const fileId = makeDoc(rt, 'Old invoice template', ['Dear {{Name}}', 'You owe {{Amount}}']);
  const id = 'template_0b7c4f3e-1d2a-4c5b-9e8f-0123456789ab';
  rt.call('saveReportTemplate', id, {
    id, name, description: 'Saved by 1.1.0', type: 'doc', sourceId: fileId, placeholders: ['Name', 'Amount'],
    sections: [], emailSettings: {}, created: '2026-11-02T09:00:00.000Z', lastUsed: '2026-11-30T09:00:00.000Z', usageCount: 3,
  });
  return { fileId, id };
}

const documentProperties = rt => JSON.stringify([...rt.state.properties.document].sort());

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

test('drive.file only: the manifest and the listing ask for drive.file (never drive), and src/ never lists or searches Drive', () => {
  const manifest = JSON.parse(readText('../src/appsscript.json'));
  eq(manifest.oauthScopes, [
    'https://www.googleapis.com/auth/spreadsheets.currentonly',
    'https://www.googleapis.com/auth/script.container.ui',
    'https://www.googleapis.com/auth/documents',
    'https://www.googleapis.com/auth/presentations',
    'https://www.googleapis.com/auth/drive.file',
    'https://www.googleapis.com/auth/script.send_mail',
    'https://www.googleapis.com/auth/script.scriptapp',
  ]);
  assert.equal(manifest.oauthScopes.includes('https://www.googleapis.com/auth/drive'), false, 'the restricted drive scope is gone');
  assert.equal(manifest.oauthScopes.some(s => /\/auth\/drive\.(readonly|metadata)/.test(s)), false);

  const listing = JSON.parse(readText('../marketplace.json'));
  eq(listing.scopes.map(s => s.scope), manifest.oauthScopes, 'marketplace.json lists exactly the manifest scopes, in order');
  for (const s of listing.scopes) assert.ok(s.why && s.why.length > 40, `a reason for ${s.scope}`);
  eq(listing.externalServices.map(s => s.host), ['apis.google.com', 'docs.google.com']);

  const sources = fs.readdirSync(SRC).filter(f => /\.(gs|html)$/.test(f));
  for (const file of sources) {
    const text = fs.readFileSync(new URL(`../src/${file}`, import.meta.url), 'utf8');
    assert.doesNotMatch(text, /\b(getRootFolder|getFiles|getFolders|searchFiles|searchFolders|getFilesByName|getFoldersByName|getFilesByType|getTrashedFiles|getTrashedFolders|continueFileIterator|continueFolderIterator)\s*\(/, `${file} lists or searches Drive`);
    assert.doesNotMatch(text, /\bDrive\.(Files|Children|Parents)\b|googleapis\.com\/drive\/v\d|UrlFetchApp/, `${file} calls the Drive API directly`);
    assert.doesNotMatch(text, /AIza[0-9A-Za-z_-]{20,}|ya29\.[0-9A-Za-z_-]+/, `${file} contains an API key or a token`);
  }
  const code = stripComments(readText('../src/Code.gs'));
  eq([...new Set([...code.matchAll(/\bDriveApp\.(\w+)/g)].map(m => m[1]))].sort(), ['createFolder', 'getFileById', 'getFolderById'],
    'DriveApp only opens files and folders by ID and creates the reports folder');
  assert.equal(code.match(/getOAuthToken/g).length, 1, 'the token is read in one place');
  const pickerConfig = code.match(/function getPickerConfig\(\) \{([\s\S]*?)\n\}/)[1];
  assert.doesNotMatch(pickerConfig, /setProperty|CacheService|console\.|Logger\./, 'the token is not stored or logged');
  for (const line of code.split('\n').filter(l => /console\.\w+\(|Logger\.log\(/.test(l))) {
    assert.doesNotMatch(line, /token|getPickerConfig/i, `logs the token: ${line.trim()}`);
  }

  const page = readText('../src/TemplateManager.html');
  assert.match(page, /<script src="https:\/\/apis\.google\.com\/js\/api\.js" onload="onApiLoad\(\)" onerror="onApiLoadError\(\)"><\/script>/);
  for (const call of ['.setOAuthToken(config.token)', '.setDeveloperKey(config.apiKey)', '.setAppId(config.appId)', '.setOrigin(google.script.host.origin)', '.setSize(dialogSize.width - 2, dialogSize.height - 2)']) {
    assert.ok(page.includes(call), `the picker is built with ${call}`);
  }
  assert.doesNotMatch(page, /console\.|localStorage|sessionStorage|document\.cookie/, 'the dialog neither logs nor stores anything');
  assert.equal(page.replace('!config.token', '').replace('.setOAuthToken(config.token)', '').includes('.token'), false, 'the token goes to the picker only');
  assert.match(page, /getElementById\('pickedName'\)\.textContent = /, 'the picked name is set as text');
  assert.doesNotMatch(page, /tplSourceId|tplType/, 'no field to paste an ID or choose the type');
});

test('getPickerConfig: the exact "not set up" message until both script properties are set, trimmed values, and the token goes nowhere else', () => {
  const rt = setup();
  const script = rt.state.properties.script;
  const notSetUp = () => assert.throws(() => rt.call('getPickerConfig'), e => e.message === NOT_SET_UP);
  notSetUp();
  script.set('PICKER_API_KEY', 'test-picker-key');
  notSetUp();
  script.delete('PICKER_API_KEY');
  script.set('PICKER_APP_ID', '123456789012');
  notSetUp();
  script.set('PICKER_API_KEY', '   ');
  notSetUp();
  script.set('PICKER_API_KEY', 'test-picker-key');
  script.set('PICKER_APP_ID', ' \t\n');
  notSetUp();
  script.set('PICKER_API_KEY', '  test-picker-key\n');
  script.set('PICKER_APP_ID', ' 123456789012 ');
  eq(rt.callFromClient('getPickerConfig'), { token: TOKEN, apiKey: 'test-picker-key', appId: '123456789012' });
  assert.equal(script.size, 2, 'nothing else is stored');

  // A whole round trip: pick, save, generate, email, schedule, history. The token appears nowhere.
  const { id } = docTemplate(rt);
  rt.call('generateReports', id, '', { sheetName: 'Data', saveToFolder: true, emailReports: true, emailConfig: { subject: 'Invoice {{Name}}', body: 'Hi' } });
  rt.call('createReportSchedule', { frequency: 'daily', hour: 6, templateId: id, sheetName: 'Data' });
  rt.call('runScheduledReportNow');
  rt.open('FULL');
  rt.call('openTemplateManager');
  const everything = JSON.stringify({
    logs: rt.state.logs, alerts: rt.state.alerts, ui: rt.state.ui, emails: rt.state.emails,
    properties: [...rt.state.properties.document, ...rt.state.properties.user, ...rt.state.properties.script],
    log: rt.values('Reportify Run Log'), data: rt.values('Data'), history: rt.call('getReportHistory', 10),
  });
  assert.equal(everything.includes(TOKEN), false, 'the token is not logged, stored, shown or emailed');
});

test('everything but the file picker works without PICKER_API_KEY and PICKER_APP_ID', () => {
  const rt = setup();
  const { id } = docTemplate(rt);
  const res = rt.call('generateReports', id, '', { sheetName: 'Data', saveToFolder: true });
  assert.equal(res.reportsGenerated, 3, JSON.stringify(res));
  assert.equal(rt.call('createReportSchedule', { frequency: 'daily', hour: 6, templateId: id, sheetName: 'Data' }).success, true);
  assert.equal(rt.call('runScheduledReportNow').outcome, 'generated');
  rt.open('FULL');
  for (const fn of ['openReportBuilder', 'openTemplateManager', 'openReportHistory', 'openSettings']) rt.call(fn);
  assert.equal(rt.state.properties.script.size, 0);
  assert.throws(() => rt.call('getPickerConfig'), e => e.message === NOT_SET_UP);
});

test('a template is saved from a picked Google Doc or Slides file by its file ID, validated, listed and deleted', () => {
  const rt = setup();
  const doc = pickedDoc(rt, 'Invoice template', ['Dear {{Name}}']);
  const deck = pickedDeck(rt, 'Quarterly deck', [['Hello {{Name}}']]);
  const letter = rt.callFromClient('createReportTemplate', { name: ' Letter ', description: 'Monthly', type: 'doc', sourceId: doc, placeholders: ['Name'] });
  assert.equal(letter.success, true, letter.error);
  assert.equal(letter.template.sourceId, doc);
  assert.equal(letter.template.name, 'Letter');
  const slides = rt.callFromClient('createReportTemplate', { name: 'Deck', type: 'slides', sourceId: deck });
  assert.equal(slides.success, true, slides.error);
  eq(rt.callFromClient('getAllTemplates').map(t => [t.name, t.type, t.sourceId]), [['Letter', 'doc', doc], ['Deck', 'slides', deck]]);
  eq(rt.call('validateTemplateConfig', { name: 'x', type: 'slides', sourceId: deck }), { isValid: true });
  assert.equal(rt.call('createReportTemplate', { name: '', type: 'doc', sourceId: doc }).error, 'Template name is required');
  assert.equal(rt.call('createReportTemplate', { name: 'x', type: 'sheet', sourceId: doc }).error, 'Template type must be "doc" or "slides"');
  assert.equal(rt.call('createReportTemplate', null).error, 'Template name is required');
  assert.equal(rt.call('deleteReportTemplate', letter.templateId).success, true);
  eq(rt.call('getAllTemplates').map(t => t.name), ['Deck']);
  eq([...new Set(rt.drive.calls().map(c => c[0]).filter(n => n.startsWith('DriveApp.')))], ['DriveApp.getFileById'], 'Drive is only asked to open the picked files');
  eq(rt.drive.violations(), []);
});

test('a file that was not picked is refused with a plain message (not Drive\'s error) and nothing is saved', () => {
  const rt = setup();
  const notPicked = makeDoc(rt, 'Pasted template', ['{{Name}}']);
  const before = documentProperties(rt);
  const res = rt.callFromClient('createReportTemplate', { name: 'Letter', type: 'doc', sourceId: notPicked });
  eq(res, { success: false, error: NOT_PICKED });
  assert.doesNotMatch(res.error, DRIVE_ERROR);
  eq(rt.call('validateTemplateConfig', { name: 'Letter', type: 'doc', sourceId: notPicked }), { isValid: false, error: NOT_PICKED });
  assert.equal(rt.call('createReportTemplate', { name: 'Gone', type: 'doc', sourceId: 'deleted-file-id-0001' }).error, NOT_PICKED);
  assert.equal(documentProperties(rt), before, 'nothing is saved');
  eq(rt.call('getAllTemplates'), []);
  // Once the user picks it, the same file is accepted.
  rt.drive.pick([notPicked]);
  assert.equal(rt.call('createReportTemplate', { name: 'Letter', type: 'doc', sourceId: notPicked }).success, true);
});

test('the picked file must have the template\'s type: Slides as a Doc, a Doc as Slides or a PDF are refused and nothing is saved', () => {
  const rt = setup();
  const doc = pickedDoc(rt, 'Letter doc', ['{{Name}}']);
  const deck = pickedDeck(rt, 'Sales deck', [['{{Name}}']]);
  const pdf = rt.eval("__fullDriveApp.createFile('Scan.pdf', 'pdf bytes', 'application/pdf').getId()");
  rt.drive.pick([pdf]);
  const before = documentProperties(rt);
  assert.equal(rt.call('createReportTemplate', { name: 'A', type: 'doc', sourceId: deck }).error, '"Sales deck" is not a Google Doc. Pick a Google Doc as the template file.');
  assert.equal(rt.call('createReportTemplate', { name: 'B', type: 'slides', sourceId: doc }).error, '"Letter doc" is not a Google Slides presentation. Pick a Google Slides presentation as the template file.');
  assert.equal(rt.call('createReportTemplate', { name: 'C', type: 'doc', sourceId: pdf }).error, '"Scan.pdf" is not a Google Doc. Pick a Google Doc as the template file.');
  assert.equal(documentProperties(rt), before);
});

test('only a Drive file ID is accepted: a link, short or odd text and non-strings are refused before Drive is asked', () => {
  const rt = setup();
  const doc = pickedDoc(rt, 'Letter', ['{{Name}}']);
  const before = rt.drive.calls().length;
  const notIds = [
    `https://docs.google.com/document/d/${doc}/edit`, 'short', 'abc def ghi jkl', '<img src=x onerror=alert(1)>', ` ${doc}`, `${doc}\n`,
    '../../../etc/passwd', 12345678901234, [doc], { id: doc }, true,
  ];
  for (const sourceId of notIds) {
    assert.equal(rt.call('createReportTemplate', { name: 'Letter', type: 'doc', sourceId }).error, NOT_AN_ID, JSON.stringify(sourceId));
  }
  for (const sourceId of [undefined, null, '']) {
    assert.equal(rt.call('createReportTemplate', { name: 'Letter', type: 'doc', sourceId }).error, NO_FILE);
  }
  eq(rt.drive.calls().slice(before), [], 'Drive was never asked');
  eq(rt.call('getAllTemplates'), []);
});

test('extractPlaceholders reads body, header and footer, de-duplicates, and ignores section markers', () => {
  const rt = setup();
  const fileId = pickedDoc(rt, 'T', ['{{Name}} {{Name}}', '{{#section:Notes}}', '{{ Amount }}', '{{/section:Notes}}'], 'H {{Due}}', 'F {{Email}}');
  const res = rt.call('extractPlaceholders', fileId, 'doc');
  eq(res.placeholders.sort(), ['Amount', 'Due', 'Email', 'Name']);
  assert.equal(rt.call('extractPlaceholders', 'nope', 'doc').success, false);
  assert.equal(rt.call('extractPlaceholders', `https://docs.google.com/document/d/${fileId}/edit`, 'doc').success, false, 'a link is not a file ID');
});

test('"Pick file again": updateTemplateSource points a template at the picked file, refreshes its placeholders and keeps the rest', () => {
  const rt = setup();
  const { id } = docTemplate(rt);
  assert.equal(rt.call('updateTemplateSections', id, [{ name: 'Notes', sheetName: 'Data', rangeNotation: 'A1:A3' }]).success, true);
  const record = rt.call('getReportTemplate', id);
  const next = pickedDoc(rt, 'Invoice template 2027', ['Hello {{Name}}, see {{Email}}']);
  const res = rt.callFromClient('updateTemplateSource', id, next);
  assert.equal(res.success, true, res.error);
  assert.equal(res.fileName, 'Invoice template 2027');
  const after = rt.call('getReportTemplate', id);
  assert.equal(after.sourceId, next);
  eq(after.placeholders, ['Name', 'Email']);
  eq({ ...after, sourceId: record.sourceId, placeholders: record.placeholders }, JSON.parse(JSON.stringify(record)), 'nothing else changes');
  eq(res.template, JSON.parse(JSON.stringify(after)));
  const gen = rt.call('generateReports', id, '', { sheetName: 'Data', batchSize: 1 });
  assert.equal(docText(rt, gen.reports[0].reportId).body, 'Hello Ada Lovelace, see ada@example.com');
});

test('"Pick file again" refuses an unknown template, a value that is not a file ID, a file that was not picked and a file of another type', () => {
  const rt = setup();
  const { id } = docTemplate(rt);
  const record = JSON.stringify(rt.call('getReportTemplate', id));
  const doc = pickedDoc(rt, 'Other letter', ['{{Name}}']);
  const deck = pickedDeck(rt, 'Deck <b>bold</b>', [['{{Name}}']]);
  const notPicked = makeDoc(rt, 'Not picked', ['{{Name}}']);
  const before = rt.drive.calls().length;
  const refusedEarly = [
    [['template_does-not-exist', doc], NOT_FOUND],
    [['list', doc], NOT_FOUND],
    [[null, doc], NOT_FOUND],
    [[{ id }, doc], NOT_FOUND],
    [[id, `https://docs.google.com/document/d/${doc}/edit`], REPICK_NOT_AN_ID],
    [[id, 'short'], REPICK_NOT_AN_ID],
    [[id, 42], REPICK_NOT_AN_ID],
    [[id, { id: doc }], REPICK_NOT_AN_ID],
    [[id, ''], REPICK_NO_FILE],
    [[id, null], REPICK_NO_FILE],
    [[id], REPICK_NO_FILE],
  ];
  for (const [args, error] of refusedEarly) {
    eq(rt.call('updateTemplateSource', ...args), { success: false, error }, JSON.stringify(args));
  }
  eq(rt.drive.calls().slice(before), [], 'Drive is not asked about IDs that are not file IDs');
  eq(rt.call('updateTemplateSource', id, notPicked), { success: false, error: REPICK_NOT_PICKED });
  eq(rt.call('updateTemplateSource', id, deck), { success: false, error: '"Deck <b>bold</b>" is not a Google Doc. Pick a Google Doc as the template file.' });
  assert.equal(JSON.stringify(rt.call('getReportTemplate', id)), record, 'the template is unchanged');
});

test('"Pick file again" writes the template while it holds the document lock', () => {
  const rt = setup();
  const { id } = docTemplate(rt);
  const next = pickedDoc(rt, 'New letter', ['{{Name}}']);
  rt.eval(`(function () {
    var held = 0;
    var realGetLock = LockService.getDocumentLock;
    LockService.getDocumentLock = function () {
      var lock = realGetLock.call(LockService);
      return {
        waitLock: function (ms) { lock.waitLock(ms); held++; },
        tryLock: function (ms) { var ok = lock.tryLock(ms); if (ok) held++; return ok; },
        releaseLock: function () { held--; lock.releaseLock(); },
        hasLock: function () { return held > 0; }
      };
    };
    var props = PropertiesService.getDocumentProperties();
    var realSet = props.setProperty;
    globalThis.__writes = [];
    props.setProperty = function (key, value) { __writes.push({ key: key, locked: held > 0 }); return realSet.call(props, key, value); };
  })()`);
  assert.equal(rt.call('updateTemplateSource', id, next).success, true);
  eq(JSON.parse(rt.eval('JSON.stringify(__writes)')), [{ key: `reportify_template_${id}`, locked: true }]);
});

test('a template saved by 1.1.0 (a pasted ID drive.file cannot open) fails with a plain message and creates nothing; "Pick file again" fixes it', () => {
  const rt = setup();
  const { id, fileId } = legacyTemplate(rt);
  const res = rt.callFromClient('generateReports', id, '', {
    sheetName: 'Data', saveToFolder: true, emailReports: true, emailConfig: { subject: 'Invoice {{Name}}', body: 'Hi' },
  });
  eq(res, { success: false, error: legacyMessage('Old invoice') });
  assert.doesNotMatch(res.error, DRIVE_ERROR, 'Drive\'s error is not shown');
  eq(rt.state.created.filter(c => c.type !== 'driveFile'), [], 'no copy and no folder');
  assert.equal(rt.state.emails.length, 0);
  eq(rt.call('getReportHistory', 5), []);
  assert.equal(rt.call('getReportTemplate', id).usageCount, 3);
  assert.equal(rt.state.properties.user.get('reportify_folder_ids'), undefined, 'no reports folder');
  eq(rt.drive.calls().map(c => c.slice(0, 2)), [['DriveApp.getFileById', fileId]], 'only the template file was asked for');
  eq(rt.drive.violations(), []);
  // A template whose sourceId is not even an ID gets the same message without asking Drive.
  rt.call('saveReportTemplate', 'template_old-link', { id: 'template_old-link', name: 'Linked', type: 'doc', sourceId: 'https://docs.google.com/document/d/x/edit' });
  eq(rt.call('generateReports', 'template_old-link', '', { sheetName: 'Data' }), { success: false, error: legacyMessage('Linked') });
  assert.equal(rt.drive.calls().length, 1);

  // The user clicks "Pick file again" and picks the same file in Google's picker.
  rt.drive.pick([fileId]);
  const fixed = rt.call('updateTemplateSource', id, fileId);
  assert.equal(fixed.success, true, fixed.error);
  const again = rt.call('generateReports', id, '', { sheetName: 'Data', saveToFolder: true, batchSize: 1 });
  assert.equal(again.success, true, again.error);
  assert.equal(docText(rt, again.reports[0].reportId).body, 'Dear Ada Lovelace\nYou owe $1,200');
});

test('Validate Setup checks the template file as Generate does: a 1.1.0 template gets the same plain message until "Pick file again"', () => {
  const rt = setup();
  const { id, fileId } = legacyTemplate(rt);
  // Docs can read the file (the documents scope), but generating copies it with DriveApp, which cannot.
  eq(rt.callFromClient('getTemplatePlaceholders', id), { success: false, error: legacyMessage('Old invoice') });
  eq(rt.drive.calls().map(c => c.slice(0, 2)), [['DriveApp.getFileById', fileId]]);
  const gone = 'Template not found. It may have been deleted: choose another template.';
  // 'list' would read the stored list of template IDs (reportify_template_list) as if it were a template.
  for (const bad of ['template_deleted', 'list', 'reportify_template_x', '', 42, null, { id }]) {
    eq(rt.callFromClient('getTemplatePlaceholders', bad), { success: false, error: gone }, `refused: ${JSON.stringify(bad)}`);
  }
  rt.call('saveReportTemplate', 'template_old-link', { id: 'template_old-link', name: 'Linked', type: 'doc', sourceId: 'https://docs.google.com/document/d/x/edit' });
  eq(rt.call('getTemplatePlaceholders', 'template_old-link'), { success: false, error: legacyMessage('Linked') });
  assert.equal(rt.drive.calls().length, 1, 'Drive is asked only for a file ID');

  rt.drive.pick([fileId]);
  assert.equal(rt.call('updateTemplateSource', id, fileId).success, true);
  eq(rt.callFromClient('getTemplatePlaceholders', id), { success: true, placeholders: ['Name', 'Amount'] });
  eq(rt.drive.violations(), []);
});

test('a picked template generates under drive.file: the template is opened first, then the folder is made, then the copies; the PDFs are emailed', () => {
  const rt = setup();
  const { id, fileId } = docTemplate(rt);
  const before = rt.drive.calls().length;
  const res = rt.call('generateReports', id, '', {
    sheetName: 'Data', saveToFolder: true, emailReports: true, emailConfig: { subject: 'Invoice for {{Name}}', body: 'Hi {{Name}}' },
  });
  assert.equal(res.success, true, res.error);
  assert.equal(res.reportsGenerated, 3);
  assert.equal(res.reportsFailed, 0, JSON.stringify(res.failures));
  assert.equal(res.emailSummary.sent, 2);
  eq(rt.state.emails.map(m => [m.to, m.attachments]), [['ada@example.com', 1], ['grace@example.com', 1]]);
  const calls = rt.drive.calls().slice(before).map(c => c.slice(0, 2));
  const at = name => calls.findIndex(c => c[0] === name);
  eq(calls[0], ['DriveApp.getFileById', fileId], 'the template file is opened before anything is created');
  assert.ok(at('DriveApp.createFolder') > 0 && at('DriveApp.createFolder') < at('item.makeCopy'), JSON.stringify(calls));
  eq(calls.filter(c => c[0] === 'item.makeCopy').map(c => c[1]), [fileId, fileId, fileId]);
  eq(calls.filter(c => c[0] === 'item.getAs').map(c => c[1]), [res.reports[0].reportId, res.reports[1].reportId], 'the PDFs come from the copies');
  eq(rt.drive.violations(), []);
  // A second run reuses the folder: Reportify created it, so drive.file opens it.
  const again = rt.call('generateReports', id, '', { sheetName: 'Data', saveToFolder: true, batchSize: 1 });
  assert.equal(again.folderUrl, res.folderUrl);
  assert.equal(rt.state.created.filter(c => c.type === 'driveFolder').length, 1);
});

test('a reports folder saved by 1.1.0 that drive.file cannot open is replaced by a new folder of the same name', () => {
  const rt = setup();
  const { id } = docTemplate(rt);
  const oldFolder = rt.eval("__fullDriveApp.createFolder('Reportify Reports').getId()");
  rt.state.properties.user.set('reportify_folder_ids', JSON.stringify({ 'Reportify Reports': oldFolder }));
  const res = rt.call('generateReports', id, '', { sheetName: 'Data', saveToFolder: true, batchSize: 1 });
  assert.equal(res.success, true, res.error);
  assert.equal(res.reportsGenerated, 1);
  assert.equal(res.folderName, 'Reportify Reports');
  const saved = JSON.parse(rt.state.properties.user.get('reportify_folder_ids'))['Reportify Reports'];
  assert.notEqual(saved, oldFolder);
  assert.equal(res.folderUrl.endsWith(saved), true);
  eq(rt.drive.violations(), []);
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
  eq(rt.drive.violations(), []);
});

test('slides: placeholders are replaced literally on every slide', () => {
  const rt = setup();
  const deck = pickedDeck(rt, 'Deck', [['Welcome {{Name}}', 'Total {{ Amount }}'], ['Contact {{Email}}']]);
  const tpl = rt.call('createReportTemplate', { name: 'Deck', type: 'slides', sourceId: deck });
  const res = rt.call('generateReports', tpl.templateId, '', { sheetName: 'Data', batchSize: 2 });
  assert.equal(res.reportsGenerated, 2, JSON.stringify(res.failures));
  eq(deckText(rt, res.reports[1].reportId), ['Welcome Grace Hopper | Total C:\\temp', 'Contact grace@example.com']);
  assert.match(res.reports[0].reportName, /Presentation 1/);
});

test('a template file that was deleted after it was picked fails the run with the plain message, and a missing template is named', () => {
  const rt = setup();
  const { id, fileId } = docTemplate(rt);
  rt.drive.revoke([fileId]); // Drive no longer opens it (deleted, or access removed)
  const res = rt.call('generateReports', id, '', { sheetName: 'Data', saveToFolder: true, batchSize: 2 });
  eq(res, { success: false, error: legacyMessage('Invoice') });
  eq(rt.state.created.filter(c => c.type !== 'driveFile'), []);
  assert.equal(rt.call('generateReports', 'template_missing', '', {}).error, 'Template not found. It may have been deleted: choose another template.');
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

  const deck = pickedDeck(rt, 'Deck', [['{{#section:Late}} Late {{/section:Late}}'], ['Summary {{Name}}']]);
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

test('a scheduled run of a picked template works under drive.file (the trigger runs as the user who picked it) and emails the PDFs', () => {
  const rt = setup();
  const { id } = docTemplate(rt);
  rt.call('createReportSchedule', {
    frequency: 'weekly', weekDay: 'monday', hour: 6, templateId: id, sheetName: 'Data', saveToFolder: true,
    emailReports: true, emailConfig: { subject: 'Your invoice, {{Name}}', body: 'Attached.' },
  });
  rt.call('runScheduledReportify', { triggerUid: 'trigger-1' });
  const log = rt.values('Reportify Run Log');
  assert.equal(log[1][4], 'Generated', log[1].join(' | '));
  assert.match(log[1][5], /3 report\(s\) created from template "Invoice"\..*Email: 2 sent, 0 failed, 1 skipped\./);
  assert.equal(rt.state.created.filter(c => c.type === 'driveCopy').length, 3);
  eq(rt.state.emails.map(m => [m.to, m.subject, m.attachments]), [['ada@example.com', 'Your invoice, Ada Lovelace', 1], ['grace@example.com', 'Your invoice, Grace Hopper', 1]]);
  eq(rt.drive.violations(), []);
});

test('a scheduled run of a 1.1.0 template is logged as Failed with the plain message and creates nothing; after "Pick file again" it generates', () => {
  const rt = setup();
  const { id, fileId } = legacyTemplate(rt);
  rt.call('createReportSchedule', { frequency: 'daily', hour: 6, templateId: id, sheetName: 'Data', batchSize: 2, saveToFolder: true });
  rt.call('runScheduledReportify', { triggerUid: 'trigger-1' });
  let log = rt.values('Reportify Run Log');
  assert.equal(log[1][4], 'Failed');
  assert.equal(log[1][8], legacyMessage('Old invoice'));
  eq(rt.state.created.filter(c => c.type !== 'driveFile'), []);
  rt.drive.pick([fileId]);
  assert.equal(rt.call('updateTemplateSource', id, fileId).success, true);
  rt.call('runScheduledReportify', { triggerUid: 'trigger-1' });
  log = rt.values('Reportify Run Log');
  assert.equal(log[2][4], 'Generated');
  assert.equal(rt.state.created.filter(c => c.type === 'driveCopy').length, 2);
  eq(rt.drive.violations(), []);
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

test('the Template Manager is an 800 x 600 dialog that tells the picker its size; About shows the version and the Drive access', () => {
  const rt = setup();
  rt.open('FULL');
  rt.call('openTemplateManager');
  const ui = rt.lastUi();
  assert.equal(ui.type, 'modal');
  assert.equal(ui.title, 'Template Manager');
  eq([Number(ui.width), Number(ui.height)], [800, 600]);
  assert.match(ui.html, /<body data-dialog-width="800" data-dialog-height="600">/);
  assert.match(ui.html, /<script src="https:\/\/apis\.google\.com\/js\/api\.js" onload="onApiLoad\(\)" onerror="onApiLoadError\(\)"><\/script>/);
  assert.match(ui.html, /id="pickBtn"[^>]*>Pick template file<\/button>/);
  assert.doesNotMatch(ui.html, /<\?|\?>|tplSourceId/, 'the scriptlets were evaluated, and there is no ID field');
  rt.call('showAbout');
  const about = rt.state.alerts.at(-1).prompt;
  assert.match(about, /^Reportify v1\.2\.0\n/);
  assert.match(about, /Reportify works only with the template files you pick in the Template Manager and the reports and the folder it creates\. It cannot list or search the rest of your Drive\./);
  const changelog = readText('../CHANGELOG.md');
  assert.equal(changelog.match(/^## (\d+\.\d+\.\d+)/m)[1], rt.eval('REPORTIFY_VERSION'), 'the version in the code is the CHANGELOG\'s newest');
});

test('the manifest asks only for what the code uses: MailApp not GmailApp, UTC, no restricted Gmail scope', () => {
  const manifest = JSON.parse(readText('../src/appsscript.json'));
  assert.equal(manifest.timeZone, 'Etc/UTC');
  assert.ok(manifest.oauthScopes.includes('https://www.googleapis.com/auth/script.send_mail'));
  assert.equal(manifest.oauthScopes.some(s => /mail\.google\.com|gmail/.test(s)), false);
  const code = readText('../src/Code.gs');
  assert.equal(/GmailApp/.test(code.replace(/\/\/.*$/gm, '').replace(/\/\*[\s\S]*?\*\//g, '')), false);
});
