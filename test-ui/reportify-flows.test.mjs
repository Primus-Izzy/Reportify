// Browser tests of Reportify's sidebar and dialogs with realistic data. The real server code runs behind
// google.script.run (see tools/ui-harness), with fake Docs/Slides and the drive.file model of
// test/reportify-fakes.mjs: Reportify can open only the template files the user picked and the files
// it created.
// The generic ui.test.mjs only clicks around; these tests follow whole flows and assert what the user sees
// and what the server did. The Template Manager's file picker runs against a stand-in for Google's
// api.js and picker (FAKE_PICKER_API, as in OCRExtract's tests); picking a file there also gives
// Reportify access to it in the drive.file model, as Google's picker does.
//
// Requires Playwright with Chromium: npx playwright install chromium
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { fileURLToPath } from 'node:url';
import { loadPlaywright, bridgeScript } from '../tools/ui-harness.mjs';
import { createReportifyRuntime, restrictToPickedFiles, makeDoc, makeDeck } from '../test/reportify-fakes.mjs';

const SRC = fileURLToPath(new URL('../src/', import.meta.url));
const pw = loadPlaywright();
const eq = (actual, expected, message) => assert.deepEqual(JSON.parse(JSON.stringify(actual)), expected, message);

const TOKEN = 'mock-oauth-token'; // what the mock's ScriptApp.getOAuthToken() returns
const NOT_SET_UP = 'The file picker is not set up yet. The add-on\'s publisher needs to add PICKER_API_KEY and PICKER_APP_ID to the script properties (see PUBLISHING.md).';
const DOC_MIME = 'application/vnd.google-apps.document';
const SLIDES_MIME = 'application/vnd.google-apps.presentation';
const API_JS = 'https://apis.google.com/js/api.js';

const DATA = [
  ['Client', 'Amount', 'Email', 'Due'],
  ['Ada Lovelace', '$1,200', 'ada@example.com', new Date('2026-03-05T00:00:00Z')],
  ['<img src=x onerror=window.__xss=1>', 'C:\\temp', 'grace@example.com', new Date('2026-04-10T00:00:00Z')],
  ['Alan Turing', '12.50', 'alan@example.com', new Date('2026-05-01T00:00:00Z')],
];

/**
 * Google's api.js and file picker, faked with the same names and constant values. It records the
 * calls the page makes (window.__pickerCalls); once the picker is shown, window.__pick(action, docs)
 * answers like Google's picker does.
 */
const FAKE_PICKER_API = `(function () {
  var calls = window.__pickerCalls = [];
  function recorder(name) {
    return function () { calls.push([name].concat([].slice.call(arguments))); return this; };
  }
  function DocsView(viewId) { calls.push(['DocsView', viewId]); }
  ['setMimeTypes', 'setIncludeFolders', 'setSelectFolderEnabled', 'setMode'].forEach(function (m) { DocsView.prototype[m] = recorder('view.' + m); });
  function PickerBuilder() { calls.push(['PickerBuilder']); }
  ['addView', 'hideTitleBar', 'setOAuthToken', 'setDeveloperKey', 'setAppId', 'setOrigin', 'setSize', 'enableFeature', 'setMaxItems'].forEach(function (m) { PickerBuilder.prototype[m] = recorder(m); });
  PickerBuilder.prototype.setCallback = function (callback) { calls.push(['setCallback']); this.callback = callback; return this; };
  PickerBuilder.prototype.build = function () {
    var callback = this.callback;
    return {
      setVisible: function (visible) {
        calls.push(['setVisible', visible]);
        window.__pick = function (action, docs) {
          var data = { action: action };
          if (docs) data.docs = docs;
          callback(data);
        };
      }
    };
  };
  window.gapi = {
    load: function (name, options) {
      calls.push(['gapi.load', name]);
      window.google.picker = {
        DocsView: DocsView, PickerBuilder: PickerBuilder,
        ViewId: { DOCS: 'all' }, DocsViewMode: { GRID: 'grid', LIST: 'list' },
        Feature: { MULTISELECT_ENABLED: 'multiselectEnabled', NAV_HIDDEN: 'navHidden' },
        Response: { ACTION: 'action', DOCUMENTS: 'docs' },
        Action: { PICKED: 'picked', CANCEL: 'cancel', LOADED: 'loaded' },
        Document: { ID: 'id', NAME: 'name', MIME_TYPE: 'mimeType', URL: 'url' }
      };
      setTimeout(options.callback, 0);
    }
  };
})();`;

function newRuntime() {
  const rt = createReportifyRuntime(SRC, { timeZone: 'Pacific/Auckland', spreadsheet: { name: 'Q1 report', sheets: { Data: DATA, Notes: [['Note']] } } });
  rt.drive = restrictToPickedFiles(rt);
  rt.open('FULL');
  return rt;
}

/** The publisher's one-time set-up of the file picker (the values are made up). */
function setUpPicker(rt) {
  rt.state.properties.script.set('PICKER_API_KEY', 'test-picker-key');
  rt.state.properties.script.set('PICKER_APP_ID', '123456789012');
}

/** A Google Doc the user picked earlier in the Template Manager's file picker. */
function pickedDoc(rt, name, paragraphs, header) {
  const fileId = makeDoc(rt, name, paragraphs, header);
  rt.drive.pick([fileId]);
  return fileId;
}

/** What Google's picker returns for a file: more fields than the page uses. */
const pickerDocument = (id, name, mimeType) => ({ id, name, mimeType, url: `https://docs.google.com/document/d/${id}/edit`, description: '', sizeBytes: 0, parentId: 'parent-folder', serviceId: 'docs' });

/**
 * Shows a sidebar or dialog (an rt.state.ui entry) in a new page of its own size, with
 * google.script.run wired to the server code. network.apiJs is what https://apis.google.com/js/api.js
 * returns (null: it fails to load; a test can change it later); every other request fails. Returns
 * the page, the problems seen (errors), the errors the server threw (serverErrors), the server calls
 * made ({name, args}), the browser dialogs, all console text and the google.script.host calls.
 */
async function openUi(browser, rt, ui, { apiJs = FAKE_PICKER_API } = {}) {
  const viewport = ui.type === 'sidebar' ? { width: 300, height: 1600 } : { width: Number(ui.width), height: Number(ui.height) };
  const page = await browser.newPage({ viewport });
  const errors = [];
  const serverErrors = [];
  const calls = [];
  const host = [];
  const dialogs = [];
  const consoleText = [];
  const network = { apiJs, apiJsRequests: 0 };
  page.on('pageerror', e => errors.push(`page error: ${e.message}`));
  page.on('console', m => {
    consoleText.push(m.text());
    if (m.type() === 'error' && !/Failed to load resource|net::ERR_/.test(m.text())) errors.push(`console.error: ${m.text()}`);
  });
  page.on('dialog', d => { dialogs.push(d.message()); d.accept(); });
  await page.route('**/*', route => {
    const url = route.request().url();
    if (url === API_JS) {
      network.apiJsRequests++;
      return network.apiJs ? route.fulfill({ status: 200, contentType: 'application/javascript', body: network.apiJs }) : route.abort();
    }
    if (/^(data:|blob:|about:blank)/.test(url)) return route.continue();
    return route.abort();
  });
  let inflight = 0;
  await page.exposeBinding('__gasCall', async (_source, name, argsJson) => {
    inflight++;
    const args = JSON.parse(argsJson);
    calls.push({ name, args });
    try {
      const value = rt.callFromClient(name, ...args);
      for (const p of rt.state.clientProblems.splice(0)) errors.push(`unsendable: ${p.problems.join('; ')}`);
      return JSON.stringify({ ok: true, value: value === undefined ? null : value });
    } catch (e) {
      serverErrors.push(`${name}: ${e.message}`);
      return JSON.stringify({ ok: false, error: e.message });
    } finally {
      inflight--;
    }
  });
  await page.exposeBinding('__gasHost', async (_source, action) => { host.push(action); });
  const bridge = `<script>${bridgeScript(rt.functionNames().filter(n => !n.endsWith('_')))}</script>`;
  await page.setContent(ui.html.replace(/<head[^>]*>/i, m => m + bridge), { waitUntil: 'load' });
  const settle = async () => {
    await page.waitForTimeout(150);
    for (let i = 0; i < 200 && inflight > 0; i++) await page.waitForTimeout(50);
    await page.waitForTimeout(250);
  };
  await settle();
  return { page, errors, serverErrors, calls, host, dialogs, consoleText, network, settle };
}

async function withBrowser(rt, fnName, body, options) {
  rt.call(fnName);
  const browser = await pw.chromium.launch();
  try {
    const ui = await openUi(browser, rt, rt.lastUi(), options);
    await body(ui);
    assert.deepEqual(ui.errors, [], 'no script errors or unsendable values');
    assert.deepEqual(ui.serverErrors, [], 'no server call failed unexpectedly');
  } finally {
    await browser.close();
  }
}

/** Opens Google's (fake) picker from a button and waits until it is shown. */
async function openPicker(ui, selector) {
  await ui.page.evaluate(() => { delete window.__pick; });
  await ui.page.click(selector);
  await ui.page.waitForFunction(() => typeof window.__pick === 'function', null, { timeout: 5000 });
}

/** The user picks these files in Google's picker, which also gives Reportify access to them. */
async function pick(rt, ui, docs) {
  rt.drive.pick(docs.map(d => d.id));
  await ui.page.evaluate(d => window.__pick('picked', d), docs);
  await ui.settle();
}

const pickerCalls = page => page.evaluate(() => window.__pickerCalls.map(c => c.map(v => (v && typeof v === 'object' ? '[view]' : v))));
const imagesOnPage = page => page.evaluate(() => document.querySelectorAll('img').length);

const SKIP = { skip: !pw && 'playwright is not installed', timeout: 180000 };

test('sidebar: choose data and template, validate, generate and email, then read the history', SKIP, async () => {
  const rt = newRuntime();
  const fileId = pickedDoc(rt, 'Invoice', ['Dear {{Client}}, you owe {{Amount}} (due {{Due}}).', 'Ref {{Missing}}'], 'Invoice for {{Client}}');
  const tpl = rt.call('createReportTemplate', { name: 'Invoice', description: 'Monthly invoice', type: 'doc', sourceId: fileId });
  rt.call('updateUserSettings', { defaultBatchSize: 2 });
  await withBrowser(rt, 'openReportBuilder', async ({ page, settle, dialogs }) => {
    // The data is read on load: three records, header row not counted, and the saved batch size applies.
    assert.equal(await page.textContent('#rowCount'), '3');
    assert.equal(await page.textContent('#sheetName'), 'Data');
    assert.match(await page.textContent('#headersDisplay'), /Client.*Amount.*Email.*Due/);
    assert.equal(await page.inputValue('#batchSize'), '2');
    assert.equal(await page.isDisabled('#generateBtn'), true, 'generating needs a template first');

    await page.click(`.template-item[data-template-id="${tpl.templateId}"]`);
    assert.equal(await page.isDisabled('#generateBtn'), false);

    await page.click('#validateBtn');
    await settle();
    assert.match(await page.textContent('.alert'), /Missing/);

    await page.check('#emailReports');
    await page.click('#generateBtn');
    await settle();
    assert.match(dialogs.at(-1), /Generate up to 2 report\(s\) and email each one as a PDF/);
    const links = await page.$$eval('#resultsList a', as => as.map(a => a.getAttribute('href')));
    assert.ok(links.filter(h => h.startsWith('https://docs.google.com/document/d/')).length >= 2, 'a link to every report');
    const text = await page.textContent('.alert');
    assert.match(text, /1 more row\(s\) were not turned into reports because a run creates at most 2 report\(s\)/);
    assert.match(text, /No column matches: Missing/);
    assert.match(await page.textContent('#progressSection'), /Reportify Reports/);
    assert.equal(rt.state.emails.length, 2);
    assert.equal(rt.state.emails.every(m => m.service === 'MailApp' && m.attachments === 1), true);

    // Declining the email confirmation sends nothing and creates nothing.
    const before = rt.state.created.length;
    dialogs.length = 0;
    await page.evaluate(() => { window.confirm = () => false; });
    await page.click('#generateBtn');
    await settle();
    assert.equal(rt.state.created.length, before);
    assert.equal(rt.state.emails.length, 2);

    // Analytics shows the run with a time in the spreadsheet's zone.
    await page.click('.tab[data-tab="analytics"]');
    await settle();
    assert.match(await page.textContent('#recentActivity'), /\d{4}-\d{2}-\d{2} \d{2}:\d{2}/);
    assert.equal(await page.textContent('#totalReports'), '2');
    assert.equal(await page.evaluate(() => document.querySelector('.tab.active').dataset.tab), 'analytics');
  });
  eq(rt.drive.violations(), []);
});

test('sidebar: Validate Setup gives a 1.1.0 template the plain "Pick file again" message, as text', SKIP, async () => {
  const rt = newRuntime();
  // Saved by 1.1.0 from a pasted ID: Docs can read the file, but drive.file does not let Reportify copy it.
  const name = 'Old <b>invoice</b>';
  const pasted = makeDoc(rt, 'Old invoice template', ['Dear {{Client}}, you owe {{Amount}}']);
  const id = 'template_0b7c4f3e-1d2a-4c5b-9e8f-0123456789ab';
  rt.call('saveReportTemplate', id, {
    id, name, description: 'Saved by 1.1.0', type: 'doc', sourceId: pasted, placeholders: ['Client', 'Amount'],
    sections: [], emailSettings: {}, created: '2026-11-02T09:00:00.000Z', lastUsed: null, usageCount: 2,
  });
  await withBrowser(rt, 'openReportBuilder', async ({ page, settle, calls }) => {
    await page.click(`.template-item[data-template-id="${id}"]`);
    await page.click('#validateBtn');
    await settle();
    assert.equal(await page.textContent('.alert span:last-child'),
      `Error validating template: Reportify cannot open the template file of "${name}". Open Template Manager and click "Pick file again" for this template.`);
    assert.equal(await page.locator('.alert b').count(), 0, 'the name stays text');
    eq(calls.filter(c => c.name === 'getTemplatePlaceholders').map(c => c.args), [[id]]);
  });
  eq(rt.state.created.filter(c => c.type !== 'driveFile'), [], 'validating creates nothing');
  eq(rt.drive.violations(), []);
});

test('sidebar: a bad range is explained, an empty selection is refused', SKIP, async () => {
  const rt = newRuntime();
  await withBrowser(rt, 'openReportBuilder', async ({ page, settle }) => {
    await page.fill('#dataRange', 'nonsense');
    await page.click('button:text-is("Load Range")');
    await settle();
    assert.match(await page.textContent('.alert'), /not a valid range/);
    await page.fill('#dataRange', 'A1:D2');
    await page.click('button:text-is("Load Range")');
    await settle();
    assert.equal(await page.textContent('#rowCount'), '1');
  });
});

test('sidebar: the schedule tab saves one trigger in the spreadsheet zone, replaces it, and disables it', SKIP, async () => {
  const rt = newRuntime();
  const fileId = pickedDoc(rt, 'Invoice', ['Dear {{Client}}']);
  const tpl = rt.call('createReportTemplate', { name: 'Invoice', type: 'doc', sourceId: fileId });
  await withBrowser(rt, 'openReportBuilder', async ({ page, settle, dialogs }) => {
    await page.click('.tab[data-tab="schedule"]');
    await settle();
    assert.equal(await page.inputValue('#scheduleTimezone'), 'Pacific/Auckland');
    assert.match(await page.textContent('#timezoneHelp'), /Pacific\/Auckland/);
    assert.match(await page.textContent('#scheduleStatus'), /Not scheduled/);

    await page.selectOption('#scheduleFrequency', 'weekly');
    await page.selectOption('#scheduleWeekDay', 'FRIDAY');
    await page.selectOption('#scheduleHour', '7');
    await page.click('#saveScheduleBtn');
    await settle();
    assert.match(await page.textContent('#scheduleStatus'), /Installed and active/);
    assert.equal(rt.state.triggers.length, 1);
    assert.equal(rt.state.triggers[0]._spec.tz, 'Pacific/Auckland');

    // Saving again replaces the trigger rather than adding a second one.
    await page.selectOption('#scheduleFrequency', 'daily');
    await page.click('#saveScheduleBtn');
    await settle();
    assert.equal(rt.state.triggers.length, 1);

    // E-mailing every run needs an explicit confirmation.
    await page.check('#scheduleEmail');
    await page.click('#saveScheduleBtn');
    await settle();
    assert.match(dialogs.at(-1), /Every scheduled run will email each report/);

    await page.click('#disableScheduleBtn');
    await settle();
    assert.equal(rt.state.triggers.length, 0);
    assert.match(await page.textContent('#scheduleStatus'), /Not scheduled/);
    assert.ok(tpl.success);
  });
});

test('Template Manager: pick a Doc in Google\'s file picker (its name shown as text), detect placeholders and save; a Slides pick saves a Slides template; another file type is refused', SKIP, async () => {
  const rt = newRuntime();
  setUpPicker(rt);
  const XSS_NAME = '<img src=x onerror=window.__xss=1> Letter';
  const docId = makeDoc(rt, XSS_NAME, ['Hello {{Client}} {{Amount}}']);
  const deckId = makeDeck(rt, 'Quarterly deck', [['Welcome {{Client}}'], ['Total {{Amount}}']]);
  await withBrowser(rt, 'openTemplateManager', async ui => {
    const { page, settle, calls, consoleText } = ui;
    assert.deepEqual(page.viewportSize(), { width: 800, height: 600 });
    assert.equal(await page.textContent('#pickedName'), 'No file picked yet');
    assert.equal(await page.$('#tplSourceId'), null, 'there is no field to paste an ID or a link');
    await page.fill('#tplName', 'Letter');
    await page.click('#saveBtn');
    assert.match(await page.textContent('#alertHost'), /Pick the template file first/);

    await openPicker(ui, '#pickBtn');
    assert.equal(await page.isDisabled('#pickBtn'), true, 'one pick at a time');
    assert.equal(await page.textContent('#pickerStatus'), 'Pick a Google Doc or Google Slides file in the picker.');
    assert.deepEqual(await pickerCalls(page), [
      ['gapi.load', 'picker'],
      ['DocsView', 'all'],
      ['view.setMimeTypes', `${DOC_MIME},${SLIDES_MIME}`],
      ['view.setIncludeFolders', true],
      ['view.setSelectFolderEnabled', false],
      ['view.setMode', 'list'],
      ['PickerBuilder'],
      ['addView', '[view]'],
      ['enableFeature', 'navHidden'],
      ['hideTitleBar'],
      ['setOAuthToken', TOKEN],
      ['setDeveloperKey', 'test-picker-key'],
      ['setAppId', '123456789012'],
      ['setOrigin', 'https://docs.google.com'],
      ['setSize', 798, 598],
      ['setCallback'],
      ['setVisible', true],
    ], 'Docs and Slides only, one file, built as in Google\'s Apps Script sample');
    await pick(rt, ui, [pickerDocument(docId, XSS_NAME, DOC_MIME)]);
    assert.equal(await page.textContent('#pickedName'), XSS_NAME, 'the picked name is shown as text');
    assert.equal(await imagesOnPage(page), 0, 'no element is created from the name');
    assert.equal(await page.evaluate(() => window.__xss), undefined, 'no script runs');
    assert.equal(await page.textContent('#pickedType'), 'Google Doc');
    assert.equal(await page.isHidden('#pickerStatus'), true);
    assert.equal(await page.isDisabled('#pickBtn'), false);

    await page.click('#detectBtn');
    await settle();
    assert.match(await page.textContent('#placeholderChips'), /Client.*Amount/);
    await page.click('#saveBtn');
    await settle();
    assert.match(await page.textContent('#alertHost'), /Template saved/);
    assert.equal(await page.textContent('#pickedName'), 'No file picked yet', 'the form is ready for the next template');
    eq(rt.call('getAllTemplates').map(t => [t.name, t.type, t.sourceId, t.placeholders]), [['Letter', 'doc', docId, ['Client', 'Amount']]]);

    // A Slides file: the type follows the pick.
    await page.fill('#tplName', 'Deck');
    await openPicker(ui, '#pickBtn');
    await pick(rt, ui, [pickerDocument(deckId, 'Quarterly deck', SLIDES_MIME)]);
    assert.equal(await page.textContent('#pickedName'), 'Quarterly deck');
    assert.equal(await page.textContent('#pickedType'), 'Google Slides');
    await page.click('#saveBtn');
    await settle();
    eq(rt.call('getAllTemplates').map(t => [t.name, t.type, t.sourceId]), [['Letter', 'doc', docId], ['Deck', 'slides', deckId]]);
    eq(calls.filter(c => c.name === 'createReportTemplate').map(c => [c.args[0].type, c.args[0].sourceId]), [['doc', docId], ['slides', deckId]]);
    assert.match(await page.textContent('#templateList'), /Letter[\s\S]*Deck/);
    assert.equal(await page.$$eval('#templateList .repick-btn', buttons => buttons.length), 2, '"Pick file again" for every template');

    // The token went to the picker only: not into the page, not to the console.
    assert.equal(calls.filter(c => c.name === 'getPickerConfig').length, 2, 'a fresh token for each pick');
    assert.equal((await page.content()).includes(TOKEN), false);
    assert.equal(consoleText.some(t => t.includes(TOKEN)), false);

    // Should the picker ever return another kind of file, the page refuses it as text and keeps no file.
    await page.fill('#tplName', 'Scan');
    await openPicker(ui, '#pickBtn');
    await page.evaluate(d => window.__pick('picked', d), [pickerDocument('pdf0123456789abcdef', 'Scan.pdf', 'application/pdf')]);
    await settle();
    assert.equal(await page.textContent('#pickerStatus'), 'Pick a Google Doc or a Google Slides file.');
    assert.equal(await page.getAttribute('#pickerStatus', 'class'), 'picker-status error');
    assert.equal(await page.textContent('#pickedName'), 'No file picked yet');
    assert.equal(await page.isDisabled('#pickBtn'), false, 'the user can pick again');
    await page.click('#saveBtn');
    assert.match(await page.textContent('#alertHost'), /Pick the template file first/);
    eq(rt.call('getAllTemplates').map(t => t.name), ['Letter', 'Deck'], 'nothing was saved');

    await page.click('#templateList .template-item:first-child button:text-is("Delete")');
    await settle();
    eq(rt.call('getAllTemplates').map(t => t.name), ['Deck']);
  });
  const res = rt.call('generateReports', rt.call('getAllTemplates')[0].id, '', { sheetName: 'Data', batchSize: 1 });
  assert.equal(res.reportsGenerated, 1, JSON.stringify(res));
  eq(rt.drive.violations(), []);
});

test('Template Manager: the "not set up" message, a blocked api.js that can be retried, and Cancel, which changes nothing', SKIP, async () => {
  const rt = newRuntime();
  const docId = makeDoc(rt, 'Letter', ['Hello {{Client}}']);
  await withBrowser(rt, 'openTemplateManager', async ui => {
    const { page, settle, calls, serverErrors } = ui;
    await page.click('#pickBtn');
    await settle();
    assert.equal(await page.textContent('#pickerStatus'), NOT_SET_UP);
    assert.equal(await page.getAttribute('#pickerStatus', 'class'), 'picker-status error');
    assert.deepEqual(await pickerCalls(page), [['gapi.load', 'picker']], 'the picker is not built without a key and an app ID');
    assert.equal(await page.isDisabled('#pickBtn'), false, 'the user can try again');
    assert.deepEqual(serverErrors.splice(0), [`getPickerConfig: ${NOT_SET_UP}`]);

    // The publisher adds the two script properties; the next try opens the picker.
    setUpPicker(rt);
    await openPicker(ui, '#pickBtn');
    await pick(rt, ui, [pickerDocument(docId, 'Letter', DOC_MIME)]);
    assert.equal(await page.textContent('#pickedName'), 'Letter');
    assert.equal(await page.isHidden('#pickerStatus'), true, 'the old message is gone');

    // Cancel: the picked file, the form and the saved templates stay as they were.
    await page.fill('#tplName', 'Kept name');
    const before = calls.length;
    await openPicker(ui, '#pickBtn');
    await page.evaluate(() => window.__pick('cancel'));
    await settle();
    assert.equal(await page.textContent('#pickedName'), 'Letter');
    assert.equal(await page.textContent('#pickedType'), 'Google Doc');
    assert.equal(await page.inputValue('#tplName'), 'Kept name');
    assert.equal(await page.isHidden('#pickerStatus'), true);
    assert.equal(await page.isDisabled('#pickBtn'), false);
    assert.deepEqual(calls.slice(before).map(c => c.name), ['getPickerConfig'], 'Cancel calls nothing on the server');
    eq(rt.call('getAllTemplates'), []);
  });

  // Google's api.js does not load (offline, or a browser extension blocks apis.google.com).
  await withBrowser(rt, 'openTemplateManager', async ui => {
    const { page, settle, network } = ui;
    assert.equal(network.apiJsRequests, 1);
    await page.click('#pickBtn');
    await settle();
    assert.equal(await page.textContent('#pickerStatus'), 'Google\'s file picker could not be loaded. Check your internet connection (and any browser extension that blocks apis.google.com), then try again.');
    assert.equal(network.apiJsRequests, 2, 'Pick template file loads it again');
    assert.equal(await page.isDisabled('#pickBtn'), false);
    network.apiJs = FAKE_PICKER_API;
    await openPicker(ui, '#pickBtn');
    await pick(rt, ui, [pickerDocument(docId, 'Letter', DOC_MIME)]);
    assert.equal(await page.textContent('#pickedName'), 'Letter');
    await page.fill('#tplName', 'Letter');
    await page.click('#saveBtn');
    await settle();
    eq(rt.call('getAllTemplates').map(t => [t.name, t.sourceId]), [['Letter', docId]]);
  }, { apiJs: null });
});

test('Template Manager: "Pick file again" points a 1.1.0 template at the picked file; a file of another type is refused, as text', SKIP, async () => {
  const rt = newRuntime();
  setUpPicker(rt);
  // Saved by 1.1.0 from a pasted ID: drive.file does not open that file.
  const pasted = makeDoc(rt, 'Old invoice template', ['Dear {{Client}}, you owe {{Amount}}']);
  const id = 'template_0b7c4f3e-1d2a-4c5b-9e8f-0123456789ab';
  rt.call('saveReportTemplate', id, {
    id, name: 'Old invoice', description: 'Saved by 1.1.0', type: 'doc', sourceId: pasted, placeholders: ['Client', 'Amount'],
    sections: [], emailSettings: {}, created: '2026-11-02T09:00:00.000Z', lastUsed: null, usageCount: 2,
  });
  assert.equal(rt.call('generateReports', id, '', { sheetName: 'Data' }).error,
    'Reportify cannot open the template file of "Old invoice". Open Template Manager and click "Pick file again" for this template.');
  const deck = makeDeck(rt, '<img src=x onerror=window.__xss=2> deck', [['{{Client}}']]);
  const fresh = makeDoc(rt, 'Invoice template 2027', ['Hello {{Client}}, total {{Amount}}, due {{Due}}']);
  await withBrowser(rt, 'openTemplateManager', async ui => {
    const { page, calls } = ui;
    assert.match(await page.textContent('#templateList'), /Old invoice/);
    await openPicker(ui, '#templateList .repick-btn');
    assert.equal(await page.isDisabled('#templateList .repick-btn'), true, 'one pick at a time');
    assert.equal(await page.isDisabled('#pickBtn'), true);

    // A Slides file for a Doc template: the server refuses it and the message is shown as text.
    await pick(rt, ui, [pickerDocument(deck, 'name from the picker', SLIDES_MIME)]);
    assert.equal(await page.textContent('#pickerStatus'), '"<img src=x onerror=window.__xss=2> deck" is not a Google Doc. Pick a Google Doc as the template file.');
    assert.equal(await page.getAttribute('#pickerStatus', 'class'), 'picker-status error');
    assert.equal(await imagesOnPage(page), 0);
    assert.equal(await page.evaluate(() => window.__xss), undefined);
    assert.equal(rt.call('getReportTemplate', id).sourceId, pasted, 'the template is unchanged');
    assert.equal(await page.isDisabled('#templateList .repick-btn'), false, 'the user can try again');

    // The right file.
    await openPicker(ui, '#templateList .repick-btn');
    await pick(rt, ui, [pickerDocument(fresh, 'Invoice template 2027', DOC_MIME)]);
    assert.equal(await page.textContent('#alertHost'), '"Old invoice" now uses the file "Invoice template 2027".');
    assert.equal(await page.isHidden('#pickerStatus'), true);
    eq(calls.filter(c => c.name === 'updateTemplateSource').map(c => c.args), [[id, deck], [id, fresh]]);
    assert.equal(calls.filter(c => c.name === 'getAllTemplates').length, 2, 'the list is reloaded after the change');
  });
  const updated = rt.call('getReportTemplate', id);
  assert.equal(updated.sourceId, fresh);
  eq(updated.placeholders, ['Client', 'Amount', 'Due']);
  const res = rt.call('generateReports', id, '', { sheetName: 'Data', batchSize: 1 });
  assert.equal(res.success, true, res.error);
  assert.equal(res.reportsGenerated, 1);
  eq(rt.drive.violations(), []);
});

test('History dialog lists the runs, and the Settings dialog saves the batch size and folder', SKIP, async () => {
  const rt = newRuntime();
  const fileId = pickedDoc(rt, 'Letter', ['Hello {{Client}}']);
  const tpl = rt.call('createReportTemplate', { name: 'Letter', type: 'doc', sourceId: fileId });
  rt.call('generateReports', tpl.templateId, '', { sheetName: 'Data', batchSize: 2 });
  await withBrowser(rt, 'openReportHistory', async ({ page }) => {
    assert.match(await page.textContent('#historyList'), /Letter/);
    assert.match(await page.textContent('#historyList'), /\d{4}-\d{2}-\d{2} \d{2}:\d{2}/);
    await page.click('.history-summary');
    assert.equal(await page.$$eval('.history-reports a', as => as.length), 2);
  });
  await withBrowser(rt, 'openSettings', async ({ page, settle }) => {
    assert.equal(await page.inputValue('#defaultBatchSize'), '25');
    assert.equal(await page.inputValue('#reportFolder'), 'Reportify Reports');
    await page.fill('#defaultBatchSize', '60');
    await page.click('#saveBtn');
    await settle();
    assert.match(await page.textContent('#alertHost'), /between 1 and 50/);
    await page.fill('#defaultBatchSize', '10');
    await page.fill('#reportFolder', 'Board packs');
    await page.click('#saveBtn');
    await settle();
    assert.match(await page.textContent('#alertHost'), /Settings saved/);
    assert.deepEqual(JSON.parse(JSON.stringify(rt.call('getUserSettings'))), { defaultBatchSize: 10, reportFolder: 'Board packs' });
  });
});
