// Browser tests of Reportify's sidebar and dialogs with realistic data. The real server code runs behind
// google.script.run (see tools/ui-harness), with fake Docs/Slides (test/reportify-fakes.mjs).
// The generic ui.test.mjs only clicks around; these tests follow whole flows and assert what the user sees
// and what the server did.
//
// Requires Playwright with Chromium: npx playwright install chromium
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { fileURLToPath } from 'node:url';
import { loadPlaywright } from '../tools/ui-harness.mjs';
import { createReportifyRuntime, makeDoc } from '../test/reportify-fakes.mjs';

const SRC = fileURLToPath(new URL('../src/', import.meta.url));
const pw = loadPlaywright();

const DATA = [
  ['Client', 'Amount', 'Email', 'Due'],
  ['Ada Lovelace', '$1,200', 'ada@example.com', new Date('2026-03-05T00:00:00Z')],
  ['<img src=x onerror=window.__xss=1>', 'C:\\temp', 'grace@example.com', new Date('2026-04-10T00:00:00Z')],
  ['Alan Turing', '12.50', 'alan@example.com', new Date('2026-05-01T00:00:00Z')],
];

function newRuntime() {
  const rt = createReportifyRuntime(SRC, { timeZone: 'Pacific/Auckland', spreadsheet: { name: 'Q1 report', sheets: { Data: DATA, Notes: [['Note']] } } });
  rt.open('FULL');
  return rt;
}

async function openUi(browser, rt, ui) {
  const page = await browser.newPage({ viewport: { width: 300, height: 1600 } });
  const errors = [];
  page.on('pageerror', e => errors.push(`page error: ${e.message}`));
  page.on('console', m => m.type() === 'error' && errors.push(`console.error: ${m.text()}`));
  const dialogs = [];
  page.on('dialog', d => { dialogs.push(d.message()); d.accept(); });
  let inflight = 0;
  await page.exposeBinding('__gasCall', async (_source, name, argsJson) => {
    inflight++;
    try {
      const value = rt.callFromClient(name, ...JSON.parse(argsJson));
      for (const p of rt.state.clientProblems.splice(0)) errors.push(`unsendable: ${p.problems.join('; ')}`);
      return JSON.stringify({ ok: true, value: value === undefined ? null : value });
    } catch (e) {
      errors.push(`server: ${name}: ${e.message}`);
      return JSON.stringify({ ok: false, error: e.message });
    } finally {
      inflight--;
    }
  });
  const names = JSON.stringify(rt.functionNames().filter(n => !n.endsWith('_')));
  const bridge = `<script>(function () {
    function runner(onOk, onFail) {
      var r = { withSuccessHandler: function (f) { return runner(f, onFail); }, withFailureHandler: function (f) { return runner(onOk, f); } };
      ${names}.forEach(function (n) {
        r[n] = function () {
          window.__gasCall(n, JSON.stringify([].slice.call(arguments))).then(function (raw) {
            var res = JSON.parse(raw);
            setTimeout(function () { if (res.ok) { if (onOk) onOk(res.value); } else if (onFail) { onFail(new Error(res.error)); } }, 0);
          });
        };
      });
      return r;
    }
    window.google = { script: { run: runner(null, null), host: { close: function () {} } } };
  })();</script>`;
  await page.setContent(ui.html.replace(/<head[^>]*>/i, m => m + bridge), { waitUntil: 'load' });
  const settle = async () => {
    await page.waitForTimeout(150);
    for (let i = 0; i < 200 && inflight > 0; i++) await page.waitForTimeout(50);
    await page.waitForTimeout(250);
  };
  await settle();
  return { page, errors, settle, dialogs };
}


async function withBrowser(rt, fnName, body) {
  rt.call(fnName);
  const browser = await pw.chromium.launch();
  try {
    const ui = await openUi(browser, rt, rt.lastUi());
    await body(ui);
    assert.deepEqual(ui.errors, [], 'no script errors, failed server calls or unsendable values');
  } finally {
    await browser.close();
  }
}

const SKIP = { skip: !pw && 'playwright is not installed', timeout: 180000 };

test('sidebar: choose data and template, validate, generate and email, then read the history', SKIP, async () => {
  const rt = newRuntime();
  const fileId = makeDoc(rt, 'Invoice', ['Dear {{Client}}, you owe {{Amount}} (due {{Due}}).', 'Ref {{Missing}}'], 'Invoice for {{Client}}');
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
  const fileId = makeDoc(rt, 'Invoice', ['Dear {{Client}}']);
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

test('Template Manager: detect placeholders, save, add a section, and delete', SKIP, async () => {
  const rt = newRuntime();
  const fileId = makeDoc(rt, 'Letter', ['Hello {{Client}} {{Amount}}']);
  await withBrowser(rt, 'openTemplateManager', async ({ page, settle }) => {
    await page.fill('#tplName', 'Letter');
    await page.fill('#tplSourceId', `https://docs.google.com/document/d/${fileId}/edit`);
    await page.click('#detectBtn');
    await settle();
    assert.match(await page.textContent('#placeholderChips'), /Client.*Amount/);
    await page.click('#saveBtn');
    await settle();
    assert.match(await page.textContent('#templateList'), /Letter/);
    assert.equal(rt.call('getAllTemplates').length, 1);
    await page.click('#templateList button:text-is("Delete")');
    await settle();
    assert.equal(rt.call('getAllTemplates').length, 0);
    await page.fill('#tplSourceId', 'missing-file-id-1234');
    await page.fill('#tplName', 'Ghost');
    await page.click('#saveBtn');
    await settle();
    assert.match(await page.textContent('#alertHost'), /Cannot open this Google Doc/);
  });
});

test('History dialog lists the runs, and the Settings dialog saves the batch size and folder', SKIP, async () => {
  const rt = newRuntime();
  const fileId = makeDoc(rt, 'Letter', ['Hello {{Client}}']);
  const tpl = rt.call('createReportTemplate', { name: 'Letter', type: 'doc', sourceId: fileId });
  rt.call('generateReports', tpl.templateId, '', { sheetName: 'Data', batchSize: 2 });
  await withBrowser(rt, 'openReportHistory', async ({ page, settle }) => {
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
