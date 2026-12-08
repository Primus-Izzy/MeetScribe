// Browser test of the MeetScribe sidebar's main flow with realistic data: create a meeting sheet,
// import a calendar event, generate the minutes, email them, track action items (including a status
// change and escaped task text) and change settings. DocumentApp and CalendarApp are the recording
// fakes from test/fakes.mjs. The generic ui.test.mjs only clicks around an empty spreadsheet.
//
// Requires Playwright with Chromium: npx playwright install chromium
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { fileURLToPath } from 'node:url';
import { createAddonRuntime } from '../tools/gas-mock/index.mjs';
import { loadPlaywright } from '../tools/ui-harness.mjs';
import { fakeDocumentApp, fakeCalendarApp } from '../test/fakes.mjs';

const SRC = fileURLToPath(new URL('../src/', import.meta.url));
const pw = loadPlaywright();

async function openUi(browser, rt, ui) {
  const page = await browser.newPage({ viewport: { width: 300, height: 1600 } });
  const errors = [];
  page.on('pageerror', e => errors.push(`page error: ${e.message}`));
  page.on('console', m => m.type() === 'error' && errors.push(`console.error: ${m.text()}`));
  page.on('dialog', d => d.accept());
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
  return { page, errors, settle };
}

test('sidebar flow: new meeting, calendar import, minutes, email, action items and settings', { skip: !pw && 'playwright is not installed', timeout: 180000 }, async () => {
  const rt = createAddonRuntime(SRC);
  rt.open('FULL');
  const docs = fakeDocumentApp(rt);
  rt.context.DocumentApp = docs.app;
  rt.context.CalendarApp = fakeCalendarApp(rt, [
    { id: 'planning@google.com', title: 'Q1 planning', start: new Date('2026-12-03T15:00:00Z'), end: new Date('2026-12-03T16:00:00Z'), location: 'Room 4', description: 'Agenda: Budget, Hiring plan', guests: [{ email: 'ann@example.com', name: 'Ann Lee' }, { email: 'bob.ray@example.com' }] },
    { id: 'lunch@google.com', title: 'Team lunch', start: new Date('2026-12-03T17:00:00Z'), end: new Date('2026-12-03T18:00:00Z') },
  ]);
  rt.call('showSidebar');
  const browser = await pw.chromium.launch();
  try {
    const { page, errors, settle } = await openUi(browser, rt, rt.lastUi());
    const message = () => page.textContent('#status-message');

    // Setup: no meeting sheet yet, then create one (Sheet1 is left alone).
    assert.match(await page.textContent('#template-status'), /Template Setup Required/);
    assert.equal(await page.textContent('#meeting-select option'), 'No meeting sheets yet');
    await page.click('button:text-is("New Meeting Sheet")');
    await settle();
    const sheetName = rt.sheetNames()[1];
    assert.match(sheetName, /^Meeting \d{4}-\d\d-\d\d$/);
    assert.match(await message(), /Created the meeting sheet/);
    assert.equal(await page.inputValue('#meeting-select'), sheetName);
    assert.match(await page.textContent('#template-status'), /Meeting sheet ready/);
    assert.equal(rt.values('Sheet1').length, 11);

    // Calendar: pick the day, choose the event, apply it to the meeting sheet.
    await page.click('.tab[data-tab="calendar"]');
    await settle();
    await page.fill('#calendar-date', '2026-12-03');
    await page.click('button:text-is("Find Events")');
    await settle();
    assert.deepEqual(await page.$$eval('.calendar-event .event-title', els => els.map(e => e.textContent)), ['Q1 planning', 'Team lunch']);
    assert.equal(await page.isEnabled('#apply-calendar-btn'), false);
    await page.click('.calendar-event:has-text("Q1 planning")');
    await page.click('#apply-calendar-btn');
    await settle();
    assert.match(await message(), /Imported "Q1 planning" .*2 attendees and 2 agenda items added/);
    assert.match(await page.textContent('#meeting-select'), /Q1 planning \(Meeting/);

    // The user completes the sheet: notes, a decision and action items (one with HTML in it).
    const sheet = rt.sheet(sheetName);
    sheet.getRange('A25').setValue('Budget');
    sheet.getRange('B25').setValue('Approved with a 5% buffer');
    sheet.getRange('A32').setValue('Hire two engineers');
    sheet.getRange('A38').setValue('Post the job ads');
    sheet.getRange('B38').setValue('Bob');
    sheet.getRange('C38').setValue('2026-11-25');
    sheet.getRange('D38').setValue('High');
    sheet.getRange('A39').setValue('Update <b>roadmap</b>');
    sheet.getRange('B39').setValue('Ann');

    // Generate the minutes.
    await page.click('.tab[data-tab="generate"]');
    await settle();
    assert.equal(await page.textContent('#preview-title'), 'Q1 planning');
    assert.match(await page.textContent('#preview-content'), /Attendees: 2 people[\s\S]*Agenda Items: 2 topics[\s\S]*Action Items: 2 tasks/);
    await page.click('#generate-btn');
    await settle();
    assert.match(await message(), /Meeting minutes document "Meeting Minutes - Q1 planning - 2026-12-03" created/);
    assert.equal(await page.getAttribute('#doc-link', 'href'), 'https://docs.google.com/document/d/doc-1/edit');
    assert.equal(await page.getAttribute('#step-minutes', 'class'), 'progress-step step-completed');
    assert.ok(docs.docs[0].elements.some(e => e.kind === 'table'));

    // Email them: recipients come from the sheet, the subject from Settings.
    await page.click('.tab[data-tab="email"]');
    await settle();
    assert.equal(await page.inputValue('#email-subject'), 'Meeting Minutes: Q1 planning - 2026-12-03');
    assert.match(await page.textContent('#email-recipients-preview'), /Ann Lee\s*ann@example\.com[\s\S]*Bob Ray\s*bob\.ray@example\.com/);
    await page.check('#share-document');
    await page.click('#email-send-btn');
    await settle();
    assert.match(await message(), /Meeting minutes emailed to 2 attendees\./);
    assert.deepEqual(rt.state.emails.map(e => [e.to, e.subject, e.attachments]), [['ann@example.com,bob.ray@example.com', 'Meeting Minutes: Q1 planning - 2026-12-03', 1]]);
    assert.deepEqual(docs.docs[0].viewers, ['ann@example.com', 'bob.ray@example.com']);
    assert.equal(docs.docs.length, 1, 'the generated document was reused');

    // Track the action items.
    await page.click('.tab[data-tab="actions"]');
    await settle();
    await page.click('button:text-is("Extract Action Items")');
    await settle();
    assert.match(await message(), /2 action items added to the "Action Items" sheet/);
    assert.equal(await page.textContent('#total-actions'), '2');
    assert.equal(await page.textContent('#overdue-actions'), '1');
    const tasks = await page.$$eval('.action-item .action-task', els => els.map(e => e.textContent));
    assert.deepEqual(tasks, ['Post the job adsOverdue', 'Update <b>roadmap</b>'], 'overdue first; task text shown as text');
    await page.selectOption('.action-item select[data-id="AI-0002"]', 'Completed');
    await settle();
    assert.match(await message(), /"Update <b>roadmap<\/b>" is now Completed\./);
    assert.equal(await page.textContent('#completed-actions'), '1');
    assert.equal(rt.values('Action Items')[2][5], 'Completed');

    // Settings: a new default subject is used by the Email tab.
    await page.click('.tab[data-tab="settings"]');
    await settle();
    await page.fill('#default-email-subject', 'Notes: {meetingTitle}');
    await page.click('button:text-is("Save Settings")');
    await settle();
    assert.match(await message(), /Settings saved/);
    await page.click('.tab[data-tab="email"]');
    await settle();
    assert.equal(await page.inputValue('#email-subject'), 'Notes: Q1 planning');
    await page.click('.tab[data-tab="settings"]');
    await page.uncheck('#setting-attach-pdf');
    await page.click('button:text-is("Save Settings")');
    await settle();
    assert.match(await message(), /attach the PDF, share the document, or both/);
    assert.deepEqual(errors, []);
  } finally {
    await browser.close();
  }
});
