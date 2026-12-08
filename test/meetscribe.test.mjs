// Unit tests for MeetScribe, run against the gas-mock Apps Script runtime. DocumentApp and
// CalendarApp are replaced with recording fakes (test/fakes.mjs) built on the mock's typed API
// model, so calling a method that does not exist in Apps Script fails here too.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { fileURLToPath } from 'node:url';
import { createAddonRuntime } from '../tools/gas-mock/index.mjs';
import { fakeDocumentApp, fakeCalendarApp } from './fakes.mjs';

const SRC = fileURLToPath(new URL('../src/', import.meta.url));

/** Rows of the meeting template (see writeTemplate_ in Code.gs). */
const ROW = { title: 2, date: 3, start: 4, end: 5, location: 6, type: 7, attendees: 11, agenda: 19, discussion: 25, decisions: 32, actions: 38, nextDate: 44, nextTime: 45 };

function runtime(options = {}) {
  const rt = createAddonRuntime(SRC, options);
  rt.open('FULL');
  const docs = fakeDocumentApp(rt);
  rt.context.DocumentApp = docs.app;
  return { rt, docs };
}

const todayIn = timeZone => new Intl.DateTimeFormat('en-CA', { timeZone, year: 'numeric', month: '2-digit', day: '2-digit' }).format(new Date());
const plusDays = (ymd, days) => new Date(Date.parse(`${ymd}T12:00:00Z`) + days * 86400000).toISOString().slice(0, 10);
const isDate = v => Object.prototype.toString.call(v) === '[object Date]';

function newMeeting(rt) {
  const result = rt.callFromClient('setupMeetingTemplate');
  assert.equal(result.success, true, result.error);
  return result.sheetName;
}

/** Fills a meeting sheet like a user typing into it: { A1: value, ... }. */
function fill(rt, sheetName, cells) {
  const sheet = rt.sheet(sheetName);
  for (const [a1, value] of Object.entries(cells)) sheet.getRange(a1).setValue(value);
}

function sprintReview(rt) {
  const name = newMeeting(rt);
  fill(rt, name, {
    [`B${ROW.title}`]: 'Sprint 42 review',
    [`B${ROW.date}`]: '2026-11-30',
    [`B${ROW.start}`]: '14:00',
    [`B${ROW.end}`]: '15:00',
    [`B${ROW.location}`]: 'Room 4 / Google Meet',
    [`A${ROW.attendees}`]: 'Ann Lee',
    [`B${ROW.attendees}`]: 'ann@example.com',
    [`A${ROW.attendees + 1}`]: 'Bob Ray',
    [`B${ROW.attendees + 1}`]: 'bob@example.com',
    [`A${ROW.attendees + 2}`]: 'Cy Park',
    [`B${ROW.agenda}`]: 'Demo of the new checkout',
    [`C${ROW.agenda}`]: '20 min',
    [`D${ROW.agenda}`]: 'Ann',
    [`B${ROW.agenda + 1}`]: 'Velocity',
    [`A${ROW.discussion}`]: 'Checkout',
    [`B${ROW.discussion}`]: 'Conversion up 4%',
    [`C${ROW.discussion}`]: 'Keep the A/B test running',
    [`A${ROW.decisions}`]: 'Ship checkout v2 on Monday',
    [`B${ROW.decisions}`]: 'All tests pass',
    [`A${ROW.decisions + 1}`]: 'Pause the legacy API',
    [`A${ROW.actions}`]: 'Write release notes',
    [`B${ROW.actions}`]: 'Bob',
    [`C${ROW.actions}`]: '2026-12-04',
    [`D${ROW.actions}`]: 'High',
    [`A${ROW.actions + 1}`]: "'=SUM(cost)",
    [`C${ROW.actions + 1}`]: 'next week',
    [`E${ROW.actions + 1}`]: 'In Progress',
    [`B${ROW.nextDate}`]: '2026-12-14',
    [`B${ROW.nextTime}`]: '14:00',
  });
  return name;
}

test('the menu builds in AuthMode.NONE and each item opens the right sidebar tab or the Help dialog', () => {
  const rt = createAddonRuntime(SRC);
  const items = rt.open('NONE');
  assert.deepEqual(items.map(i => i.functionName), ['showSidebar', 'createMeetingSheet', 'generateMinutesDialog', 'trackActionItemsDialog', 'emailMinutesDialog', 'calendarIntegrationDialog', 'showSettings', 'showHelp']);
  const tabs = { showSidebar: 'setup', generateMinutesDialog: 'generate', trackActionItemsDialog: 'actions', emailMinutesDialog: 'email', calendarIntegrationDialog: 'calendar', showSettings: 'settings' };
  for (const [fn, tab] of Object.entries(tabs)) {
    rt.call(fn);
    assert.equal(rt.lastUi().type, 'sidebar');
    assert.match(rt.lastUi().html, new RegExp(`data-initial-tab="${tab}"`), fn);
    assert.doesNotMatch(rt.lastUi().html, /fonts\.googleapis\.com|<\?/, 'no external fonts; templates evaluated');
  }
  rt.call('showHelp');
  assert.equal(rt.lastUi().type, 'modal');
  assert.match(rt.lastUi().html, /Create a meeting sheet[\s\S]*Email the minutes[\s\S]*Track action items/);
});

test('New Meeting Sheet adds a template sheet dated in the spreadsheet time zone and never touches other sheets', () => {
  const { rt } = runtime({ timeZone: 'Asia/Tokyo' });
  const before = rt.values('Sheet1');
  rt.call('createMeetingSheet');
  const today = todayIn('Asia/Tokyo');
  assert.deepEqual(rt.sheetNames(), ['Sheet1', `Meeting ${today}`]);
  assert.match(rt.state.toasts.pop().message, /Created the meeting sheet "Meeting \d{4}-\d\d-\d\d"/);
  assert.equal(rt.spreadsheet._activeSheet._name, `Meeting ${today}`, 'the new sheet is opened');
  assert.deepEqual(rt.values('Sheet1'), before, 'existing data is kept');
  const values = rt.values(`Meeting ${today}`);
  assert.deepEqual(values.map(r => r[0]).filter(v => /^[A-Z][a-z]+ [A-Z]/.test(v)), ['Meeting Information', 'Meeting Title:', 'Start Time:', 'End Time:', 'Meeting Type:', 'Agenda Items', 'Discussion Points', 'Decisions Made', 'Action Items', 'Next Meeting', 'Agenda Preview:']);
  assert.ok(isDate(values[ROW.date - 1][1]));
  assert.equal(rt.sheet(`Meeting ${today}`).getRange(`B${ROW.date}`).getDisplayValue(), today);
  assert.deepEqual(values[ROW.actions - 2], ['Task', 'Assigned To', 'Due Date', 'Priority', 'Status']);
  assert.equal(rt.callFromClient('setupMeetingTemplate').sheetName, `Meeting ${today} (2)`);
});

test('meeting sheets are listed, and other sheets are refused with a friendly message', () => {
  const { rt } = runtime();
  assert.deepEqual(rt.callFromClient('getMeetingSheets'), { sheets: [], active: '' });
  const first = sprintReview(rt);
  const second = newMeeting(rt);
  rt.select('Sheet1!A1');
  assert.deepEqual(rt.callFromClient('getMeetingSheets'), { sheets: [{ name: first, title: 'Sprint 42 review' }, { name: second, title: '' }], active: second });
  rt.select(`'${first}'!B2`);
  assert.equal(rt.callFromClient('getMeetingSheets').active, first, 'the active meeting sheet is preferred');
  assert.match(rt.callFromClient('parseMeetingData', 'Sheet1').error, /"Sheet1" is not a MeetScribe meeting sheet/);
  assert.match(rt.callFromClient('generateMeetingMinutes', 'Gone').error, /"Gone" no longer exists/);
  assert.match(rt.callFromClient('emailMeetingMinutes', { sheetName: 'Sheet1' }).error, /not a MeetScribe meeting sheet/);
});

test('parsing reads every section as displayed and returns plain data the sidebar can receive', () => {
  const { rt } = runtime();
  const name = sprintReview(rt);
  fill(rt, name, { A8: 'Facilitator:', B8: 'Dana', [`D${ROW.actions}`]: 'high', [`E${ROW.actions}`]: 'done', [`B${ROW.agenda + 2}`]: '' });
  const result = rt.callFromClient('parseMeetingData', name);
  assert.ok(result, 'no Date objects reach google.script.run');
  const data = result.data;
  assert.deepEqual(data.meetingInfo, { 'Meeting Title': 'Sprint 42 review', Date: '2026-11-30', 'Start Time': '14:00', 'End Time': '15:00', 'Location/Platform': 'Room 4 / Google Meet', 'Meeting Type': 'Regular', Facilitator: 'Dana' });
  assert.deepEqual(data.attendees, [{ name: 'Ann Lee', email: 'ann@example.com' }, { name: 'Bob Ray', email: 'bob@example.com' }, { name: 'Cy Park', email: '' }]);
  assert.deepEqual(data.agendaItems, [{ item: '1', topic: 'Demo of the new checkout', timeAllocated: '20 min', presenter: 'Ann' }, { item: '2', topic: 'Velocity', timeAllocated: '', presenter: '' }]);
  assert.deepEqual(data.discussionPoints, [{ topic: 'Checkout', keyPoints: 'Conversion up 4%', notes: 'Keep the A/B test running' }]);
  assert.deepEqual(data.decisions.map(d => d.decision), ['Ship checkout v2 on Monday', 'Pause the legacy API'], 'decisions without context are kept');
  assert.deepEqual(data.actionItems, [
    { task: 'Write release notes', assignedTo: 'Bob', dueDate: '2026-12-04', priority: 'High', status: 'Completed' },
    { task: '=SUM(cost)', assignedTo: '', dueDate: 'next week', priority: 'Medium', status: 'In Progress' },
  ]);
  assert.deepEqual(data.nextMeeting, { Date: '2026-12-14', Time: '14:00' });
});

test('the minutes document has a title, sections, lists, an action table and a footer in the spreadsheet time zone', () => {
  const { rt, docs } = runtime({ timeZone: 'Europe/Berlin' });
  const name = sprintReview(rt);
  rt.select('Sheet1!A1');
  const result = rt.callFromClient('generateMeetingMinutes', name);
  assert.equal(result.success, true, result.error);
  assert.equal(result.documentName, 'Meeting Minutes - Sprint 42 review - 2026-11-30');
  const doc = docs.docs[0];
  assert.equal(doc.closed, true);
  const outline = doc.elements.filter(e => e.heading).map(e => `${e.heading}:${e.text}`);
  assert.deepEqual(outline, [
    'TITLE:Meeting Minutes: Sprint 42 review',
    'SUBTITLE:2026-11-30 · 14:00 - 15:00 · Room 4 / Google Meet',
    'HEADING2:Meeting Information', 'HEADING2:Attendees', 'HEADING2:Agenda', 'HEADING2:Discussion Points', 'HEADING3:Checkout', 'HEADING2:Decisions Made', 'HEADING2:Action Items', 'HEADING2:Next Meeting',
  ]);
  const items = doc.elements.filter(e => e.kind === 'listItem');
  assert.deepEqual(items.map(e => [e.glyph, e.text]), [
    ['BULLET', 'Ann Lee (ann@example.com)'], ['BULLET', 'Bob Ray (bob@example.com)'], ['BULLET', 'Cy Park'],
    ['NUMBER', 'Demo of the new checkout (Presenter: Ann, Time: 20 min)'], ['NUMBER', 'Velocity'],
    ['NUMBER', 'Ship checkout v2 on Monday - Context: All tests pass'], ['NUMBER', 'Pause the legacy API'],
  ]);
  assert.deepEqual(items[5].bold, [[0, 25, true]], 'the decision itself is bold');
  const table = doc.elements.find(e => e.kind === 'table');
  assert.deepEqual(table.rows, [['Task', 'Assigned to', 'Due', 'Priority', 'Status'], ['Write release notes', 'Bob', '2026-12-04', 'High', 'Not Started'], ['=SUM(cost)', 'Unassigned', 'next week', 'Medium', 'In Progress']]);
  assert.equal(table.cellBackgrounds.length, 5);
  const label = doc.elements.find(e => e.text === 'Key points: Conversion up 4%');
  assert.deepEqual(label.bold, [[0, 10, true]]);
  const footer = doc.elements[doc.elements.length - 1];
  assert.match(footer.text, /^Generated by MeetScribe on \d{4}-\d\d-\d\d \d\d:\d\d \(Europe\/Berlin\)$/);
  assert.equal(footer.italic, true);
  assert.equal(rt.spreadsheet._activeSheet._name, 'Sheet1', 'creating the log sheet does not switch sheets');
  assert.deepEqual(rt.values('Meeting Log').slice(1).map(r => r[1]), ['Document Generated']);
  const overview = rt.callFromClient('getMeetingOverview', name);
  assert.equal(overview.lastDocument.name, result.documentName);
  assert.equal(overview.lastDocument.upToDate, true);

  // empty sections are left out
  const empty = newMeeting(rt);
  rt.callFromClient('generateMeetingMinutes', empty);
  assert.deepEqual(docs.docs[1].elements.filter(e => e.heading === 'HEADING2').map(e => e.text), ['Meeting Information']);
});

test('email: one message to all valid attendees with the PDF, filled placeholders, and the document reused until the sheet changes', () => {
  const { rt, docs } = runtime();
  const name = sprintReview(rt);
  const draft = rt.callFromClient('getEmailDraft', name);
  assert.equal(draft.subject, 'Meeting Minutes: Sprint 42 review - 2026-11-30');
  assert.deepEqual(draft.recipients.map(r => r.valid), [true, true, false]);
  const sent = rt.callFromClient('emailMeetingMinutes', { sheetName: name, subject: 'Minutes: {meetingTitle} ({meetingDate})', attachPdf: true, shareWithAttendees: true });
  assert.equal(sent.success, true, sent.error);
  assert.equal(rt.state.emails.length, 1, 'one email for everyone');
  const email = rt.state.emails[0];
  assert.deepEqual([email.service, email.to, email.subject, email.attachments], ['MailApp', 'ann@example.com,bob@example.com', 'Minutes: Sprint 42 review (2026-11-30)', 1]);
  assert.match(email.body, /minutes of "Sprint 42 review" held on 2026-11-30\.\nThey are attached as a PDF\.\nYou can also open them in Google Docs: https:\/\/docs\.google\.com\/document\/d\/doc-1\/edit/);
  assert.match(email.body, /Decisions:\n1\. Ship checkout v2 on Monday\n2\. Pause the legacy API/);
  assert.match(email.body, /Action items:\n1\. Write release notes - Bob \(due 2026-12-04\)\n2\. =SUM\(cost\) - unassigned \(due next week\)/);
  assert.match(email.body, /Next meeting: 2026-12-14 at 14:00/);
  assert.deepEqual(docs.docs[0].viewers, ['ann@example.com', 'bob@example.com']);
  assert.equal(rt.callFromClient('getMeetingOverview', name).lastEmail.count, 2);

  rt.callFromClient('emailMeetingMinutes', { sheetName: name, body: 'See {documentUrl}', attachPdf: false, shareWithAttendees: true });
  assert.equal(docs.docs.length, 1, 'unchanged meeting: the same document is sent');
  assert.equal(rt.state.emails[1].body, 'See https://docs.google.com/document/d/doc-1/edit');
  assert.equal(rt.state.emails[1].attachments, 0);
  fill(rt, name, { [`B${ROW.location}`]: 'Room 5' });
  const resent = rt.callFromClient('emailMeetingMinutes', { sheetName: name });
  assert.match(resent.message, /newly generated document/);
  assert.equal(docs.docs.length, 2);
  assert.match(rt.state.emails[2].subject, /^Meeting Minutes: Sprint 42 review - 2026-11-30$/, 'the default subject comes from Settings');
});

test('email explains what is wrong and sends nothing', () => {
  const { rt } = runtime({ mailQuota: 1 });
  const name = sprintReview(rt);
  const error = config => rt.callFromClient('emailMeetingMinutes', { sheetName: name, ...config }).error;
  assert.match(error({}), /can send email to 1 more recipient\(s\) today, and this meeting has 2/);
  assert.match(error({ attachPdf: false, shareWithAttendees: false }), /Attach the PDF or share the document/);
  fill(rt, name, { [`B${ROW.attendees + 2}`]: 'cy at example' });
  assert.match(error({}), /not valid: cy at example\. Correct them/);
  const empty = newMeeting(rt);
  assert.match(rt.callFromClient('emailMeetingMinutes', { sheetName: empty }).error, /No attendee has an email address/);
  assert.equal(rt.state.emails.length, 0);
});

test('action items are extracted once with readable IDs and real dates; re-extracting keeps their status', () => {
  const { rt } = runtime();
  rt.setValues('Action Items', [['ID', 'Task', 'Assigned To', 'Due Date', 'Priority', 'Status', 'Created Date', 'Meeting', 'Meeting Date'], ['AI_1700000000000_ab1cd', 'Old task from 1.0.0', 'Zoe', '', 'Low', 'Completed', '', 'Kickoff', '']]);
  rt.select('Sheet1!A1');
  const name = sprintReview(rt);
  const first = rt.callFromClient('extractActionItems', name);
  assert.equal(first.message, '2 action items added to the "Action Items" sheet.');
  const tracker = rt.values('Action Items');
  assert.deepEqual(tracker.slice(2).map(r => r.slice(0, 3).concat(r[4], r[5], r[7])), [
    ['AI-0001', 'Write release notes', 'Bob', 'High', 'Not Started', 'Sprint 42 review'],
    ['AI-0002', '=SUM(cost)', '', 'Medium', 'In Progress', 'Sprint 42 review'],
  ]);
  assert.ok(isDate(tracker[2][3]) && tracker[3][3] === 'next week', 'real dates stay dates, text stays text');
  assert.ok(isDate(tracker[2][6]) && isDate(tracker[2][8]), 'created and meeting dates are dates');
  assert.deepEqual(rt.formulas('Action Items'), [], 'task text is never a formula');

  assert.equal(rt.callFromClient('updateActionItemStatus', 'AI-0001', 'In Progress').message, '"Write release notes" is now In Progress.');
  fill(rt, name, { [`A${ROW.actions + 2}`]: 'Book the retro room' });
  const second = rt.callFromClient('extractActionItems', name);
  assert.equal(second.message, '1 action item added to the "Action Items" sheet; 2 already tracked.');
  const after = rt.values('Action Items');
  assert.equal(after.length, 5);
  assert.equal(after[2][5], 'In Progress', 'the status set in the tracker is kept');
  assert.equal(after[4][0], 'AI-0003');
  assert.match(rt.callFromClient('updateActionItemStatus', 'AI-0001', 'Finished').error, /Choose a status/);
  assert.match(rt.callFromClient('updateActionItemStatus', 'AI-9999', 'Completed').error, /AI-9999 was not found/);
  const none = newMeeting(rt);
  assert.match(rt.callFromClient('extractActionItems', none).message, /No action items found/);
});

test('the action item summary counts statuses, finds overdue items in the spreadsheet time zone and lists open items first', () => {
  const { rt } = runtime({ timeZone: 'Pacific/Auckland' });
  assert.deepEqual(rt.callFromClient('getActionItemsSummary').items, []);
  assert.ok(!rt.sheetNames().includes('Action Items'), 'reading the summary creates nothing');
  const today = todayIn('Pacific/Auckland');
  const day = offset => { const [y, m, d] = plusDays(today, offset).split('-').map(Number); return rt.env.zonedDate(y, m, d, 0, 0, 0); };
  rt.setValues('Action Items', [
    ['ID', 'Task', 'Assigned To', 'Due Date', 'Priority', 'Status', 'Created Date', 'Meeting', 'Meeting Date'],
    ['AI-0001', 'Due today', 'Ann', day(0), 'High', 'Not Started', '', 'Weekly', ''],
    ['AI-0002', 'Late', 'Bob', day(-1), 'Medium', 'In Progress', '', 'Weekly', ''],
    ['AI-0003', 'Late but done', 'Bob', day(-5), 'Low', 'Completed', '', 'Weekly', ''],
    ['AI-0004', 'No date <b>bold</b>', '', 'soon', 'Medium', 'not started', '', 'Weekly', ''],
    ['AI-0005', 'Next week', 'Ann', day(7), 'High', 'Not Started', '', 'Weekly', ''],
  ]);
  const result = rt.callFromClient('getActionItemsSummary');
  assert.ok(result, 'serializable');
  assert.deepEqual(result.summary, { total: 5, notStarted: 3, inProgress: 1, completed: 1, overdue: 1, byPriority: { High: 2, Medium: 2, Low: 1 }, byAssignee: { Ann: 2, Bob: 2, Unassigned: 1 } });
  assert.deepEqual(result.items.map(i => [i.task, i.overdue]), [['Late', true], ['Due today', false], ['Next week', false], ['No date <b>bold</b>', false]]);
});

test('calendar: lists a day\'s events in the spreadsheet time zone and imports one into the meeting sheet', () => {
  const { rt } = runtime({ timeZone: 'America/Los_Angeles' });
  const guests = [{ email: 'ann@example.com', name: 'Ann Lee' }, { email: 'dana.smith@example.com' }, { email: 'room-4@resource.calendar.google.com', name: 'Room 4' }];
  for (let i = 1; i <= 6; i++) guests.push({ email: `guest${i}@example.com`, name: `Guest ${i}` });
  rt.context.CalendarApp = fakeCalendarApp(rt, [
    { id: 'sync@google.com', title: 'Weekly sync', start: new Date('2026-12-03T17:00:00Z'), end: new Date('2026-12-03T17:30:00Z'), location: 'Meet', description: '<p>Notes</p><p>Agenda:</p><ul><li>Status</li><li>Risks &amp; issues</li><li>Hiring</li></ul>', guests },
    { id: 'sync@google.com', title: 'Weekly sync', start: new Date('2026-12-10T17:00:00Z'), end: new Date('2026-12-10T17:30:00Z'), guests: [] },
    { id: 'late@google.com', title: 'Evening call', start: new Date('2026-12-04T06:30:00Z'), end: new Date('2026-12-04T07:00:00Z'), description: 'Agenda: Budget, Roadmap' },
  ]);
  const day = rt.callFromClient('getCalendarEvents', '2026-12-03');
  assert.equal(day.date, '2026-12-03');
  assert.deepEqual(day.events.map(e => [e.title, e.start, e.end, e.guests]), [['Weekly sync', '09:00', '09:30', 8], ['Evening call', '22:30', '23:00', 0]], 'a 22:30 call on Dec 3 in Los Angeles is Dec 4 in UTC');
  assert.match(rt.callFromClient('getCalendarEvents', '2026-02-30').error, /not a valid date/);
  assert.match(rt.callFromClient('getCalendarEvents', '03/12/2026').error, /YYYY-MM-DD/);

  const name = sprintReview(rt);
  const imported = rt.callFromClient('importCalendarEvent', name, 'sync@google.com', '2026-12-03', day.events[0].startMillis);
  assert.equal(imported.success, true, imported.error);
  assert.match(imported.message, /7 attendees and 3 agenda items added/);
  const data = rt.callFromClient('parseMeetingData', name).data;
  assert.equal(data.meetingInfo['Meeting Title'], 'Weekly sync');
  assert.equal(data.meetingInfo.Date, '2026-12-03');
  assert.deepEqual([data.meetingInfo['Start Time'], data.meetingInfo['End Time'], data.meetingInfo['Location/Platform']], ['09:00', '09:30', 'Meet']);
  assert.deepEqual(data.attendees.map(a => a.name), ['Ann Lee', 'Bob Ray', 'Cy Park', 'Dana Smith', 'Guest 1', 'Guest 2', 'Guest 3', 'Guest 4', 'Guest 5', 'Guest 6']);
  assert.deepEqual(data.agendaItems.map(a => `${a.item}. ${a.topic}`), ['1. Demo of the new checkout', '2. Velocity', '3. Status', '4. Risks & issues', '5. Hiring']);
  assert.equal(data.decisions.length, 2, 'later sections are intact after rows were inserted');
  assert.equal(data.actionItems.length, 2);

  const other = newMeeting(rt);
  rt.callFromClient('importCalendarEvent', other, 'late@google.com', '2026-12-03', 0);
  assert.deepEqual(rt.callFromClient('parseMeetingData', other).data.agendaItems.map(a => a.topic), ['Budget', 'Roadmap']);
  assert.match(rt.callFromClient('importCalendarEvent', other, 'missing@google.com', '2026-12-03', 0).error, /no longer on your calendar/);
});

test('settings: defaults, validation, values left by version 1.0.0, and their effect on email', () => {
  const { rt } = runtime();
  assert.deepEqual(rt.callFromClient('getMeetScribeSettings'), { defaultEmailSubject: 'Meeting Minutes: {meetingTitle} - {meetingDate}', autoEmailMinutes: false, attachPdf: true, shareWithAttendees: false });
  rt.state.properties.document.set('MS_settings', JSON.stringify({ autoEmailMinutes: true, defaultEmailSubject: 'Notes {meetingTitle}', documentTemplate: 'minimal', timezone: 'UTC', calendarIntegration: false }));
  assert.deepEqual(rt.callFromClient('getMeetScribeSettings'), { defaultEmailSubject: 'Notes {meetingTitle}', autoEmailMinutes: true, attachPdf: true, shareWithAttendees: false });
  const error = settings => rt.callFromClient('saveMeetScribeSettings', { defaultEmailSubject: 'Minutes', attachPdf: true, ...settings }).error;
  assert.match(error({ defaultEmailSubject: '  ' }), /Enter a default email subject/);
  assert.match(error({ defaultEmailSubject: 'x'.repeat(201) }), /at most 200 characters/);
  assert.match(error({ attachPdf: false, shareWithAttendees: false }), /attach the PDF, share the document, or both/);
  const saved = rt.callFromClient('saveMeetScribeSettings', { defaultEmailSubject: ' Minutes of {meetingTitle} ', attachPdf: false, shareWithAttendees: true, autoEmailMinutes: true });
  assert.deepEqual(saved.settings, { defaultEmailSubject: 'Minutes of {meetingTitle}', autoEmailMinutes: true, attachPdf: false, shareWithAttendees: true });
  const name = sprintReview(rt);
  const draft = rt.callFromClient('getEmailDraft', name);
  assert.deepEqual([draft.subject, draft.attachPdf, draft.shareWithAttendees], ['Minutes of Sprint 42 review', false, true]);
  rt.callFromClient('emailMeetingMinutes', { sheetName: name });
  assert.equal(rt.state.emails[0].attachments, 0, 'the saved default (share, no PDF) is used');
  assert.equal(rt.callFromClient('resetMeetScribeSettings').settings.attachPdf, true);
  assert.ok(!rt.state.properties.document.has('MS_settings'));
});

test('every sidebar call returns plain data that google.script.run can deliver', () => {
  const { rt } = runtime();
  rt.context.CalendarApp = fakeCalendarApp(rt, [{ id: 'e@google.com', title: 'Standup', start: new Date('2026-12-03T14:00:00Z'), end: new Date('2026-12-03T14:15:00Z'), guests: [{ email: 'eve@example.com' }] }]);
  const name = sprintReview(rt);
  const calls = [
    ['getMeetingSheets'], ['parseMeetingData', name], ['getMeetingOverview', name], ['generateMeetingMinutes', name], ['shareMinutesWithAttendees', name],
    ['getEmailDraft', name], ['emailMeetingMinutes', { sheetName: name }], ['extractActionItems', name], ['getActionItemsSummary'],
    ['updateActionItemStatus', 'AI-0001', 'Completed'], ['getCalendarEvents', '2026-12-03'], ['getMeetScribeSettings'], ['getMeetingOverview', name],
  ];
  for (const [fn, ...args] of calls) {
    const result = rt.callFromClient(fn, ...args);
    assert.ok(result !== null && result !== undefined, `${fn} returned something`);
    assert.notEqual(result.success, false, `${fn}: ${result.error}`);
  }
  assert.deepEqual(rt.state.clientProblems, []);
  const overview = rt.callFromClient('getMeetingOverview', name);
  assert.match(overview.lastDocument.generatedAt, /^\d{4}-\d\d-\d\d \d\d:\d\d$/);
  assert.match(overview.lastEmail.sentAt, /^\d{4}-\d\d-\d\d \d\d:\d\d$/);
});
