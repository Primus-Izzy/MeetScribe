/**
 * MeetScribe - Google Sheets Meeting Minutes Generator Add-on
 * Author: Isreal Oyarinde
 *
 * A comprehensive meeting minutes system that allows users to:
 * - Capture structured meeting data in Google Sheets
 * - Generate professional meeting minutes documents in Google Docs
 * - Track action items and follow-ups
 * - Automatically distribute minutes to attendees via email
 * - Integrate with Google Calendar for meeting details
 */

/** Sections of a meeting sheet, in template order. `columns` is the header row of the section's table. */
const MS_SECTIONS = [
  { key: 'info', title: 'Meeting Information', color: '#4285f4', width: 2, columns: null },
  { key: 'attendees', title: 'Attendees', color: '#34a853', width: 2, columns: ['Name', 'Email'] },
  { key: 'agenda', title: 'Agenda Items', color: '#ff9800', width: 4, columns: ['Item #', 'Topic', 'Time Allocated', 'Presenter'] },
  { key: 'discussion', title: 'Discussion Points', color: '#9c27b0', width: 3, columns: ['Topic', 'Key Points', 'Notes'] },
  { key: 'decisions', title: 'Decisions Made', color: '#f44336', width: 3, columns: ['Decision', 'Context', 'Impact'] },
  { key: 'actions', title: 'Action Items', color: '#607d8b', width: 5, columns: ['Task', 'Assigned To', 'Due Date', 'Priority', 'Status'] },
  { key: 'next', title: 'Next Meeting', color: '#795548', width: 2, columns: null },
];
const MS_TEMPLATE_WIDTH = 5;
const MS_ACTION_SHEET = 'Action Items';
const MS_ACTION_HEADERS = ['ID', 'Task', 'Assigned To', 'Due Date', 'Priority', 'Status', 'Created Date', 'Meeting', 'Meeting Date'];
const MS_LOG_SHEET = 'Meeting Log';
const MS_LOG_HEADERS = ['Timestamp', 'Action', 'Description'];
const MS_PRIORITIES = ['High', 'Medium', 'Low'];
const MS_STATUSES = ['Not Started', 'In Progress', 'Completed'];
const MS_MEETING_TYPES = ['Regular', 'Planning', 'Review', 'Other'];
const MS_SETTINGS_KEY = 'MS_settings';
const MS_DEFAULT_SETTINGS = {
  defaultEmailSubject: 'Meeting Minutes: {meetingTitle} - {meetingDate}',
  autoEmailMinutes: false,
  attachPdf: true,
  shareWithAttendees: false,
};
const MS_EMAIL_RE = /^[^\s@,;<>"]+@[^\s@,;<>"]+\.[^\s@,;<>"]+$/;

function onInstall(e) {
  onOpen(e);
}

function onOpen(e) {
  const ui = SpreadsheetApp.getUi();
  ui.createAddonMenu()
    .addItem('📊 Open Dashboard', 'showSidebar')
    .addItem('🗒️ New Meeting Sheet', 'createMeetingSheet')
    .addSeparator()
    .addItem('📝 Generate Minutes', 'generateMinutesDialog')
    .addItem('✅ Track Action Items', 'trackActionItemsDialog')
    .addItem('📧 Email Minutes', 'emailMinutesDialog')
    .addSeparator()
    .addItem('📅 Calendar Integration', 'calendarIntegrationDialog')
    .addItem('⚙️ Settings', 'showSettings')
    .addItem('❓ Help', 'showHelp')
    .addToUi();
}

function showSidebar() {
  openSidebarOnTab_('setup');
}

function generateMinutesDialog() {
  openSidebarOnTab_('generate');
}

function trackActionItemsDialog() {
  openSidebarOnTab_('actions');
}

function emailMinutesDialog() {
  openSidebarOnTab_('email');
}

function calendarIntegrationDialog() {
  openSidebarOnTab_('calendar');
}

function showSettings() {
  openSidebarOnTab_('settings');
}

function openSidebarOnTab_(tab) {
  const template = HtmlService.createTemplateFromFile('Sidebar');
  template.initialTab = tab;
  SpreadsheetApp.getUi().showSidebar(template.evaluate().setTitle('MeetScribe'));
}

function showHelp() {
  const html = HtmlService.createTemplateFromFile('Help').evaluate().setWidth(560).setHeight(600);
  SpreadsheetApp.getUi().showModalDialog(html, 'MeetScribe Help');
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/** Menu: adds a new meeting sheet from the template and opens it. */
function createMeetingSheet() {
  const result = setupMeetingTemplate();
  if (result.success) {
    SpreadsheetApp.getActiveSpreadsheet().toast(result.message, 'MeetScribe');
  } else {
    const ui = SpreadsheetApp.getUi();
    ui.alert('MeetScribe', result.error, ui.ButtonSet.OK);
  }
}

// ---------------------------------------------------------------------------
// Meeting sheets
// ---------------------------------------------------------------------------

/**
 * Set up the meeting minutes template in a new sheet (existing sheets are never changed).
 */
function setupMeetingTemplate() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const timeZone = ss.getSpreadsheetTimeZone();
    const today = Utilities.formatDate(new Date(), timeZone, 'yyyy-MM-dd');
    let name = 'Meeting ' + today;
    for (let n = 2; ss.getSheetByName(name); n++) name = 'Meeting ' + today + ' (' + n + ')';
    const sheet = ss.insertSheet(name); // becomes the active sheet, ready to fill in
    writeTemplate_(sheet, Utilities.parseDate(today, timeZone, 'yyyy-MM-dd'));
    return { success: true, sheetName: name, message: 'Created the meeting sheet "' + name + '". Fill it in, then generate the minutes.' };
  } catch (error) {
    console.error('Error setting up meeting template:', error);
    return { success: false, error: 'Could not create the meeting sheet: ' + error.message };
  }
}

function writeTemplate_(sheet, meetingDate) {
  const blank = n => Array.from({ length: n }, () => []);
  const rows = [].concat(
    [['Meeting Information'], ['Meeting Title:', ''], ['Date:', meetingDate], ['Start Time:', ''], ['End Time:', ''], ['Location/Platform:', ''], ['Meeting Type:', 'Regular'], []],
    [['Attendees'], ['Name', 'Email']], blank(5), [[]],
    [['Agenda Items'], ['Item #', 'Topic', 'Time Allocated', 'Presenter'], [1], [2], [3], []],
    [['Discussion Points'], ['Topic', 'Key Points', 'Notes']], blank(4), [[]],
    [['Decisions Made'], ['Decision', 'Context', 'Impact']], blank(3), [[]],
    [['Action Items'], ['Task', 'Assigned To', 'Due Date', 'Priority', 'Status']],
    Array.from({ length: 4 }, () => ['', '', '', 'Medium', 'Not Started']), [[]],
    [['Next Meeting'], ['Date:', ''], ['Time:', ''], ['Agenda Preview:', '']]
  ).map(row => Array.from({ length: MS_TEMPLATE_WIDTH }, (_, i) => (row[i] === undefined ? '' : row[i])));
  sheet.getRange(1, 1, rows.length, MS_TEMPLATE_WIDTH).setValues(rows);

  const sections = findSections_(rows.map(row => row.map(String)));
  const list = values => SpreadsheetApp.newDataValidation().requireValueInList(values, true).setAllowInvalid(true).build();
  MS_SECTIONS.forEach(section => {
    const at = sections[section.key];
    sheet.getRange(at.header + 1, 1, 1, section.width).merge().setBackground(section.color).setFontColor('#ffffff').setFontWeight('bold');
    if (section.columns) sheet.getRange(at.header + 2, 1, 1, section.columns.length).setFontWeight('bold').setBackground('#f1f3f4');
    else sheet.getRange(at.header + 2, 1, at.end - at.header, 1).setFontWeight('bold');
  });
  const info = sections.info.header + 1;
  sheet.getRange(info + 2, 2).setNumberFormat('yyyy-mm-dd');
  sheet.getRange(info + 3, 2, 2, 1).setNumberFormat('hh:mm');
  sheet.getRange(info + 6, 2).setDataValidation(list(MS_MEETING_TYPES));
  const actions = sections.actions.header + 3; // first action row
  const actionRows = sections.actions.end - sections.actions.header - 2;
  sheet.getRange(actions, 3, actionRows, 1).setNumberFormat('yyyy-mm-dd')
    .setDataValidation(SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(true).build());
  sheet.getRange(actions, 4, actionRows, 1).setDataValidation(list(MS_PRIORITIES));
  sheet.getRange(actions, 5, actionRows, 1).setDataValidation(list(MS_STATUSES));
  const next = sections.next.header + 1;
  sheet.getRange(next + 1, 2).setNumberFormat('yyyy-mm-dd');
  sheet.getRange(next + 2, 2).setNumberFormat('hh:mm');
  [180, 240, 170, 140, 120].forEach((width, i) => sheet.setColumnWidth(i + 1, width));
}

/** Meeting sheets in this spreadsheet, and the one the sidebar should start with. */
function getMeetingSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets().map(sheet => ({ sheet: sheet, head: sheetHead_(sheet) })).filter(s => s.head.isMeeting);
  const activeName = ss.getActiveSheet().getName();
  const list = sheets.map(s => ({ name: s.sheet.getName(), title: s.head.title }));
  const active = list.some(s => s.name === activeName) ? activeName : list.length ? list[list.length - 1].name : '';
  return { sheets: list, active: active };
}

/**
 * Parse meeting data from a meeting sheet (the active sheet when no name is given).
 */
function parseMeetingData(sheetName) {
  try {
    const sheet = getMeetingSheet_(sheetName);
    return { success: true, sheetName: sheet.getName(), data: readMeeting_(sheet).data };
  } catch (error) {
    return { success: false, error: error.message };
  }
}

/** Everything the sidebar shows about one meeting: its data, the last document and the last email. */
function getMeetingOverview(sheetName) {
  try {
    const sheet = getMeetingSheet_(sheetName);
    const meeting = readMeeting_(sheet).data;
    const timeZone = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
    const doc = storedJson_('MS_DOC_' + sheet.getSheetId());
    const mail = storedJson_('MS_MAIL_' + sheet.getSheetId());
    return {
      success: true,
      sheetName: sheet.getName(),
      data: meeting,
      recipients: recipients_(meeting.attendees),
      lastDocument: doc ? { name: doc.name, url: doc.url, generatedAt: formatStamp_(doc.generatedAt, timeZone), upToDate: doc.hash === meetingHash_(meeting) } : null,
      lastEmail: mail ? { sentAt: formatStamp_(mail.sentAt, timeZone), count: mail.count } : null,
    };
  } catch (error) {
    return { success: false, error: error.message };
  }
}

function getMeetingSheet_(sheetName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const name = sheetName === undefined || sheetName === null ? '' : String(sheetName);
  const sheet = name ? ss.getSheetByName(name) : ss.getActiveSheet();
  if (!sheet) throw new Error('The sheet "' + name + '" no longer exists. Choose another meeting sheet.');
  if (!sheetHead_(sheet).isMeeting) {
    throw new Error('"' + sheet.getName() + '" is not a MeetScribe meeting sheet. Create one with "New Meeting Sheet" (Setup tab or the MeetScribe menu).');
  }
  return sheet;
}

/** Whether a sheet is a meeting sheet (has the "Meeting Information" section), and its title. */
function sheetHead_(sheet) {
  const rows = Math.min(Math.max(sheet.getLastRow(), 1), 60);
  const values = sheet.getRange(1, 1, rows, 2).getDisplayValues();
  const head = { isMeeting: false, title: '' };
  values.forEach(row => {
    const label = row[0].trim();
    if (label === 'Meeting Information') head.isMeeting = true;
    if (head.isMeeting && !head.title && label === 'Meeting Title:') head.title = row[1].trim();
  });
  return head;
}

/** Row ranges (0-based, header row and last row) of each section found in column A. */
function findSections_(displayRows) {
  const byTitle = {};
  MS_SECTIONS.forEach(s => (byTitle[s.title] = s.key));
  const found = {};
  let current = null;
  displayRows.forEach((row, i) => {
    const key = byTitle[String(row[0]).trim()];
    if (key && !found[key]) {
      if (current) found[current].end = i - 1;
      found[key] = { header: i, end: displayRows.length - 1 };
      current = key;
    }
  });
  return found;
}

/** Reads a meeting sheet: text as displayed (dates in the sheet's format) plus the raw dates. */
function readMeeting_(sheet) {
  const data = { meetingInfo: {}, attendees: [], agendaItems: [], discussionPoints: [], decisions: [], actionItems: [], nextMeeting: {} };
  const extra = { meetingDate: null, dueDates: [] };
  const lastRow = sheet.getLastRow();
  if (lastRow < 1) return { data: data, extra: extra };
  const range = sheet.getRange(1, 1, lastRow, MS_TEMPLATE_WIDTH);
  const display = range.getDisplayValues().map(row => row.map(cell => String(cell).trim()));
  const raw = range.getValues();
  const sections = findSections_(display);
  const isHeader = (row, columns) => columns && row[0] === columns[0] && row[1] === columns[1];
  MS_SECTIONS.forEach(section => {
    const at = sections[section.key];
    if (!at) return;
    for (let i = at.header + 1; i <= at.end; i++) {
      const row = display[i];
      if (!row.some(Boolean) || isHeader(row, section.columns)) continue;
      if (section.key === 'info' || section.key === 'next') {
        if (!/:$/.test(row[0]) || !row[1]) continue;
        const key = row[0].replace(/:$/, '').trim();
        (section.key === 'info' ? data.meetingInfo : data.nextMeeting)[key] = row[1];
        if (section.key === 'info' && key === 'Date' && isDate_(raw[i][1])) extra.meetingDate = raw[i][1];
      } else if (section.key === 'attendees') {
        if (row[0] || row[1]) data.attendees.push({ name: row[0] || row[1], email: row[1] });
      } else if (section.key === 'agenda') {
        if (row[1]) data.agendaItems.push({ item: row[0] || String(data.agendaItems.length + 1), topic: row[1], timeAllocated: row[2], presenter: row[3] });
      } else if (section.key === 'discussion') {
        if (row[0] || row[1]) data.discussionPoints.push({ topic: row[0], keyPoints: row[1], notes: row[2] });
      } else if (section.key === 'decisions') {
        if (row[0]) data.decisions.push({ decision: row[0], context: row[1], impact: row[2] });
      } else if (section.key === 'actions') {
        if (!row[0]) continue;
        data.actionItems.push({
          task: row[0],
          assignedTo: row[1],
          dueDate: row[2],
          priority: normalizeChoice_(row[3], MS_PRIORITIES) || 'Medium',
          status: normalizeChoice_(row[4], MS_STATUSES) || 'Not Started',
        });
        extra.dueDates.push(isDate_(raw[i][2]) ? raw[i][2] : null);
      }
    }
  });
  return { data: data, extra: extra };
}

// ---------------------------------------------------------------------------
// Minutes document
// ---------------------------------------------------------------------------

/**
 * Generate meeting minutes document
 */
function generateMeetingMinutes(sheetName) {
  try {
    const sheet = getMeetingSheet_(sheetName);
    const doc = createMinutesDocument_(sheet, readMeeting_(sheet).data);
    return {
      success: true,
      documentId: doc.id,
      documentUrl: doc.url,
      documentName: doc.name,
      message: 'Meeting minutes document "' + doc.name + '" created in your Google Drive.',
    };
  } catch (error) {
    console.error('Error generating meeting minutes:', error);
    return { success: false, error: 'Could not create the minutes: ' + error.message };
  }
}

function createMinutesDocument_(sheet, meeting) {
  const info = meeting.meetingInfo;
  const timeZone = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  const title = info['Meeting Title'] || sheet.getName();
  const date = info['Date'] || Utilities.formatDate(new Date(), timeZone, 'yyyy-MM-dd');
  const doc = DocumentApp.create('Meeting Minutes - ' + title + ' - ' + date);
  const result = { id: doc.getId(), url: doc.getUrl(), name: doc.getName() };
  const body = doc.getBody();
  body.clear();

  const paragraphs = body.getParagraphs();
  const heading = paragraphs.length ? paragraphs[0] : body.appendParagraph('');
  heading.setText('Meeting Minutes: ' + title);
  heading.setHeading(DocumentApp.ParagraphHeading.TITLE);
  const time = [info['Start Time'], info['End Time']].filter(Boolean).join(' - ');
  body.appendParagraph([date, time, info['Location/Platform']].filter(Boolean).join(' · ')).setHeading(DocumentApp.ParagraphHeading.SUBTITLE);

  const section = text => body.appendParagraph(text).setHeading(DocumentApp.ParagraphHeading.HEADING2);
  const labelled = (label, value) => {
    const paragraph = body.appendParagraph(label + ': ' + value);
    paragraph.editAsText().setBold(0, label.length, true);
    return paragraph;
  };
  const listItem = (text, numbered) => {
    const item = body.appendListItem(text);
    item.setGlyphType(numbered ? DocumentApp.GlyphType.NUMBER : DocumentApp.GlyphType.BULLET);
    return item;
  };

  const infoKeys = Object.keys(info).filter(key => key !== 'Meeting Title');
  if (infoKeys.length) {
    section('Meeting Information');
    infoKeys.forEach(key => labelled(key, info[key]));
  }
  if (meeting.attendees.length) {
    section('Attendees');
    meeting.attendees.forEach(a => listItem(a.email && a.email !== a.name ? a.name + ' (' + a.email + ')' : a.name, false));
  }
  if (meeting.agendaItems.length) {
    section('Agenda');
    meeting.agendaItems.forEach(item => {
      const details = [item.presenter ? 'Presenter: ' + item.presenter : '', item.timeAllocated ? 'Time: ' + item.timeAllocated : ''].filter(Boolean);
      listItem(item.topic + (details.length ? ' (' + details.join(', ') + ')' : ''), true);
    });
  }
  if (meeting.discussionPoints.length) {
    section('Discussion Points');
    meeting.discussionPoints.forEach(point => {
      if (point.topic) body.appendParagraph(point.topic).setHeading(DocumentApp.ParagraphHeading.HEADING3);
      if (point.keyPoints) labelled('Key points', point.keyPoints);
      if (point.notes) labelled('Notes', point.notes);
    });
  }
  if (meeting.decisions.length) {
    section('Decisions Made');
    meeting.decisions.forEach(decision => {
      const details = [decision.context ? 'Context: ' + decision.context : '', decision.impact ? 'Impact: ' + decision.impact : ''].filter(Boolean);
      const item = listItem(decision.decision + (details.length ? ' - ' + details.join('; ') : ''), true);
      item.editAsText().setBold(0, decision.decision.length - 1, true);
    });
  }
  if (meeting.actionItems.length) {
    section('Action Items');
    const table = body.appendTable([['Task', 'Assigned to', 'Due', 'Priority', 'Status']].concat(
      meeting.actionItems.map(a => [a.task, a.assignedTo || 'Unassigned', a.dueDate || '-', a.priority, a.status])
    ));
    table.setBorderColor('#dadce0');
    for (let c = 0; c < 5; c++) {
      const cell = table.getCell(0, c);
      cell.setBackgroundColor('#f1f3f4');
      cell.editAsText().setBold(true);
    }
  }
  const nextKeys = Object.keys(meeting.nextMeeting);
  if (nextKeys.length) {
    section('Next Meeting');
    nextKeys.forEach(key => labelled(key, meeting.nextMeeting[key]));
  }
  const footer = body.appendParagraph('Generated by MeetScribe on ' + Utilities.formatDate(new Date(), timeZone, 'yyyy-MM-dd HH:mm') + ' (' + timeZone + ')');
  footer.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  footer.editAsText().setItalic(true).setForegroundColor('#666666').setFontSize(9);
  doc.saveAndClose();

  PropertiesService.getDocumentProperties().setProperty('MS_DOC_' + sheet.getSheetId(), JSON.stringify({
    id: result.id, url: result.url, name: result.name, generatedAt: new Date().toISOString(), hash: meetingHash_(meeting),
  }));
  logMeetingAction_('Document Generated', 'Meeting minutes document created: ' + result.name);
  return result;
}

/** The minutes document of a meeting: the last one generated while it is up to date, else a new one. */
function currentMinutesDocument_(sheet, meeting) {
  const saved = storedJson_('MS_DOC_' + sheet.getSheetId());
  if (saved && saved.hash === meetingHash_(meeting)) {
    try {
      DocumentApp.openById(saved.id);
      return { id: saved.id, url: saved.url, name: saved.name, reused: true };
    } catch (e) {
      // deleted or no longer accessible: create a new one
    }
  }
  return createMinutesDocument_(sheet, meeting);
}

/** Gives the attendees view access to the minutes document. */
function shareMinutesWithAttendees(sheetName) {
  try {
    const sheet = getMeetingSheet_(sheetName);
    const meeting = readMeeting_(sheet).data;
    const emails = validRecipients_(meeting.attendees);
    const doc = currentMinutesDocument_(sheet, meeting);
    DocumentApp.openById(doc.id).addViewers(emails);
    logMeetingAction_('Minutes Shared', 'View access given to ' + emails.length + ' attendee(s): ' + doc.name);
    return { success: true, documentUrl: doc.url, message: 'The ' + emails.length + ' attendee' + (emails.length === 1 ? '' : 's') + ' can now view "' + doc.name + '".' };
  } catch (error) {
    return { success: false, error: error.message };
  }
}

// ---------------------------------------------------------------------------
// Email
// ---------------------------------------------------------------------------

/** Subject, recipients and options the Email tab starts with. */
function getEmailDraft(sheetName) {
  try {
    const sheet = getMeetingSheet_(sheetName);
    const meeting = readMeeting_(sheet).data;
    const settings = getMeetScribeSettings();
    return {
      success: true,
      subject: fillPlaceholders_(settings.defaultEmailSubject, meeting, null),
      recipients: recipients_(meeting.attendees),
      attachPdf: settings.attachPdf,
      shareWithAttendees: settings.shareWithAttendees,
    };
  } catch (error) {
    return { success: false, error: error.message };
  }
}

/**
 * Email meeting minutes to attendees: one email to every attendee with a valid address, with the
 * minutes attached as a PDF and/or shared with them in Google Docs.
 */
function emailMeetingMinutes(config) {
  try {
    config = config || {};
    const sheet = getMeetingSheet_(config.sheetName);
    const meeting = readMeeting_(sheet).data;
    const settings = getMeetScribeSettings();
    const emails = validRecipients_(meeting.attendees);
    const attachPdf = config.attachPdf === undefined ? settings.attachPdf : config.attachPdf === true;
    const share = config.shareWithAttendees === undefined ? settings.shareWithAttendees : config.shareWithAttendees === true;
    if (!attachPdf && !share) return { success: false, error: 'Attach the PDF or share the document with the attendees, otherwise they cannot read the minutes.' };
    const quota = MailApp.getRemainingDailyQuota();
    if (quota < emails.length) {
      return { success: false, error: 'Your Google account can send email to ' + quota + ' more recipient(s) today, and this meeting has ' + emails.length + '. Try again tomorrow.' };
    }
    const doc = currentMinutesDocument_(sheet, meeting);
    const subjectTemplate = String(config.subject || '').trim() || settings.defaultEmailSubject;
    const bodyTemplate = String(config.body || '').trim();
    const message = {
      to: emails.join(','),
      subject: fillPlaceholders_(subjectTemplate, meeting, doc).slice(0, 250),
      body: bodyTemplate ? fillPlaceholders_(bodyTemplate, meeting, doc) : defaultEmailBody_(meeting, doc, attachPdf, share),
    };
    if (attachPdf) message.attachments = [DocumentApp.openById(doc.id).getAs(MimeType.PDF).setName(doc.name + '.pdf')];
    if (share) DocumentApp.openById(doc.id).addViewers(emails);
    MailApp.sendEmail(message);
    PropertiesService.getDocumentProperties().setProperty('MS_MAIL_' + sheet.getSheetId(), JSON.stringify({ sentAt: new Date().toISOString(), count: emails.length }));
    logMeetingAction_('Minutes Emailed', 'Meeting minutes sent to ' + emails.length + ' attendee(s): ' + emails.join(', '));
    return {
      success: true,
      emailsSent: emails.length,
      documentUrl: doc.url,
      message: 'Meeting minutes emailed to ' + emails.length + ' attendee' + (emails.length === 1 ? '' : 's') + (doc.reused ? '.' : ' (with a newly generated document).'),
    };
  } catch (error) {
    console.error('Error emailing meeting minutes:', error);
    return { success: false, error: error.message };
  }
}

function recipients_(attendees) {
  return attendees.map(a => ({ name: a.name, email: a.email, valid: MS_EMAIL_RE.test(a.email) }));
}

/** Valid attendee addresses (deduplicated); explains what is wrong otherwise. */
function validRecipients_(attendees) {
  const list = recipients_(attendees);
  const invalid = list.filter(r => r.email && !r.valid).map(r => r.email);
  if (invalid.length) throw new Error('These attendee email addresses are not valid: ' + invalid.join(', ') + '. Correct them in the Attendees section and try again.');
  const seen = {};
  const emails = [];
  list.forEach(r => {
    if (!r.valid || seen[r.email.toLowerCase()]) return;
    seen[r.email.toLowerCase()] = true;
    emails.push(r.email);
  });
  if (!emails.length) throw new Error('No attendee has an email address. Add them in the Attendees section of the meeting sheet.');
  return emails;
}

function fillPlaceholders_(template, meeting, doc) {
  const values = {
    meetingTitle: meeting.meetingInfo['Meeting Title'] || 'Meeting',
    meetingDate: meeting.meetingInfo['Date'] || '',
    documentUrl: doc ? doc.url : '',
  };
  return String(template).replace(/\{(meetingTitle|meetingDate|documentUrl)\}/g, (m, key) => values[key]);
}

/**
 * Create default email body for meeting minutes
 */
function defaultEmailBody_(meeting, doc, attached, shared) {
  const title = meeting.meetingInfo['Meeting Title'] || 'the meeting';
  const date = meeting.meetingInfo['Date'];
  const lines = ['Hello,', '', 'Here are the minutes of "' + title + '"' + (date ? ' held on ' + date : '') + '.'];
  if (attached) lines.push('They are attached as a PDF.');
  if (shared) lines.push('You can also open them in Google Docs: ' + doc.url);
  if (meeting.decisions.length) {
    lines.push('', 'Decisions:');
    meeting.decisions.forEach((d, i) => lines.push((i + 1) + '. ' + d.decision));
  }
  if (meeting.actionItems.length) {
    lines.push('', 'Action items:');
    meeting.actionItems.forEach((a, i) => lines.push((i + 1) + '. ' + a.task + ' - ' + (a.assignedTo || 'unassigned') + (a.dueDate ? ' (due ' + a.dueDate + ')' : '')));
  }
  if (meeting.nextMeeting['Date']) {
    lines.push('', 'Next meeting: ' + meeting.nextMeeting['Date'] + (meeting.nextMeeting['Time'] ? ' at ' + meeting.nextMeeting['Time'] : ''));
  }
  lines.push('', 'Best regards');
  return lines.join('\n');
}

// ---------------------------------------------------------------------------
// Action items
// ---------------------------------------------------------------------------

/**
 * Copies a meeting's action items to the "Action Items" tracking sheet. Items already tracked
 * (same meeting, date and task) are not added again, so their status there is kept.
 */
function extractActionItems(sheetName) {
  try {
    const sheet = getMeetingSheet_(sheetName);
    const meeting = readMeeting_(sheet);
    const items = meeting.data.actionItems;
    if (!items.length) return { success: true, added: 0, alreadyTracked: 0, message: 'No action items found in the Action Items section of "' + sheet.getName() + '".' };
    const title = meeting.data.meetingInfo['Meeting Title'] || sheet.getName();
    const dateText = meeting.data.meetingInfo['Date'] || '';
    const lock = LockService.getDocumentLock();
    lock.waitLock(10000);
    try {
      const tracker = getActionItemsSheet_(true);
      const timeZone = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
      const existing = tracker.getLastRow() > 1 ? tracker.getRange(2, 1, tracker.getLastRow() - 1, MS_ACTION_HEADERS.length) : null;
      const existingValues = existing ? existing.getValues() : [];
      const keys = {};
      let lastNumber = 0;
      (existing ? existing.getDisplayValues() : []).forEach((row, i) => {
        const dateValue = existingValues[i][8];
        keys[actionKey_(row[7], isDate_(dateValue) ? Utilities.formatDate(dateValue, timeZone, 'yyyy-MM-dd') : row[8], row[1])] = true;
        const match = /^AI-(\d+)$/.exec(row[0]);
        if (match) lastNumber = Math.max(lastNumber, Number(match[1]));
      });
      const meetingDateKey = meeting.extra.meetingDate ? Utilities.formatDate(meeting.extra.meetingDate, timeZone, 'yyyy-MM-dd') : dateText;
      const rows = [];
      let alreadyTracked = 0;
      items.forEach((item, i) => {
        const key = actionKey_(title, meetingDateKey, item.task);
        if (keys[key]) {
          alreadyTracked++;
          return;
        }
        keys[key] = true;
        lastNumber++;
        rows.push([
          'AI-' + ('000' + lastNumber).slice(-Math.max(4, String(lastNumber).length)),
          asText_(item.task),
          asText_(item.assignedTo),
          meeting.extra.dueDates[i] || asText_(item.dueDate),
          item.priority,
          item.status,
          new Date(),
          asText_(title),
          meeting.extra.meetingDate || asText_(dateText),
        ]);
      });
      if (rows.length) {
        const start = tracker.getLastRow() + 1;
        const end = start + rows.length - 1;
        if (end > tracker.getMaxRows()) tracker.insertRowsAfter(tracker.getMaxRows(), end - tracker.getMaxRows());
        tracker.getRange(start, 1, rows.length, MS_ACTION_HEADERS.length).setValues(rows);
      }
      if (rows.length) logMeetingAction_('Action Items Extracted', rows.length + ' action item(s) from "' + title + '" added to the tracking sheet');
      const parts = [rows.length + ' action item' + (rows.length === 1 ? '' : 's') + ' added to the "' + MS_ACTION_SHEET + '" sheet'];
      if (alreadyTracked) parts.push(alreadyTracked + ' already tracked');
      return { success: true, added: rows.length, alreadyTracked: alreadyTracked, message: parts.join('; ') + '.' };
    } finally {
      lock.releaseLock();
    }
  } catch (error) {
    console.error('Error extracting action items:', error);
    return { success: false, error: error.message };
  }
}

function actionKey_(meeting, date, task) {
  return [meeting, date, task].map(v => String(v).trim().toLowerCase()).join('\u0001');
}

/**
 * Get action items summary: counts and the open items (overdue first, then by due date).
 */
function getActionItemsSummary() {
  try {
    const empty = { total: 0, notStarted: 0, inProgress: 0, completed: 0, overdue: 0, byPriority: { High: 0, Medium: 0, Low: 0 }, byAssignee: {} };
    const tracker = getActionItemsSheet_(false);
    if (!tracker || tracker.getLastRow() < 2) return { success: true, summary: empty, items: [] };
    const range = tracker.getRange(2, 1, tracker.getLastRow() - 1, MS_ACTION_HEADERS.length);
    const values = range.getValues();
    const display = range.getDisplayValues();
    const timeZone = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
    const today = Utilities.formatDate(new Date(), timeZone, 'yyyy-MM-dd');
    const summary = empty;
    const open = [];
    values.forEach((row, i) => {
      if (!String(row[0]).trim() && !String(row[1]).trim()) return;
      const status = normalizeChoice_(display[i][5], MS_STATUSES) || 'Not Started';
      const priority = normalizeChoice_(display[i][4], MS_PRIORITIES) || display[i][4] || 'Medium';
      const assignee = display[i][2] || 'Unassigned';
      const dueKey = isDate_(row[3]) ? Utilities.formatDate(row[3], timeZone, 'yyyy-MM-dd') : '';
      const overdue = !!dueKey && dueKey < today && status !== 'Completed';
      summary.total++;
      if (status === 'Not Started') summary.notStarted++;
      else if (status === 'In Progress') summary.inProgress++;
      else summary.completed++;
      if (overdue) summary.overdue++;
      summary.byPriority[priority] = (summary.byPriority[priority] || 0) + 1;
      summary.byAssignee[assignee] = (summary.byAssignee[assignee] || 0) + 1;
      if (status !== 'Completed') {
        open.push({ id: display[i][0], task: display[i][1], assignedTo: assignee, due: display[i][3], dueKey: dueKey, priority: priority, status: status, overdue: overdue, meeting: display[i][7] });
      }
    });
    open.sort((a, b) => Number(b.overdue) - Number(a.overdue) || (a.dueKey || '9999').localeCompare(b.dueKey || '9999'));
    return { success: true, summary: summary, items: open.slice(0, 50) };
  } catch (error) {
    console.error('Error getting action items summary:', error);
    return { success: false, error: error.message };
  }
}

/** Sets the status of a tracked action item. */
function updateActionItemStatus(id, status) {
  try {
    const value = normalizeChoice_(status, MS_STATUSES);
    if (!value) return { success: false, error: 'Choose a status: ' + MS_STATUSES.join(', ') + '.' };
    const tracker = getActionItemsSheet_(false);
    if (!tracker || tracker.getLastRow() < 2) return { success: false, error: 'There are no tracked action items yet.' };
    const lock = LockService.getDocumentLock();
    lock.waitLock(10000);
    try {
      const ids = tracker.getRange(2, 1, tracker.getLastRow() - 1, 2).getDisplayValues();
      const index = ids.findIndex(row => row[0] === String(id));
      if (index < 0) return { success: false, error: 'Action item ' + id + ' was not found in the "' + MS_ACTION_SHEET + '" sheet.' };
      tracker.getRange(index + 2, 6).setValue(value);
      return { success: true, message: '"' + ids[index][1] + '" is now ' + value + '.' };
    } finally {
      lock.releaseLock();
    }
  } catch (error) {
    return { success: false, error: error.message };
  }
}

/**
 * Get or create action items tracking sheet
 */
function getActionItemsSheet_(create) {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = spreadsheet.getSheetByName(MS_ACTION_SHEET);
  if (sheet || !create) return sheet;
  const previous = spreadsheet.getActiveSheet();
  sheet = spreadsheet.insertSheet(MS_ACTION_SHEET);
  sheet.getRange(1, 1, 1, MS_ACTION_HEADERS.length).setValues([MS_ACTION_HEADERS]).setFontWeight('bold').setBackground('#f1f3f4');
  sheet.setFrozenRows(1);
  const rows = sheet.getMaxRows() - 1;
  const list = values => SpreadsheetApp.newDataValidation().requireValueInList(values, true).setAllowInvalid(true).build();
  sheet.getRange(2, 4, rows, 1).setNumberFormat('yyyy-mm-dd');
  sheet.getRange(2, 5, rows, 1).setDataValidation(list(MS_PRIORITIES));
  sheet.getRange(2, 6, rows, 1).setDataValidation(list(MS_STATUSES));
  sheet.getRange(2, 7, rows, 1).setNumberFormat('yyyy-mm-dd hh:mm');
  sheet.getRange(2, 9, rows, 1).setNumberFormat('yyyy-mm-dd');
  sheet.setColumnWidth(2, 260);
  spreadsheet.setActiveSheet(previous); // insertSheet activates the new sheet; keep the user where they were
  return sheet;
}

// ---------------------------------------------------------------------------
// Google Calendar
// ---------------------------------------------------------------------------

/** Events of the default calendar on a day ("yyyy-MM-dd" in the spreadsheet time zone; default today). */
function getCalendarEvents(dateText) {
  try {
    const timeZone = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
    const day = dayRange_(dateText, timeZone);
    const events = CalendarApp.getDefaultCalendar().getEvents(day.start, day.end);
    return {
      success: true,
      date: day.text,
      events: events.slice(0, 50).map(event => {
        const allDay = event.isAllDayEvent();
        return {
          id: event.getId(),
          title: event.getTitle() || '(No title)',
          allDay: allDay,
          start: allDay ? 'All day' : Utilities.formatDate(event.getStartTime(), timeZone, 'HH:mm'),
          end: allDay ? '' : Utilities.formatDate(event.getEndTime(), timeZone, 'HH:mm'),
          startMillis: event.getStartTime().getTime(),
          location: event.getLocation() || '',
          guests: guestsOf_(event).length,
        };
      }),
    };
  } catch (error) {
    console.error('Error reading calendar events:', error);
    return { success: false, error: error.message };
  }
}

/**
 * Import meeting details from Google Calendar: writes the event's title, date, times, location,
 * guests and agenda (an "Agenda:" line or list in the description) into the meeting sheet.
 */
function importCalendarEvent(sheetName, eventId, dateText, startMillis) {
  try {
    const sheet = getMeetingSheet_(sheetName);
    const timeZone = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
    const day = dayRange_(dateText, timeZone);
    const events = CalendarApp.getDefaultCalendar().getEvents(day.start, day.end).filter(e => e.getId() === String(eventId));
    const event = events.filter(e => e.getStartTime().getTime() === Number(startMillis))[0] || events[0];
    if (!event) return { success: false, error: 'That event is no longer on your calendar on ' + day.text + '. Find the events again.' };
    const lock = LockService.getDocumentLock();
    lock.waitLock(10000);
    try {
      const added = applyEventToSheet_(sheet, event, timeZone);
      logMeetingAction_('Calendar Imported', 'Details of "' + event.getTitle() + '" written to "' + sheet.getName() + '"');
      return {
        success: true,
        message: 'Imported "' + (event.getTitle() || 'the event') + '" into "' + sheet.getName() + '": ' + added.attendees + ' attendee' + (added.attendees === 1 ? '' : 's') + ' and ' + added.agenda + ' agenda item' + (added.agenda === 1 ? '' : 's') + ' added.',
      };
    } finally {
      lock.releaseLock();
    }
  } catch (error) {
    console.error('Error importing from calendar:', error);
    return { success: false, error: error.message };
  }
}

function applyEventToSheet_(sheet, event, timeZone) {
  const read = () => sheet.getRange(1, 1, Math.max(sheet.getLastRow(), 1), MS_TEMPLATE_WIDTH).getDisplayValues().map(row => row.map(c => String(c).trim()));
  let values = read();
  const sections = findSections_(values);
  const infoRow = label => {
    for (let i = sections.info.header + 1; i <= sections.info.end; i++) if (values[i][0] === label) return i + 1;
    return 0;
  };
  const allDay = event.isAllDayEvent();
  const start = allDay ? event.getAllDayStartDate() : event.getStartTime();
  const set = (label, value, format) => {
    const row = infoRow(label);
    if (!row) return;
    const cell = sheet.getRange(row, 2);
    cell.setValue(value);
    if (format) cell.setNumberFormat(format);
  };
  set('Meeting Title:', asText_(event.getTitle() || ''));
  set('Date:', Utilities.parseDate(Utilities.formatDate(start, timeZone, 'yyyy-MM-dd'), timeZone, 'yyyy-MM-dd'), 'yyyy-mm-dd');
  if (!allDay) {
    set('Start Time:', asText_(Utilities.formatDate(event.getStartTime(), timeZone, 'HH:mm')));
    set('End Time:', asText_(Utilities.formatDate(event.getEndTime(), timeZone, 'HH:mm')));
  }
  if (event.getLocation()) set('Location/Platform:', asText_(event.getLocation()));

  const known = {};
  if (sections.attendees) {
    for (let i = sections.attendees.header + 1; i <= sections.attendees.end; i++) if (values[i][1]) known[values[i][1].toLowerCase()] = true;
  }
  const guests = guestsOf_(event).filter(g => !known[g.email.toLowerCase()]);
  const attendeesAdded = fillSectionRows_(sheet, 'attendees', guests.map(g => [asText_(g.name), asText_(g.email)]), 1);
  values = read();
  const agenda = agendaFromDescription_(event.getDescription() || '');
  let agendaAdded = 0;
  if (agenda.length && findSections_(values).agenda) {
    agendaAdded = fillSectionRows_(sheet, 'agenda', agenda.map(topic => [asText_(topic)]), 2);
  }
  return { attendees: attendeesAdded, agenda: agendaAdded };
}

/**
 * Writes rows of values into the empty rows of a section (starting at `column`), inserting rows
 * above the blank line that ends the section when more are needed. Returns how many were written.
 */
function fillSectionRows_(sheet, key, rows, column) {
  if (!rows.length) return 0;
  const values = sheet.getRange(1, 1, Math.max(sheet.getLastRow(), 1), MS_TEMPLATE_WIDTH).getDisplayValues().map(row => row.map(c => String(c).trim()));
  const section = findSections_(values)[key];
  if (!section) return 0;
  const spec = MS_SECTIONS.filter(s => s.key === key)[0];
  let first = section.header + 1; // 0-based index of the first data row
  if (spec.columns && values[first] && values[first][0] === spec.columns[0]) first++;
  let last = section.end;
  if (last > first && !values[last].some(Boolean)) last--; // keep the blank line before the next section
  const isFree = i => values[i].slice(column - 1).every(cell => !cell) && (column === 1 || /^\d*$/.test(values[i][0]));
  const slots = []; // 1-based rows, and whether column A already has an item number
  for (let i = first; i <= last; i++) if (i < values.length && isFree(i)) slots.push({ row: i + 1, numbered: !!values[i][0] });
  if (slots.length < rows.length) {
    const missing = rows.length - slots.length;
    sheet.insertRowsAfter(last + 1, missing);
    for (let r = 1; r <= missing; r++) slots.push({ row: last + 1 + r, numbered: false });
  }
  rows.forEach((row, i) => {
    sheet.getRange(slots[i].row, column, 1, row.length).setValues([row]);
    if (key === 'agenda' && !slots[i].numbered) sheet.getRange(slots[i].row, 1).setValue(slots[i].row - first);
  });
  return rows.length;
}

function guestsOf_(event) {
  return event.getGuestList(true)
    .map(guest => ({ email: String(guest.getEmail() || '').trim(), name: String(guest.getName() || '').trim() }))
    .filter(g => g.email && !/@resource\.calendar\.google\.com$/i.test(g.email))
    .map(g => ({ email: g.email, name: g.name || nameFromEmail_(g.email) }));
}

function nameFromEmail_(email) {
  return email.split('@')[0].split(/[._-]+/).filter(Boolean).map(part => part.charAt(0).toUpperCase() + part.slice(1)).join(' ');
}

/** Agenda topics from an event description: "Agenda: a, b, c", a list below an "Agenda" line, or
 *  the first HTML list after the word "Agenda" (descriptions written in Google Calendar are HTML). */
function agendaFromDescription_(description) {
  const html = String(description);
  const list = /agenda\b[\s\S]*?<(ul|ol)\b[^>]*>([\s\S]*?)<\/\1>/i.exec(html);
  if (list) {
    return (list[2].match(/<li\b[^>]*>[\s\S]*?(?=<li\b|$)/gi) || [])
      .map(item => decodeHtml_(item.replace(/<[^>]+>/g, ' ')).replace(/\s+/g, ' ').trim())
      .filter(Boolean)
      .slice(0, 20);
  }
  const lines = decodeHtml_(html.replace(/<(br|\/p|\/div)\b[^>]*>/gi, '\n').replace(/<[^>]+>/g, '')).split(/\r?\n/).map(line => line.trim());
  const at = lines.findIndex(line => /^agenda\b\s*:?/i.test(line));
  if (at < 0) return [];
  const sameLine = lines[at].replace(/^agenda\b\s*:?\s*/i, '');
  if (sameLine) return sameLine.split(/[,;]/).map(topic => topic.trim()).filter(Boolean).slice(0, 20);
  let i = at + 1;
  while (i < lines.length && !lines[i]) i++;
  const topics = [];
  for (; i < lines.length && lines[i]; i++) topics.push(lines[i].replace(/^([-*•]|\d+[.)])\s*/, ''));
  return topics.filter(Boolean).slice(0, 20);
}

function decodeHtml_(text) {
  return String(text)
    .replace(/&nbsp;/g, ' ')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'")
    .replace(/&#(\d+);/g, (m, code) => String.fromCharCode(Number(code)))
    .replace(/&amp;/g, '&');
}

function dayRange_(dateText, timeZone) {
  let text = String(dateText || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(text)) {
    if (text) throw new Error('Enter the date as YYYY-MM-DD.');
    text = Utilities.formatDate(new Date(), timeZone, 'yyyy-MM-dd');
  }
  const start = Utilities.parseDate(text, timeZone, 'yyyy-MM-dd');
  if (Utilities.formatDate(start, timeZone, 'yyyy-MM-dd') !== text) throw new Error('"' + text + '" is not a valid date.');
  const nextText = Utilities.formatDate(new Date(start.getTime() + 36 * 3600 * 1000), timeZone, 'yyyy-MM-dd');
  return { text: text, start: start, end: Utilities.parseDate(nextText, timeZone, 'yyyy-MM-dd') };
}

// ---------------------------------------------------------------------------
// Settings
// ---------------------------------------------------------------------------

/**
 * Get MeetScribe settings
 */
function getMeetScribeSettings() {
  let stored = {};
  try {
    stored = JSON.parse(PropertiesService.getDocumentProperties().getProperty(MS_SETTINGS_KEY) || '{}') || {};
  } catch (error) {
    stored = {};
  }
  const subject = typeof stored.defaultEmailSubject === 'string' ? stored.defaultEmailSubject.trim() : '';
  return {
    defaultEmailSubject: subject || MS_DEFAULT_SETTINGS.defaultEmailSubject,
    autoEmailMinutes: stored.autoEmailMinutes === true,
    attachPdf: stored.attachPdf === undefined ? MS_DEFAULT_SETTINGS.attachPdf : stored.attachPdf === true,
    shareWithAttendees: stored.shareWithAttendees === true,
  };
}

/**
 * Save MeetScribe settings
 */
function saveMeetScribeSettings(settings) {
  try {
    settings = settings || {};
    const subject = String(settings.defaultEmailSubject || '').trim();
    if (!subject) return { success: false, error: 'Enter a default email subject.' };
    if (subject.length > 200) return { success: false, error: 'The default email subject can be at most 200 characters.' };
    const clean = {
      defaultEmailSubject: subject,
      autoEmailMinutes: settings.autoEmailMinutes === true,
      attachPdf: settings.attachPdf === true,
      shareWithAttendees: settings.shareWithAttendees === true,
    };
    if (!clean.attachPdf && !clean.shareWithAttendees) return { success: false, error: 'Choose to attach the PDF, share the document, or both; otherwise attendees cannot read the minutes.' };
    PropertiesService.getDocumentProperties().setProperty(MS_SETTINGS_KEY, JSON.stringify(clean));
    return { success: true, message: 'Settings saved.', settings: clean };
  } catch (error) {
    console.error('Error saving MeetScribe settings:', error);
    return { success: false, error: error.message };
  }
}

function resetMeetScribeSettings() {
  PropertiesService.getDocumentProperties().deleteProperty(MS_SETTINGS_KEY);
  return { success: true, message: 'Settings reset to the defaults.', settings: getMeetScribeSettings() };
}

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------

/**
 * Log meeting-related actions
 */
function logMeetingAction_(action, description) {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    let logSheet = spreadsheet.getSheetByName(MS_LOG_SHEET);
    if (!logSheet) {
      const previous = spreadsheet.getActiveSheet();
      logSheet = spreadsheet.insertSheet(MS_LOG_SHEET);
      logSheet.getRange(1, 1, 1, MS_LOG_HEADERS.length).setValues([MS_LOG_HEADERS]).setFontWeight('bold');
      logSheet.setFrozenRows(1);
      logSheet.getRange(2, 1, logSheet.getMaxRows() - 1, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
      spreadsheet.setActiveSheet(previous);
    }
    logSheet.appendRow([new Date(), action, asText_(description)]);
  } catch (error) {
    console.error('Error logging meeting action:', error);
  }
}

function storedJson_(key) {
  try {
    return JSON.parse(PropertiesService.getDocumentProperties().getProperty(key) || 'null');
  } catch (error) {
    return null;
  }
}

function meetingHash_(meeting) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, JSON.stringify(meeting), Utilities.Charset.UTF_8));
}

function formatStamp_(iso, timeZone) {
  const date = new Date(iso);
  return isNaN(date.getTime()) ? '' : Utilities.formatDate(date, timeZone, 'yyyy-MM-dd HH:mm');
}

function normalizeChoice_(value, choices) {
  const text = String(value === null || value === undefined ? '' : value).trim().toLowerCase();
  if (text === 'done' || text === 'complete') return choices.indexOf('Completed') >= 0 ? 'Completed' : '';
  return choices.filter(choice => choice.toLowerCase() === text)[0] || '';
}

/** Forces text from users or calendars (which may start with = + - @) to be stored as text. */
function asText_(value) {
  const text = String(value === null || value === undefined ? '' : value);
  return text ? "'" + text : '';
}

function isDate_(value) {
  return Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value.getTime());
}
