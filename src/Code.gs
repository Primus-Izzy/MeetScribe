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

function onInstall(e) {
  onOpen(e);
}

function onOpen(e) {
  const ui = SpreadsheetApp.getUi();
  ui.createAddonMenu()
    .addItem('📊 Open Dashboard', 'showSidebar')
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
  const html = HtmlService.createHtmlOutputFromFile('Sidebar')
    .setTitle('MeetScribe')
    .setWidth(380);
  SpreadsheetApp.getUi().showSidebar(html);
}

function generateMinutesDialog() {
  showSidebar();
}

function trackActionItemsDialog() {
  showSidebar();
}

function emailMinutesDialog() {
  showSidebar();
}

function calendarIntegrationDialog() {
  showSidebar();
}

function showSettings() {
  showSidebar();
}

function showHelp() {
  const ui = SpreadsheetApp.getUi();
  ui.alert(
    'MeetScribe Help',
    'MeetScribe helps you generate professional meeting minutes from your Google Sheets data.\n\n' +
    '• Set up your meeting data in the structured format\n' +
    '• Use "Generate Minutes" to create a Google Docs document\n' +
    '• Track action items and follow-ups\n' +
    '• Email minutes to attendees automatically\n\n' +
    'Click "Open Dashboard" to get started!',
    ui.ButtonSet.OK
  );
}

/**
 * Set up the meeting minutes template in the current sheet
 */
function setupMeetingTemplate() {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = SpreadsheetApp.getActiveSheet();

    const confirmation = confirmDestructiveSetup_(spreadsheet, [sheet.getName()]);
    if (!confirmation.proceed) {
      return { success: false, cancelled: true, error: confirmation.message, message: confirmation.message };
    }

    const templateData = [
      ['Meeting Information', ''],
      ['Meeting Title:', ''],
      ['Date:', new Date().toDateString()],
      ['Start Time:', ''],
      ['End Time:', ''],
      ['Location/Platform:', ''],
      ['Meeting Type:', 'Regular/Planning/Review/Other'],
      ['', ''],
      ['Attendees', ''],
      ['Name', 'Email'],
      ['', ''],
      ['', ''],
      ['', ''],
      ['', ''],
      ['Agenda Items', ''],
      ['Item #', 'Topic', 'Time Allocated', 'Presenter'],
      ['1', '', '', ''],
      ['2', '', '', ''],
      ['3', '', '', ''],
      ['', '', '', ''],
      ['Discussion Points', ''],
      ['Topic', 'Key Points', 'Notes'],
      ['', '', ''],
      ['', '', ''],
      ['', '', ''],
      ['', '', ''],
      ['Decisions Made', ''],
      ['Decision', 'Context', 'Impact'],
      ['', '', ''],
      ['', '', ''],
      ['', '', ''],
      ['Action Items', ''],
      ['Task', 'Assigned To', 'Due Date', 'Priority', 'Status'],
      ['', '', '', 'High/Medium/Low', 'Not Started'],
      ['', '', '', 'High/Medium/Low', 'Not Started'],
      ['', '', '', 'High/Medium/Low', 'Not Started'],
      ['', '', '', 'High/Medium/Low', 'Not Started'],
      ['', '', '', '', ''],
      ['Next Meeting', ''],
      ['Date:', ''],
      ['Time:', ''],
      ['Agenda Preview:', '']
    ];
    
    sheet.clear();
    
    // The rows above are ragged (2 to 5 cells) because each section has its own
    // shape. setValues requires every row to match the range width exactly, so
    // pad to the widest row — 5, which is what the Action Items section and the
    // A32:E32 merge below both assume. Writing a fixed width of 4 threw on every
    // run, after sheet.clear() had already emptied the sheet.
    const templateWidth = templateData.reduce((max, row) => Math.max(max, row.length), 0);
    const paddedData = templateData.map(row => {
      const padded = row.slice();
      while (padded.length < templateWidth) padded.push('');
      return padded;
    });

    const range = sheet.getRange(1, 1, paddedData.length, templateWidth);
    range.setValues(paddedData);
    
    sheet.getRange('A1:B1').merge().setBackground('#4285f4').setFontColor('white').setFontWeight('bold');
    sheet.getRange('A9:B9').merge().setBackground('#34a853').setFontColor('white').setFontWeight('bold');
    sheet.getRange('A15:D15').merge().setBackground('#ff9800').setFontColor('white').setFontWeight('bold');
    sheet.getRange('A21:C21').merge().setBackground('#9c27b0').setFontColor('white').setFontWeight('bold');
    sheet.getRange('A27:C27').merge().setBackground('#f44336').setFontColor('white').setFontWeight('bold');
    sheet.getRange('A32:E32').merge().setBackground('#607d8b').setFontColor('white').setFontWeight('bold');
    sheet.getRange('A39:B39').merge().setBackground('#795548').setFontColor('white').setFontWeight('bold');
    
    sheet.setColumnWidths(1, templateWidth, 150);
    sheet.autoResizeColumns(1, templateWidth);
    
    return {
      success: true,
      message: 'Meeting template set up successfully'
    };
    
  } catch (error) {
    console.error('Error setting up meeting template:', error);
    return { success: false, error: error.toString() };
  }
}

/**
 * Parse meeting data from the current sheet
 */
function parseMeetingData() {
  try {
    const sheet = SpreadsheetApp.getActiveSheet();
    const data = sheet.getDataRange().getValues();
    
    const meetingData = {
      meetingInfo: {},
      attendees: [],
      agendaItems: [],
      discussionPoints: [],
      decisions: [],
      actionItems: [],
      nextMeeting: {}
    };
    
    let currentSection = '';
    
    for (let i = 0; i < data.length; i++) {
      const row = data[i];
      const firstCell = row[0] ? row[0].toString().trim() : '';
      
      if (firstCell === 'Meeting Information') {
        currentSection = 'meetingInfo';
        continue;
      } else if (firstCell === 'Attendees') {
        currentSection = 'attendees';
        continue;
      } else if (firstCell === 'Agenda Items') {
        currentSection = 'agendaItems';
        continue;
      } else if (firstCell === 'Discussion Points') {
        currentSection = 'discussionPoints';
        continue;
      } else if (firstCell === 'Decisions Made') {
        currentSection = 'decisions';
        continue;
      } else if (firstCell === 'Action Items') {
        currentSection = 'actionItems';
        continue;
      } else if (firstCell === 'Next Meeting') {
        currentSection = 'nextMeeting';
        continue;
      }
      
      if (currentSection === 'meetingInfo') {
        if (firstCell.includes(':')) {
          const key = firstCell.replace(':', '').trim();
          const value = row[1] ? row[1].toString().trim() : '';
          if (value) {
            meetingData.meetingInfo[key] = value;
          }
        }
      } else if (currentSection === 'attendees') {
        if (firstCell && firstCell !== 'Name' && row[0] && row[1]) {
          meetingData.attendees.push({
            name: row[0].toString().trim(),
            email: row[1].toString().trim()
          });
        }
      } else if (currentSection === 'agendaItems') {
        if (firstCell && firstCell !== 'Item #' && !isNaN(firstCell)) {
          meetingData.agendaItems.push({
            item: firstCell,
            topic: row[1] ? row[1].toString().trim() : '',
            timeAllocated: row[2] ? row[2].toString().trim() : '',
            presenter: row[3] ? row[3].toString().trim() : ''
          });
        }
      } else if (currentSection === 'discussionPoints') {
        if (firstCell && firstCell !== 'Topic' && row[1]) {
          meetingData.discussionPoints.push({
            topic: firstCell,
            keyPoints: row[1] ? row[1].toString().trim() : '',
            notes: row[2] ? row[2].toString().trim() : ''
          });
        }
      } else if (currentSection === 'decisions') {
        if (firstCell && firstCell !== 'Decision' && row[1]) {
          meetingData.decisions.push({
            decision: firstCell,
            context: row[1] ? row[1].toString().trim() : '',
            impact: row[2] ? row[2].toString().trim() : ''
          });
        }
      } else if (currentSection === 'actionItems') {
        if (firstCell && firstCell !== 'Task' && row[1]) {
          meetingData.actionItems.push({
            task: firstCell,
            assignedTo: row[1] ? row[1].toString().trim() : '',
            dueDate: row[2] ? row[2].toString().trim() : '',
            priority: row[3] ? row[3].toString().trim() : 'Medium',
            status: row[4] ? row[4].toString().trim() : 'Not Started'
          });
        }
      } else if (currentSection === 'nextMeeting') {
        if (firstCell.includes(':')) {
          const key = firstCell.replace(':', '').trim();
          const value = row[1] ? row[1].toString().trim() : '';
          if (value) {
            meetingData.nextMeeting[key] = value;
          }
        }
      }
    }
    
    return {
      success: true,
      data: meetingData
    };
    
  } catch (error) {
    console.error('Error parsing meeting data:', error);
    return { success: false, error: error.toString() };
  }
}

/**
 * Generate meeting minutes document
 */
function generateMeetingMinutes(config = {}) {
  try {
    const parseResult = parseMeetingData();
    if (!parseResult.success) {
      return parseResult;
    }
    
    const meetingData = parseResult.data;
    
    const doc = DocumentApp.create(`Meeting Minutes - ${meetingData.meetingInfo['Meeting Title'] || 'Untitled'} - ${new Date().toDateString()}`);
    const body = doc.getBody();
    
    body.clear();
    
    const headerStyle = {};
    headerStyle[DocumentApp.Attribute.FONT_SIZE] = 24;
    headerStyle[DocumentApp.Attribute.BOLD] = true;
    headerStyle[DocumentApp.Attribute.FOREGROUND_COLOR] = '#1a73e8';
    
    const sectionHeaderStyle = {};
    sectionHeaderStyle[DocumentApp.Attribute.FONT_SIZE] = 16;
    sectionHeaderStyle[DocumentApp.Attribute.BOLD] = true;
    sectionHeaderStyle[DocumentApp.Attribute.FOREGROUND_COLOR] = '#333333';
    
    const title = body.appendParagraph('Meeting Minutes');
    title.setAttributes(headerStyle);
    title.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
    
    body.appendParagraph('').setSpacingAfter(12);
    
    const infoHeader = body.appendParagraph('Meeting Information');
    infoHeader.setAttributes(sectionHeaderStyle);
    
    Object.keys(meetingData.meetingInfo).forEach(key => {
      body.appendParagraph(`${key}: ${meetingData.meetingInfo[key]}`);
    });
    
    body.appendParagraph('').setSpacingAfter(12);
    
    if (meetingData.attendees.length > 0) {
      const attendeesHeader = body.appendParagraph('Attendees');
      attendeesHeader.setAttributes(sectionHeaderStyle);
      
      meetingData.attendees.forEach(attendee => {
        body.appendParagraph(`• ${attendee.name} (${attendee.email})`);
      });
      
      body.appendParagraph('').setSpacingAfter(12);
    }
    
    if (meetingData.agendaItems.length > 0) {
      const agendaHeader = body.appendParagraph('Agenda Items');
      agendaHeader.setAttributes(sectionHeaderStyle);
      
      meetingData.agendaItems.forEach(item => {
        if (item.topic) {
          const agenda = `${item.item}. ${item.topic}`;
          const agendaLine = body.appendParagraph(agenda);
          if (item.presenter) {
            body.appendParagraph(`   Presenter: ${item.presenter}`);
          }
          if (item.timeAllocated) {
            body.appendParagraph(`   Time: ${item.timeAllocated}`);
          }
        }
      });
      
      body.appendParagraph('').setSpacingAfter(12);
    }
    
    if (meetingData.discussionPoints.length > 0) {
      const discussionHeader = body.appendParagraph('Discussion Points');
      discussionHeader.setAttributes(sectionHeaderStyle);
      
      meetingData.discussionPoints.forEach(point => {
        if (point.topic) {
          const topicParagraph = body.appendParagraph(point.topic);
          topicParagraph.setBold(true);
          
          if (point.keyPoints) {
            body.appendParagraph(`Key Points: ${point.keyPoints}`);
          }
          if (point.notes) {
            body.appendParagraph(`Notes: ${point.notes}`);
          }
          body.appendParagraph('');
        }
      });
      
      body.appendParagraph('').setSpacingAfter(12);
    }
    
    if (meetingData.decisions.length > 0) {
      const decisionsHeader = body.appendParagraph('Decisions Made');
      decisionsHeader.setAttributes(sectionHeaderStyle);
      
      meetingData.decisions.forEach((decision, index) => {
        if (decision.decision) {
          const decisionParagraph = body.appendParagraph(`${index + 1}. ${decision.decision}`);
          decisionParagraph.setBold(true);
          
          if (decision.context) {
            body.appendParagraph(`Context: ${decision.context}`);
          }
          if (decision.impact) {
            body.appendParagraph(`Impact: ${decision.impact}`);
          }
          body.appendParagraph('');
        }
      });
      
      body.appendParagraph('').setSpacingAfter(12);
    }
    
    if (meetingData.actionItems.length > 0) {
      const actionHeader = body.appendParagraph('Action Items');
      actionHeader.setAttributes(sectionHeaderStyle);
      
      meetingData.actionItems.forEach((action, index) => {
        if (action.task) {
          const actionParagraph = body.appendParagraph(`${index + 1}. ${action.task}`);
          actionParagraph.setBold(true);
          
          const details = [];
          if (action.assignedTo) details.push(`Assigned to: ${action.assignedTo}`);
          if (action.dueDate) details.push(`Due: ${action.dueDate}`);
          if (action.priority) details.push(`Priority: ${action.priority}`);
          if (action.status) details.push(`Status: ${action.status}`);
          
          if (details.length > 0) {
            body.appendParagraph(`   ${details.join(' | ')}`);
          }
          body.appendParagraph('');
        }
      });
      
      body.appendParagraph('').setSpacingAfter(12);
    }
    
    if (Object.keys(meetingData.nextMeeting).length > 0) {
      const nextMeetingHeader = body.appendParagraph('Next Meeting');
      nextMeetingHeader.setAttributes(sectionHeaderStyle);
      
      Object.keys(meetingData.nextMeeting).forEach(key => {
        body.appendParagraph(`${key}: ${meetingData.nextMeeting[key]}`);
      });
    }
    
    const footer = body.appendParagraph(`\n\nGenerated on ${new Date().toLocaleString()} by MeetScribe`);
    footer.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
    footer.setItalic(true);
    footer.setForegroundColor('#666666');
    
    doc.saveAndClose();
    
    const docUrl = doc.getUrl();
    const docId = doc.getId();
    
    logMeetingAction('Document Generated', `Meeting minutes document created: ${doc.getName()}`);
    
    return {
      success: true,
      documentId: docId,
      documentUrl: docUrl,
      documentName: doc.getName(),
      message: 'Meeting minutes document generated successfully'
    };
    
  } catch (error) {
    console.error('Error generating meeting minutes:', error);
    return { success: false, error: error.toString() };
  }
}

/**
 * Extract and track action items
 */
function extractActionItems() {
  try {
    const parseResult = parseMeetingData();
    if (!parseResult.success) {
      return parseResult;
    }
    
    const actionItems = parseResult.data.actionItems;
    
    if (actionItems.length === 0) {
      return {
        success: true,
        actionItems: [],
        message: 'No action items found in the meeting data'
      };
    }
    
    const actionItemsSheet = getOrCreateActionItemsSheet();
    
    actionItems.forEach(item => {
      if (item.task && item.assignedTo) {
        const actionRow = [
          generateActionItemId(),
          item.task,
          item.assignedTo,
          item.dueDate,
          item.priority || 'Medium',
          item.status || 'Not Started',
          new Date().toISOString(),
          parseResult.data.meetingInfo['Meeting Title'] || 'Untitled Meeting',
          new Date().toDateString()
        ];
        
        actionItemsSheet.appendRow(actionRow);
      }
    });
    
    logMeetingAction('Action Items Extracted', `${actionItems.length} action items added to tracking sheet`);
    
    return {
      success: true,
      actionItems: actionItems,
      message: `${actionItems.length} action items extracted and added to tracking sheet`
    };
    
  } catch (error) {
    console.error('Error extracting action items:', error);
    return { success: false, error: error.toString() };
  }
}

/**
 * Email meeting minutes to attendees
 */
function emailMeetingMinutes(config) {
  try {
    const parseResult = parseMeetingData();
    if (!parseResult.success) {
      return parseResult;
    }
    
    const meetingData = parseResult.data;
    const attendees = meetingData.attendees;
    
    if (attendees.length === 0) {
      return { success: false, error: 'No attendees found to email' };
    }
    
    const documentResult = generateMeetingMinutes();
    if (!documentResult.success) {
      return documentResult;
    }
    
    const meetingTitle = meetingData.meetingInfo['Meeting Title'] || 'Meeting';
    const meetingDate = meetingData.meetingInfo['Date'] || new Date().toDateString();
    
    const subject = config.subject || `Meeting Minutes: ${meetingTitle} - ${meetingDate}`;
    const bodyText = config.body || createDefaultEmailBody(meetingData, documentResult);
    
    const emailList = attendees.map(attendee => attendee.email).filter(email => email);
    
    if (emailList.length === 0) {
      return { success: false, error: 'No valid email addresses found' };
    }
    
    try {
      // getBlob() on a native Google Doc fails; export as PDF instead.
      const minutesPdf = DriveApp.getFileById(documentResult.documentId)
        .getAs(MimeType.PDF)
        .setName(`${meetingTitle} - Minutes.pdf`);

      emailList.forEach(email => {
        GmailApp.sendEmail(
          email,
          subject,
          bodyText,
          {
            attachments: [minutesPdf]
          }
        );
      });

      logMeetingAction('Minutes Emailed', `Meeting minutes sent to ${emailList.length} attendees`);
      
      return {
        success: true,
        emailsSent: emailList.length,
        documentUrl: documentResult.documentUrl,
        message: `Meeting minutes emailed to ${emailList.length} attendees`
      };
      
    } catch (emailError) {
      console.error('Error sending emails:', emailError);
      return { success: false, error: 'Failed to send emails: ' + emailError.toString() };
    }
    
  } catch (error) {
    console.error('Error emailing meeting minutes:', error);
    return { success: false, error: error.toString() };
  }
}

/**
 * Import meeting details from Google Calendar
 */
function importFromCalendar(eventId) {
  try {
    if (!eventId) {
      return { success: false, error: 'Event ID is required' };
    }
    
    const calendar = CalendarApp.getDefaultCalendar();
    const event = calendar.getEventById(eventId);
    
    if (!event) {
      return { success: false, error: 'Event not found' };
    }
    
    const guests = event.getGuestList();
    const attendees = guests.map(guest => ({
      name: guest.getName() || guest.getEmail().split('@')[0],
      email: guest.getEmail()
    }));
    
    const meetingInfo = {
      'Meeting Title': event.getTitle(),
      'Date': event.getStartTime().toDateString(),
      'Start Time': event.getStartTime().toLocaleTimeString(),
      'End Time': event.getEndTime().toLocaleTimeString(),
      'Location/Platform': event.getLocation() || 'Not specified'
    };
    
    const description = event.getDescription();
    let agendaItems = [];
    
    if (description) {
      const agendaMatch = description.match(/agenda:\s*(.*?)(?:\n|$)/i);
      if (agendaMatch) {
        const agendaText = agendaMatch[1];
        agendaItems = agendaText.split(',').map((item, index) => ({
          item: (index + 1).toString(),
          topic: item.trim(),
          timeAllocated: '',
          presenter: ''
        }));
      }
    }
    
    return {
      success: true,
      meetingInfo: meetingInfo,
      attendees: attendees,
      agendaItems: agendaItems,
      message: 'Meeting details imported from calendar successfully'
    };
    
  } catch (error) {
    console.error('Error importing from calendar:', error);
    return { success: false, error: error.toString() };
  }
}

/**
 * Section labels used by the meeting template. Section positions are located by
 * label rather than by fixed row number so user edits do not silently misplace data.
 */
const MEETING_SECTION_LABELS_ = [
  'Meeting Information', 'Attendees', 'Agenda Items',
  'Discussion Points', 'Decisions Made', 'Action Items', 'Next Meeting'
];

/**
 * Maps section label -> 0-based row index of its header row.
 */
function findMeetingSections_(data) {
  const sections = {};
  for (let i = 0; i < data.length; i++) {
    const label = data[i][0] ? data[i][0].toString().trim() : '';
    if (MEETING_SECTION_LABELS_.indexOf(label) !== -1 && sections[label] === undefined) {
      sections[label] = i;
    }
  }
  return sections;
}

/**
 * 0-based row index of the next section header at or after fromIndex,
 * or data.length when there is none.
 */
function nextMeetingSectionIndex_(data, fromIndex) {
  for (let i = fromIndex; i < data.length; i++) {
    const label = data[i][0] ? data[i][0].toString().trim() : '';
    if (MEETING_SECTION_LABELS_.indexOf(label) !== -1) return i;
  }
  return data.length;
}

/**
 * 0-based index of the first data row of a section, skipping the column-header
 * row (e.g. Name/Email) when one is present.
 */
function meetingSectionDataStart_(data, headerIndex, columnHeaderFirstCell) {
  const nextRow = data[headerIndex + 1];
  const firstCell = nextRow && nextRow[0] ? nextRow[0].toString().trim() : '';
  return firstCell === columnHeaderFirstCell ? headerIndex + 2 : headerIndex + 1;
}

/**
 * Imports a calendar event and writes it into the meeting template on the
 * active sheet. The event is re-read from Calendar server-side rather than
 * trusting values held in the sidebar.
 */
function applyCalendarImport(eventId) {
  try {
    const imported = importFromCalendar(eventId);
    if (!imported.success) {
      return imported;
    }

    const sheet = SpreadsheetApp.getActiveSheet();
    let data = sheet.getDataRange().getValues();
    let sections = findMeetingSections_(data);

    if (sections['Meeting Information'] === undefined || sections['Attendees'] === undefined) {
      return {
        success: false,
        error: 'No meeting template found on this sheet. Run "Setup Meeting Template" first.'
      };
    }

    // --- Meeting information: overwrite only the labels the event supplies ---
    const infoStart = sections['Meeting Information'] + 1;
    const infoEnd = nextMeetingSectionIndex_(data, infoStart);
    const infoValues = [];
    let infoChanged = false;

    for (let i = infoStart; i < infoEnd; i++) {
      const label = data[i][0] ? data[i][0].toString().replace(':', '').trim() : '';
      const existing = data[i][1] === undefined ? '' : data[i][1];
      if (label && imported.meetingInfo[label] !== undefined) {
        infoValues.push([imported.meetingInfo[label]]);
        infoChanged = true;
      } else {
        infoValues.push([existing]);
      }
    }

    if (infoChanged && infoValues.length) {
      sheet.getRange(infoStart + 1, 2, infoValues.length, 1).setValues(infoValues);
    }

    // --- Attendees: make room first, then write the block in one call ---
    const attendees = imported.attendees || [];
    if (attendees.length) {
      const attendeeStart = meetingSectionDataStart_(data, sections['Attendees'], 'Name');
      const attendeeEnd = nextMeetingSectionIndex_(data, sections['Attendees'] + 1);
      const capacity = Math.max(0, attendeeEnd - attendeeStart);

      if (attendees.length > capacity) {
        sheet.insertRowsAfter(attendeeEnd, attendees.length - capacity);
        data = sheet.getDataRange().getValues();
        sections = findMeetingSections_(data);
      }

      const rows = attendees.map(a => [a.name || '', a.email || '']);
      const start = meetingSectionDataStart_(data, sections['Attendees'], 'Name');
      sheet.getRange(start + 1, 1, rows.length, 2).setValues(rows);
    }

    // --- Agenda items (only when the event description supplied any) ---
    const agendaItems = imported.agendaItems || [];
    if (agendaItems.length && sections['Agenda Items'] !== undefined) {
      const agendaStart = meetingSectionDataStart_(data, sections['Agenda Items'], 'Item #');
      const agendaEnd = nextMeetingSectionIndex_(data, sections['Agenda Items'] + 1);
      const capacity = Math.max(0, agendaEnd - agendaStart);

      if (agendaItems.length > capacity) {
        sheet.insertRowsAfter(agendaEnd, agendaItems.length - capacity);
        data = sheet.getDataRange().getValues();
        sections = findMeetingSections_(data);
      }

      const rows = agendaItems.map((item, index) => [
        (index + 1).toString(),
        item.topic || '',
        item.timeAllocated || '',
        item.presenter || ''
      ]);
      const start = meetingSectionDataStart_(data, sections['Agenda Items'], 'Item #');
      sheet.getRange(start + 1, 1, rows.length, 4).setValues(rows);
    }

    logMeetingAction('Calendar Import Applied',
      `Imported "${imported.meetingInfo['Meeting Title'] || 'event'}" into the meeting template`);

    return {
      success: true,
      attendeesWritten: attendees.length,
      agendaItemsWritten: agendaItems.length,
      message: `Applied calendar details: ${attendees.length} attendee(s), ${agendaItems.length} agenda item(s)`
    };

  } catch (error) {
    console.error('Error applying calendar import:', error);
    return { success: false, error: error.toString() };
  }
}

/**
 * Get action items summary
 */
function getActionItemsSummary() {
  try {
    const actionItemsSheet = getOrCreateActionItemsSheet();
    const data = actionItemsSheet.getDataRange().getValues();
    
    if (data.length <= 1) {
      return {
        success: true,
        summary: {
          total: 0,
          notStarted: 0,
          inProgress: 0,
          completed: 0,
          overdue: 0,
          byPriority: { High: 0, Medium: 0, Low: 0 },
          byAssignee: {}
        }
      };
    }
    
    const summary = {
      total: data.length - 1,
      notStarted: 0,
      inProgress: 0,
      completed: 0,
      overdue: 0,
      byPriority: { High: 0, Medium: 0, Low: 0 },
      byAssignee: {}
    };
    
    const today = new Date();
    
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const dueDate = row[3] ? new Date(row[3]) : null;
      const priority = row[4] || 'Medium';
      const status = row[5] || 'Not Started';
      const assignee = row[2] || 'Unassigned';
      
      switch (status.toLowerCase()) {
        case 'not started':
          summary.notStarted++;
          break;
        case 'in progress':
          summary.inProgress++;
          break;
        case 'completed':
          summary.completed++;
          break;
      }
      
      if (dueDate && dueDate < today && status.toLowerCase() !== 'completed') {
        summary.overdue++;
      }
      
      summary.byPriority[priority] = (summary.byPriority[priority] || 0) + 1;
      summary.byAssignee[assignee] = (summary.byAssignee[assignee] || 0) + 1;
    }
    
    return {
      success: true,
      summary: summary
    };
    
  } catch (error) {
    console.error('Error getting action items summary:', error);
    return { success: false, error: error.toString() };
  }
}

/**
 * Get or create action items tracking sheet
 */
function getOrCreateActionItemsSheet() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = spreadsheet.getSheetByName('Action Items');
  
  if (!sheet) {
    sheet = spreadsheet.insertSheet('Action Items');
    const headers = ['ID', 'Task', 'Assigned To', 'Due Date', 'Priority', 'Status', 'Created Date', 'Meeting', 'Meeting Date'];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
    sheet.autoResizeColumns(1, headers.length);
  }
  
  return sheet;
}

/**
 * Create default email body for meeting minutes
 */
function createDefaultEmailBody(meetingData, documentResult) {
  const meetingTitle = meetingData.meetingInfo['Meeting Title'] || 'Meeting';
  const meetingDate = meetingData.meetingInfo['Date'] || new Date().toDateString();
  
  let body = `Dear Team,\n\n`;
  body += `Please find attached the meeting minutes for "${meetingTitle}" held on ${meetingDate}.\n\n`;
  
  if (meetingData.actionItems.length > 0) {
    body += `Key Action Items:\n`;
    meetingData.actionItems.forEach((item, index) => {
      if (item.task && item.assignedTo) {
        body += `${index + 1}. ${item.task} - ${item.assignedTo}`;
        if (item.dueDate) body += ` (Due: ${item.dueDate})`;
        body += `\n`;
      }
    });
    body += `\n`;
  }
  
  if (meetingData.nextMeeting.Date) {
    body += `Next Meeting: ${meetingData.nextMeeting.Date}`;
    if (meetingData.nextMeeting.Time) body += ` at ${meetingData.nextMeeting.Time}`;
    body += `\n\n`;
  }
  
  body += `You can also view the document online: ${documentResult.documentUrl}\n\n`;
  body += `Best regards,\nMeetScribe`;
  
  return body;
}

/**
 * Log meeting-related actions
 */
function logMeetingAction(action, description) {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    let logSheet = spreadsheet.getSheetByName('Meeting Log');
    
    if (!logSheet) {
      logSheet = spreadsheet.insertSheet('Meeting Log');
      const headers = ['Timestamp', 'Action', 'Description', 'User'];
      logSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      logSheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
      logSheet.setFrozenRows(1);
    }
    
    const logEntry = [
      new Date().toISOString(),
      action,
      description,
      Session.getActiveUser().getEmail()
    ];
    
    logSheet.appendRow(logEntry);
    
  } catch (error) {
    console.error('Error logging meeting action:', error);
  }
}

/**
 * Generate unique action item ID
 */
function generateActionItemId() {
  return 'AI_' + Date.now() + '_' + Math.random().toString(36).substr(2, 5);
}

/**
 * Get MeetScribe settings
 */
function getMeetScribeSettings() {
  try {
    const defaultSettings = {
      autoEmailMinutes: false,
      defaultEmailSubject: 'Meeting Minutes: {meetingTitle} - {meetingDate}',
      calendarIntegration: true,
      actionItemReminders: true,
      documentTemplate: 'default',
      timezone: 'America/New_York'
    };
    
    const settingsData = PropertiesService.getDocumentProperties().getProperty('MS_settings');
    const userSettings = settingsData ? JSON.parse(settingsData) : {};
    
    return { ...defaultSettings, ...userSettings };
  } catch (error) {
    console.error('Error getting MeetScribe settings:', error);
    return {
      autoEmailMinutes: false,
      defaultEmailSubject: 'Meeting Minutes: {meetingTitle} - {meetingDate}',
      calendarIntegration: true,
      actionItemReminders: true,
      documentTemplate: 'default',
      timezone: 'America/New_York'
    };
  }
}

/**
 * Save MeetScribe settings
 */
function saveMeetScribeSettings(settings) {
  try {
    PropertiesService.getDocumentProperties().setProperty('MS_settings', JSON.stringify(settings));
    return { success: true, message: 'Settings saved successfully' };
  } catch (error) {
    console.error('Error saving MeetScribe settings:', error);
    return { success: false, error: error.toString() };
  }
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Returns the spreadsheet UI, or null when there is no UI context
 * (installable triggers, API executions). Callers must treat null as
 * "cannot ask the user".
 */
function getUiSafe_() {
  try {
    return SpreadsheetApp.getUi();
  } catch (e) {
    return null;
  }
}

/**
 * Guards setup routines that rebuild a sheet from scratch.
 * Returns { proceed: boolean, message: string }. Setup is silent on a blank
 * sheet (nothing to lose). When a sheet already holds content the user must
 * confirm; without a UI context we never destroy content.
 *
 * A minutes sheet is free-form — it has no header row the way a record log
 * does — so every populated row counts as the user's content, including row 1.
 */
function confirmDestructiveSetup_(spreadsheet, sheetNames) {
  const populated = [];

  sheetNames.forEach(function(name) {
    const sheet = spreadsheet.getSheetByName(name);
    if (!sheet) return;
    const rows = sheet.getLastRow();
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
      message: 'Setup aborted: the sheet already contains content and there is ' +
        'no UI available to confirm erasing it. Run Setup from the MeetScribe menu.'
    };
  }

  const response = ui.alert(
    'Existing content will be erased',
    'Setting up the meeting template wipes the sheet and replaces it with a ' +
    'blank template. The following content will be permanently erased:\n\n' +
    populated.join('\n') +
    '\n\nThis cannot be undone. Continue?',
    ui.ButtonSet.YES_NO
  );

  if (response !== ui.Button.YES) {
    return { proceed: false, message: 'Setup cancelled. No data was changed.' };
  }

  return { proceed: true, message: '' };
}

function getCurrentSheetInfo() {
  const sheet = SpreadsheetApp.getActiveSheet();
  return {
    name: sheet.getName(),
    maxRows: sheet.getMaxRows(),
    maxColumns: sheet.getMaxColumns(),
    dataRange: sheet.getDataRange().getA1Notation()
  };
}