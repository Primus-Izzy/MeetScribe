# MeetScribe test report

Version 1.1.0, tested 2026-12-08. The code is the January review's version reconciled with the owner's August 2026 version: every change the owner made to the original was checked, and each one is either kept or replaced by a safer implementation (listed under "The owner's version" below).

## How it was tested

| Suite | Command | Result |
|---|---|---|
| Static checks (syntax, sidebar/server wiring, menu handlers, Apps Script API typecheck, manifest scopes, XSS heuristics) | `npm run check` | 0 errors, 0 warnings |
| The owner's checkers (`wiring`, `smoke`, `ux`, `xss`, `honesty`, `callgraph`, `scopes`, `apisig`, `run`, `idtest`, `crud`, `formula`, `injection`, `undo`, `finance`, `logic`, `tz`, `locale`, `silent`, `stub`, `dead`, `blast`, `preview`, `addon`) on the final `src/` | `node <checker>.js <root> MeetScribe` | no findings that apply (see below) |
| Static + runtime smoke + unit tests | `npm test` | 28 tests, 28 pass, 0 fail |
| Browser tests (headless Chromium) | `npm run test:ui` | 4 tests, 4 pass, 0 fail |

- **Runtime smoke tests** (`test/smoke.test.mjs`) load the server code in the gas-mock Apps Script runtime, build the menu in `AuthMode.NONE` and `FULL`, run `onInstall`, and run every menu item on a sample spreadsheet (New Meeting Sheet first).
- **Browser test** (`test-ui/ui.test.mjs`) opens the sidebar and the Help dialog in Chromium with `google.script.run` wired to the server code, fills the forms and clicks every button on every tab, starting from a spreadsheet without meeting sheets.
- **Sidebar flow test** (`test-ui/meetscribe-flows.test.mjs`) drives a whole meeting from the sidebar: create a meeting sheet (Sheet1 untouched), find the day's events on the Calendar tab and apply one (guests and agenda imported), fill in notes, generate the minutes (preview, document link, progress step), email them with sharing (one message, the existing document reused), extract action items (overdue first, task text with HTML shown as text), change a status from the list, save a new default subject and see it on the Email tab, and refuse settings with no way to deliver the minutes. No page errors, console errors or unsendable return values are allowed.
- **Recording fakes** (`test/fakes.mjs`): the mock's DocumentApp keeps no document content and its calendars have no events, so the tests replace `DocumentApp` and `CalendarApp` with recorders built on the mock's typed Apps Script API model. Calling a method that does not exist in real Apps Script (such as `Paragraph.setBold`) still fails.
- **Unit tests** (`test/meetscribe.test.mjs`, 12 tests) cover:
  - the menu in `AuthMode.NONE`, each menu item opening the sidebar on its tab, no external fonts, evaluated templates, the Help dialog;
  - New Meeting Sheet: a new sheet named after today's date in the spreadsheet time zone (tested in `Asia/Tokyo`), the template sections and formats, a real date, a second sheet named "(2)", the existing sheet's data unchanged, the new sheet opened;
  - meeting sheet listing (title, active sheet preferred) and friendly errors for non-meeting or deleted sheets;
  - parsing: every section as displayed, extra "Label:" rows, attendees without email, agenda rows without a topic skipped, decisions without context kept, action items without owner kept, priority/status normalized (`high`, `done`), formula-like text kept as text, and the result deliverable through `google.script.run` (no dates);
  - the minutes document: name with the meeting date, title and subtitle, section order, bulleted attendees, numbered agenda and decisions with the decision in bold, bold labels, the action item table with header formatting, the footer in the spreadsheet time zone (tested in `Europe/Berlin`), empty sections left out, the log sheet created without switching sheets, the latest document recorded;
  - email: one `MailApp` message to all valid attendees, placeholders in subject and body, the PDF attachment, sharing, the standard body (decisions, action items, next meeting), the latest document reused until the sheet changes, the default subject from Settings;
  - email errors: daily quota, no delivery option, invalid addresses, no addresses; nothing is sent;
  - action items: readable IDs continuing after rows left by 1.0.0, real due/created/meeting dates, text kept as text, re-extracting adds only new items and keeps statuses, status validation and unknown IDs, a meeting without action items;
  - the summary: status and priority/assignee counts, overdue only for past due dates in the spreadsheet time zone (tested in `Pacific/Auckland`), due today not overdue, open items overdue first then by date, nothing created when there is no tracker;
  - the calendar: a day's events with times in the spreadsheet time zone (tested in `America/Los_Angeles`, including an event that is on the next day in UTC), invalid dates, import of title/date/times/location, guests appended with names from email addresses, room resources and duplicates skipped, rows inserted when the section is full without breaking later sections, agenda topics from an HTML list and from an `Agenda:` line, the right instance of a recurring event, a missing event;
  - settings: defaults, values saved by 1.0.0, validation, saved values used by the email draft and by sending, reset;
  - every sidebar endpoint returns data `google.script.run` can deliver.

## Our January bugs checked against the owner's version

26 bugs were recorded in the January review (line numbers of the original in the "Where" column). Against the owner's version: **3 were already fixed (#1, #7, #20), 1 was partly fixed (#24: the menu type), 22 were still present**; #4 was fixed only for the PDF export. All are fixed in the final code.

| # | Where (original) | Symptom | In the owner's version | Fix here |
|---|---|---|---|---|
| 1 | `Code.gs:125-128` | **Setup Meeting Template cleared the active sheet** and then failed: the template rows have 2 to 5 columns but were written as a 4-column block ("The data has 2 but the range has 4"). The sample sheet's 11 rows were erased and no template was written (reproduced). | fixed (`Code.gs:67-150`): rows padded to 5 columns, YES/NO confirmation naming the sheet. It still erases the active sheet when confirmed. | kept the owner's padding; replaced erase-and-confirm with a new sheet, so nothing is ever erased (ours: A new meeting sheet is added; existing sheets are never changed; rows are padded to 5 columns.) |
| 2 | `Code.gs:351, 373, 395, 424-425` | `Paragraph.setBold`, `setItalic` and `setForegroundColor` do not exist: **generating minutes always failed** (the footer runs for every meeting) (reproduced). | present (`Code.gs:369, 391, 413, 442, 443`) | Headings plus `editAsText().setBold/setItalic/setForegroundColor`. |
| 3 | `Code.gs:519` | Emailing called `generateMeetingMinutes()` again: it failed the same way, and otherwise created a second document every time. | present (`Code.gs:530-535`: `emailMeetingMinutes` calls `generateMeetingMinutes()` again) | The latest document is reused while the meeting is unchanged. |
| 4 | `Code.gs:537-545` | Sent one email per attendee with `GmailApp` (restricted full-Gmail scope) and attached the Drive file. | PDF export fixed (`Code.gs:555`); still one `GmailApp.sendEmail` per attendee (`Code.gs:561`), and the manifest lacked the scope `GmailApp` needs | One `MailApp` email to all valid attendees, PDF via `Document.getAs`. |
| 5 | `Code.gs:527`; `Sidebar.html:284` | `{meetingTitle}` and `{meetingDate}` placeholders were never replaced. | present (`Code.gs:545`) | Placeholders (plus `{documentUrl}`) filled in subject and body. |
| 6 | `Sidebar.html:301` | "Attach meeting minutes document" was ignored. | present | Attach-PDF and share options, validated (at least one). |
| 7 | `Sidebar.html:630-637` | **Apply to Meeting Template was simulated**: "Calendar data would be applied to your meeting template". | fixed (`applyCalendarImport`, `Code.gs:652-797`), but see new bug N2 | Real import into the meeting sheet. |
| 8 | `Code.gs:571-578`; `Sidebar.html:241` | Events were looked up by an "event ID from the calendar URL"; that is not the iCalUID `getEventById` needs, so imports could not work. Times used the server's locale (`toLocaleTimeString`). | present (`Code.gs:601` `getEventById(eventId)`, `616-617` `toLocaleTimeString`) | The Calendar tab lists the chosen day's events (spreadsheet time zone) and imports the selected instance. |
| 9 | `Code.gs:709, 763` | Creating the Action Items or Meeting Log sheet made it the active sheet; the next step (which read the active sheet) then read the wrong sheet. | present (`Code.gs:878, 932`) | The active sheet is restored; the sidebar passes the selected meeting sheet. |
| 10 | `Code.gs:470-485` | Extracting again duplicated every item (reproduced); items without an owner were skipped while counted; IDs from `Math.random()` (`Code.gs:788`); due dates stored as JavaScript text; "meeting date" was today. | present (`Code.gs:486-502, 956-957`) | Deduplicated by meeting, date and task; `AI-0001` IDs; real dates; statuses kept. |
| 11 | `Sidebar.html:229-233` | "Recent Action Items" stayed on "Loading action items..." forever. | present (`Sidebar.html:229-232`) | Open items listed with a status dropdown (`updateActionItemStatus`). |
| 12 | `Code.gs:661-684` | Overdue compared due dates with the current time (a task due today was overdue); `status.toLowerCase()` failed on non-text statuses; reading the summary created the tracker sheet. | present (`Code.gs:802, 839, 851`) | Dates compared in the spreadsheet time zone; robust status parsing; nothing created on read. |
| 13 | `Code.gs:158, 202-252` | Values were read with `toString()`: dates appeared as `Tue Dec 01 2026 05:00:00 GMT...` (reproduced). | present (`Code.gs:192-270` `toString()`) | Display values (the sheet's format) plus raw dates where needed. |
| 14 | `Code.gs:208, 232, 240` | Attendees without email, decisions without context and action items without owner were dropped from the minutes. | present (`Code.gs:228, 252, 260`) | Kept. |
| 15 | `Code.gs:83, 87`; `Code.gs:114-117` | The template's date was text in the server's time zone, and placeholder texts (`Regular/Planning/Review/Other`, `High/Medium/Low`) ended up in the minutes. | present (`Code.gs:89, 93, 120-123`) | A real date in the spreadsheet time zone; dropdown validations with defaults. |
| 16 | `Code.gs:283, 422` | Document name and footer used today's date and the server's locale/time zone. | present (`Code.gs:301, 440`) | Meeting date; footer in the spreadsheet time zone. |
| 17 | `Code.gs:427-430` | `getUrl()`/`getId()` were called after `saveAndClose()`. | present (`Code.gs:445-448`) | Read before closing. |
| 18 | `Sidebar.html:425-428` | "Check Template Status" said the template was ready for any sheet (`result.data` is always set). | present (`Sidebar.html:427-436`) | Checks for a meeting sheet and reports missing title/attendees. |
| 19 | `Sidebar.html:389` | `switchTab` used the global `event`; `applyCalendarImport` called it from code and marked the clicked button as a tab. | present (`Sidebar.html:391`) | Tabs use `data-tab`. |
| 20 | `Sidebar.html:468-480, 585-596, 646-647, 751` | Meeting titles, attendees, assignees, priorities and messages were inserted with `innerHTML` unescaped. | fixed (`escapeHtml` added at the sites) | `escapeHtml` and `textContent`. |
| 21 | `Sidebar.html:526-531` | The progress steps never changed (`updateProgressStep(3)` did nothing). | present (`Sidebar.html:513, 531`) | Steps reflect details, generated document and email. |
| 22 | `Sidebar.html:539-544` | "Share" used `navigator.clipboard`, blocked in the sidebar, with no error handling. | present (`Sidebar.html:546`) | Share with Attendees gives view access. |
| 23 | `Sidebar.html:330-360, 273` | Template style, time zone, calendar toggle, reminders and auto-import settings were saved but never used. | present (`Sidebar.html:329-345`, `Code.gs` default settings with `timezone: 'America/New_York'`) | Removed (see CHANGELOG). |
| 24 | `Code.gs:19, 39-57` | The menu used `createMenu`; every menu item opened the Setup tab. | `createAddonMenu()` fixed (`Code.gs:19`); every item still opens the sidebar on the Setup tab (`Code.gs:40-56`) | `createAddonMenu()`; items open their tab. |
| 25 | `Sidebar.html:8-9, 92` | Fonts and icons were loaded from Google Fonts; when blocked the icon names showed as text ("table_chartSetup Meeting Template"). | present (`Sidebar.html:8-9`) | System fonts and emoji. |
| 26 | `Code.gs:774` | Logged the user's email address (needed an extra scope). | present (`Code.gs:943`) | Not recorded. |

## The owner's version: what changed from the original and what became of it

The owner's changes (found by diffing the owner's folder against the January original) and their fate:

| Owner's change | Result |
|---|---|
| `createAddonMenu()`, manifest with V8 and Stackdriver | kept |
| `setupMeetingTemplate`: rows padded to 5 columns; `confirmDestructiveSetup_` asks before erasing the active sheet | the padding fix is kept (the template is still 5 columns wide). Erase-after-confirmation is replaced by **New Meeting Sheet**, which adds a sheet and never erases anything (a safer flow that makes the confirmation unnecessary); `confirmDestructiveSetup_` was removed with it. The owner's checker `run.js` (setup twice answering NO) passes. |
| PDF export with `getAs(MimeType.PDF)` instead of `getBlob()` | kept (`Document.getAs`); the file no longer goes through `DriveApp` |
| `applyCalendarImport(eventId)`: a real import of calendar details into the template | kept as a real import (`importCalendarEvent`), but events are picked from the day's list because an "event ID from the calendar URL" is not the ID `CalendarApp.getEventById` takes. Existing attendees and agenda rows are no longer overwritten (new bug N2). The free-text Event ID field was removed for that reason. |
| `escapeHtml` and `label for` attributes in the sidebar | kept |
| Result and error messages for a cancelled setup | no longer needed (nothing can be cancelled) |
| Manifest scopes `spreadsheets.currentonly`, `container.ui`, `documents`, `gmail.send`, `drive.readonly`, `calendar.readonly`, `userinfo.email` | replaced by the scopes the code needs: `spreadsheets.currentonly`, `container.ui`, `documents`, `script.send_mail`, `calendar` (see N1). `userinfo.email`, `drive.readonly` and `gmail.send` are no longer needed: the user's email is not read, DriveApp is not used, MailApp replaces GmailApp. |

Functions of the owner's `Code.gs` that were renamed or removed, and why: `importFromCalendar` and `applyCalendarImport` (now `getCalendarEvents` and `importCalendarEvent`, see above), `getOrCreateActionItemsSheet` (`getActionItemsSheet_`, no longer creates a sheet when reading), `createDefaultEmailBody` (`defaultEmailBody_`), `logMeetingAction` (`logMeetingAction_`, no email address), `findMeetingSections_`, `nextMeetingSectionIndex_` and `meetingSectionDataStart_` (replaced by `findSections_`), `generateActionItemId` (IDs are `AI-0001`...), `getUiSafe_`, `confirmDestructiveSetup_` and `getCurrentSheetInfo` (unused). No owner feature that worked was removed.

## New bugs found in the owner's version

| # | Where (owner's file:line) | Symptom | Fix |
|---|---|---|---|
| N1 | `appsscript.json` | The manifest did not request the scopes the code needs: `GmailApp` needs `https://mail.google.com/` (restricted), `DriveApp` needs `drive.file`, `CalendarApp` needs `calendar`; the listed `gmail.send`, `drive.readonly`, `calendar.readonly` do not cover them, so emailing, PDF export and calendar import fail with an authorization error in Google Sheets (the owner's scope checker accepts `gmail.send` for `GmailApp`, which Google does not). Four scopes were also requested that nothing used. | `MailApp` with `script.send_mail`, `DocumentApp` for the PDF, `calendar` for `CalendarApp`; no restricted scope |
| N2 | `Code.gs:652-797` `applyCalendarImport` | The import wrote the guests over the first attendee rows (`setValues` on rows that already held attendees) and the agenda over the first agenda rows, so attendees typed before the import were lost; the details block was read with `getValues` and written back, flattening formulas. | Guests go into the empty rows (rows are inserted when the section is full), people already listed are skipped, only the cells of the event are written |
| N3 | `appsscript.json`, `Code.gs:971, 986` | `"timeZone": "Africa/Lagos"` and a default setting `timezone: 'America/New_York'` that nothing used | `Etc/UTC` in the manifest; all dates use the spreadsheet's time zone; the setting was removed |

## Features ported / kept

Everything the January review added (see CHANGELOG): meeting sheet selector and New Meeting Sheet, calendar day list and import, formatted Google Docs minutes, email with PDF/share options and placeholders, action item tracker with IDs and status updates, meeting log, validated settings, Help dialog. From the owner's version: the add-on menu, the 5-column template, the PDF export, the calendar import into the sheet, the escaping and labels, and the sections found by title.

## The owner's checkers

Run on the final `src/` (copied to a scratch layout, one argument `root`, and `root Project` for the execution checkers):

- `wiring`, `smoke`, `xss`, `honesty`, `callgraph`, `scopes`, `apisig`, `run`, `injection`, `silent`, `stub`, `tz`, `addon`: no findings (`run`: 8 functions executed, 0 errors; `silent`: 5 menu items give feedback or do work; `scopes`: every project declares exactly the scopes its code needs).
- `ux`: one finding, `.action-status` at 10 px; fixed (11 px).
- `dead`: `parseMeetingData` is unreachable from the sidebar (the sidebar uses `getMeetingOverview`, which reads the same data). It is the owner's public parsing function, the unit tests use it, so it was kept.
- `idtest`, `crud`, `formula`, `undo`, `finance`, `logic`, `locale`, `blast`, `preview`: found nothing they could exercise.
- Where the checkers and ours differ: the owner's `scopes.js` accepts `gmail.send` for `GmailApp`. Apps Script's `GmailApp.sendEmail` needs `https://mail.google.com/`; `MailApp.sendEmail` works with `script.send_mail`, which is what the final code uses.

## Known limitations

- Minutes documents are created in the root of your Google Drive.
- Calendar import reads your default calendar only. MeetScribe requests the `calendar` scope that `CalendarApp` needs (the owner's manifest asked for `calendar.readonly`, which `CalendarApp` does not accept), although it only reads events. It is a sensitive scope, not a restricted one.
- Sections are found by their titles in column A; renaming a section title hides it from MeetScribe.
- Times you type are shown as formatted in the sheet; times imported from Google Calendar are written as text (`HH:mm` in the spreadsheet time zone).
- The tests use recording fakes for Google Docs and Calendar; real document formatting, PDF export, sharing and calendar data need the manual checks below.
- Mock limitations worked around in the tests: the mock's DocumentApp keeps no content and its calendars have no events (replaced by `test/fakes.mjs`); the mock's `zonedDate` helper needs all six date parts.

## Manual checklist for real Google Sheets

1. Install the test deployment; check that **Extensions > MeetScribe** shows all items before authorizing.
2. With data in Sheet1, choose **New Meeting Sheet**: a sheet "Meeting YYYY-MM-DD" appears; Sheet1 is unchanged. Run it again: "(2)".
3. Fill in a meeting (two attendees with email, one without, an agenda item, a decision, two action items with a due date in the past and one in the future).
4. **Calendar Integration**: pick a day with a meeting that has guests and an "Agenda: a, b" line; Apply: the title, date, times, location, guests and agenda appear in the sheet.
5. **Generate Minutes**: open the document; check the title, headings, lists, action table and footer time.
6. **Email Minutes** with the PDF and sharing: one email arrives at both addresses with the PDF; the attendees can open the document. Send again without changes: no new document; change a cell and send: a new document.
7. Enter an invalid address and send: an error lists it and nothing is sent.
8. **Track Action Items**: Extract twice; the Action Items sheet has each task once; the past-due item is marked overdue; change a status from the sidebar and check the sheet.
9. **Settings**: set a subject with `{meetingTitle}` and turn on automatic email; generate again and check the email.
10. (WAVES.md) Run **New Meeting Sheet** on a spreadsheet with data (it never worked before the owner's fix and must not change existing sheets), then email the minutes as a PDF and open the attachment.
11. Check that the authorization screen lists the five scopes of the manifest and nothing about reading your mail, Drive files or your email address.
