# Changelog

## 1.1.0 - 2026-12-08

This version is built on the owner's August 2026 version (add-on menu, manifest, padded template, PDF export, calendar import into the sheet) and adds the fixes and features of the independent January review.

### Fixed

- **Setup Meeting Template erased the active sheet** (`sheet.clear()`) and then failed anyway, because the template rows had different lengths. The owner's version fixed the crash and asked before erasing; it now adds a new meeting sheet and never erases or changes existing sheets, so no confirmation is needed.
- **Generating minutes always failed**: the document code called `setBold`, `setItalic` and `setForegroundColor` on paragraphs, which Google Docs paragraphs do not have. Formatting now uses `editAsText()` and headings.
- Emailing the minutes also always failed (it generated a new document first, with the same error), created a second document each time, and sent one email per attendee through Gmail with full mailbox access. It now sends one email with `MailApp`, reuses the latest document while the sheet is unchanged, and fills in `{meetingTitle}` and `{meetingDate}` (which were shown literally).
- The "Attach meeting minutes document" option was ignored; the Share button only copied the link (blocked in the sidebar). Attaching a PDF and sharing the document with the attendees now work.
- **Apply to Meeting Template** (Calendar) did not apply anything ("Calendar data would be applied..."). Importing now writes the event into the meeting sheet, into the empty rows of the Attendees and Agenda sections (the owner's import wrote over the first attendee rows). Events were found by an "event ID from the calendar URL", which is not the ID Apps Script needs; you now pick the event from the day's list.
- Creating the Action Items or Meeting Log sheet switched the active sheet, so the next step read the wrong sheet. The user's sheet is kept, and the sidebar works on the meeting sheet you select.
- Extracting action items again duplicated all of them; items without an owner were skipped while being counted; IDs used `Math.random()`; due dates were stored as long JavaScript text and the "meeting date" was today's date. Items are now added once with readable IDs (`AI-0001`), real due dates and the meeting's date, and statuses changed in the tracker are kept.
- The "Recent Action Items" list never loaded. Open items are listed (overdue first) with a status dropdown.
- Overdue items were computed against the current time in the server's time zone (a task due today counted as overdue); they now use dates in the spreadsheet's time zone.
- Dates and times read from the sheet appeared as `Tue Dec 01 2026 05:00:00 GMT...`; the document title and footer used today's date in the server's time zone. Everything now uses the values as displayed in the sheet and the spreadsheet's time zone.
- Attendees without an email address, decisions without a context and discussion points without key points were dropped from the minutes.
- "Check Template Status" reported "Template is ready" for any sheet; the template placeholder texts (`Regular/Planning/Review/Other`, `High/Medium/Low`) ended up in the minutes.
- Text typed by users that starts with `=`, `+`, `-` or `@` is stored as text in the tracker and log.
- The sidebar inserted meeting titles, attendees and assignees into the page without escaping; tab switching relied on the browser's global `event` (and broke when switched from code); the progress steps never changed; messages appeared at the bottom of the sidebar.
- Menu items opened the sidebar on the Setup tab whatever you chose; the menu used `createMenu`.

### Added

- Meeting sheet selector in the sidebar, and **New Meeting Sheet** in the menu.
- Calendar tab: pick a day, see its events (in the spreadsheet's time zone), and import one, including guests (room resources and duplicates skipped) and agenda topics from the description.
- Minutes documents with a title and subtitle, section headings, bulleted attendees, numbered agenda items and decisions, an action item table and a footer.
- Email options: attach as PDF, share the Google Doc, custom body with placeholders, a standard message with decisions, action items and the next meeting; checks for invalid addresses and the daily quota.
- Action item status changes from the sidebar; dropdowns for priority and status in the meeting and tracker sheets.
- Help dialog with real instructions, `appsscript.json` with the narrowest scopes, unit tests and browser tests.

### Changed

- Email is sent with `MailApp` (`script.send_mail` scope) instead of `GmailApp` (full Gmail access, a restricted scope). The manifest requests exactly the scopes the code uses (the owner's manifest lacked the scopes `GmailApp`, `DriveApp` and `CalendarApp` need and listed four that nothing used); the manifest time zone is `Etc/UTC`.
- No Drive scope is needed any more (documents are created and exported through DocumentApp); the user's email address is no longer read or logged.
- Settings: default email subject, attach PDF, share the document, and email automatically after generating. Settings saved by 1.0.0 keep their subject and automatic email choice.
- The sidebar no longer loads fonts and icons from Google Fonts.

### Removed

- The "Document Template Style", "Timezone", "Enable Google Calendar integration" and "Send action item reminders" settings: none of them did anything. The spreadsheet's time zone is used, and calendar import is always available on its tab.
- The "Auto-import meeting details when available" checkbox, which did nothing.
- Unused code (`getCurrentSheetInfo`, `generateActionItemId`).

## 1.0.0

- Original release: sidebar with Setup, Generate, Actions, Calendar, Email and Settings tabs; meeting template in the active sheet; Google Docs minutes; action item tracking sheet; email to attendees; calendar import by event ID.
