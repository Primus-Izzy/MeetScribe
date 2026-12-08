# MeetScribe

**Capture meetings in Google Sheets and turn them into Google Docs minutes: email them to the attendees, import details from Google Calendar and track the action items.**

**Author:** [Isreal Oyarinde](https://github.com/Primus-Izzy)
Repository: <https://github.com/Primus-Izzy/MeetScribe> · Website: <https://primus-izzy.github.io/MeetScribe/>

## Features

- **Meeting sheets**: **New Meeting Sheet** adds a sheet (named after today's date) with sections for meeting information, attendees, agenda items, discussion points, decisions, action items and the next meeting. Dates and times are formatted, and meeting type, priority and status have dropdowns. Existing sheets are never changed.
- **Minutes in Google Docs**: one click creates a document with a title, the date, time and location, headings for each section, bulleted attendees, numbered agenda items and decisions, and an action item table. Empty sections are left out.
- **Email to attendees**: one email to every attendee with a valid address, with the minutes attached as a PDF and/or shared with them as a Google Doc. The subject and body support `{meetingTitle}`, `{meetingDate}` and `{documentUrl}`; leave the body empty for a standard message listing the decisions, action items and next meeting. Invalid addresses and the daily email quota are checked before anything is sent.
- **Up-to-date documents**: the latest document is reused for email and sharing while the meeting sheet is unchanged; after a change MeetScribe generates a new one.
- **Google Calendar import**: pick a day, choose an event and apply it: title, date, start and end time, location and guests are written into the meeting sheet (room resources and guests already listed are skipped), plus agenda topics from an `Agenda:` line or list in the description.
- **Action item tracking**: copy a meeting's action items to an **Action Items** sheet with readable IDs (`AI-0001`), owners, real due dates, priority and status. Extracting again only adds new items, so statuses you changed are kept. The sidebar shows counts, overdue items (in the spreadsheet's time zone) and open items with a status dropdown.
- **Meeting log** sheet recording when minutes were generated, shared and emailed.
- **Settings** per spreadsheet: default email subject, attach PDF, share the document, and email automatically after generating.
- **Help** dialog with step-by-step instructions.

## Install

**Google Workspace Marketplace:** coming soon.

### Try it from source

**(a) Without any tools**

1. Create a new Google Sheets spreadsheet.
2. Open **Extensions > Apps Script**.
3. In **Project Settings** (gear icon), tick **Show "appsscript.json" manifest file in editor**.
4. For every file in [`src/`](src/), create a file with the same name in the editor and paste its contents:
   `Code.gs` (script file), `appsscript.json` (replace the existing one), and the HTML files `Sidebar`, `Styles` and `Help`
   (**+ > HTML**, enter the name without `.html`).
5. Save, then reload the spreadsheet. The menu appears under **Extensions** (as **MeetScribe** once installed as an add-on; a script added this way may show it under the project's name).
6. The first time you use a menu item, Google asks you to authorize the script.

**(b) With [clasp](https://github.com/google/clasp)** (Node.js 20 or later)

1. Turn on the Apps Script API at <https://script.google.com/home/usersettings>.
2. In this folder run:
   ```bash
   npm install
   npm run deploy -- login
   npm run deploy -- setup
   npm run deploy -- push
   ```
3. Open the project (`npm run deploy -- open`, or <https://script.google.com>) and choose **Deploy > Test deployments > Install**, then open a spreadsheet and use **Extensions > MeetScribe**.

## Usage

1. **Create a meeting sheet:** **Extensions > MeetScribe > New Meeting Sheet** (or **Open Dashboard** and **New Meeting Sheet** on the Setup tab). Fill in the title, date, time and location, the attendees with their email addresses, the agenda, discussion points, decisions, action items and the next meeting. Add rows inside a section if you need more; keep the section titles in column A.
2. **Choose the meeting:** the sidebar's **Meeting sheet** list shows every meeting sheet; all tabs work on the selected one.
3. **Import from Google Calendar (optional):** **Extensions > MeetScribe > Calendar Integration**. Pick the date, click **Find Events**, select the meeting and click **Apply to Meeting Sheet**.
4. **Generate the minutes:** **Extensions > MeetScribe > Generate Minutes**, check the preview and click **Generate Meeting Minutes**. **Open Document** opens the Google Doc; **Share with Attendees** gives them view access.
5. **Email the minutes:** **Extensions > MeetScribe > Email Minutes**. Check the subject, the recipients and the options (attach PDF, share the document), then click **Send Meeting Minutes**. One email goes to all attendees from your account.
6. **Track action items:** **Extensions > MeetScribe > Track Action Items**, click **Extract Action Items**, and change the status of open items from the list (or in the Action Items sheet).
7. **Settings:** **Extensions > MeetScribe > Settings** for the default subject and email options. **Help** explains everything inside Google Sheets.

## Permissions

| Scope | Why |
|---|---|
| `https://www.googleapis.com/auth/spreadsheets.currentonly` | Create meeting sheets, read the meeting data and keep the Action Items and Meeting Log sheets. Only the spreadsheet where you use the add-on. |
| `https://www.googleapis.com/auth/script.container.ui` | Show the MeetScribe menu, sidebar and Help dialog inside Google Sheets. |
| `https://www.googleapis.com/auth/documents` | Create the minutes as a Google Doc, export it as a PDF for the email, and share it with the attendees when you ask. |
| `https://www.googleapis.com/auth/script.send_mail` | Send the minutes email to the attendees, from your account, when you click Send (or after generating, if you turned that on). MeetScribe cannot read your mail. |
| `https://www.googleapis.com/auth/calendar` | Read the events of your default calendar on the day you choose, to import a meeting's details. MeetScribe never creates, changes or deletes events. |

## Privacy

- Meeting data stays in your spreadsheet and your Google account. **No data is sent to any service outside Google.**
- MeetScribe reads your calendar only when you look for events on the Calendar tab, and only the default calendar for the chosen day.
- Minutes documents are created in your Google Drive. They are shared with attendees only when you click **Share with Attendees** or send the email with sharing turned on.
- Emails go only to the attendee addresses in the meeting sheet, from your account, when you send them (or automatically after generating, if you turn that on in Settings).
- Settings and the link to the latest document of each meeting are stored in the spreadsheet's document properties.

## Development

```bash
npm install
npm test          # static checks, runtime smoke tests and unit tests (node:test)
npm run test:ui   # renders the sidebar and Help dialog in headless Chromium and drives them
npm run check     # readable static-check report
```

`npm run test:ui` needs Chromium for Playwright: `npx playwright install chromium`.

Layout:

- `src/` - the add-on: `Code.gs` (menu, meeting sheets, minutes, email, calendar, action items, settings), `Sidebar.html`, `Help.html`, `Styles.html` (shared CSS) and `appsscript.json`.
- `test/` - static, smoke and unit tests (`meetscribe.test.mjs`), and `fakes.mjs` (recording stand-ins for DocumentApp and CalendarApp).
- `test-ui/` - browser tests, including `meetscribe-flows.test.mjs`, which drives a whole meeting from the sidebar.
- `tools/` - the Apps Script mock (`gas-mock`), the static checker, the browser harness and the clasp deploy helper.

There is no `specs/` folder for this add-on; this README describes what it does.

See [TESTING.md](TESTING.md) for the test report and [CHANGELOG.md](CHANGELOG.md) for changes.

## Contributing

Issues and pull requests are welcome on GitHub: <https://github.com/Primus-Izzy/MeetScribe/issues>. Please run `npm test` and `npm run test:ui` before opening a pull request.

## License

MIT - see [LICENSE](LICENSE).
