# Publishing MeetScribe on the Google Workspace Marketplace

This guide takes MeetScribe from this repository to a public listing on the
[Google Workspace Marketplace](https://workspace.google.com/marketplace). Steps 1 to 3 are done once
per Google account; the rest once per add-on. Google's reference:
[Publish an add-on](https://developers.google.com/workspace/add-ons/how-tos/publish-add-on-overview),
[Configure the Marketplace SDK](https://developers.google.com/workspace/marketplace/enable-configure-sdk),
[Create a store listing](https://developers.google.com/workspace/marketplace/create-listing).

**OAuth verification needed:** yes, sensitive-scope verification (free; Google asks for a demo video and it typically takes up to about 10 days).
Check the classification Google shows for each scope on the consent screen's Data Access page; it is authoritative.

## 1. Prepare your computer (once)

1. Install [Node.js](https://nodejs.org) 22 or later and [Git](https://git-scm.com).
2. Turn on the Apps Script API for your Google account: <https://script.google.com/home/usersettings>.
3. In this folder: `npm install`, then `npm run deploy -- login` (opens a browser to sign in).

## 2. Website and domain (once for all add-ons)

The listing needs a homepage, privacy policy, terms of service and support URL. They are already
written for MeetScribe and served by GitHub Pages:

| Page | URL |
|---|---|
| Homepage | https://primus-izzy.github.io/MeetScribe/ |
| Privacy policy | https://primus-izzy.github.io/MeetScribe/privacy.html |
| Terms of service | https://primus-izzy.github.io/MeetScribe/terms.html |
| Support | https://github.com/Primus-Izzy/MeetScribe/issues |

They are published from the `Primus-Izzy.github.io` repository (Settings > Pages > Deploy from
branch `main`, folder `/`). For the OAuth consent screen, Google must see that you own the domain:
in [Google Search Console](https://search.google.com/search-console) add the URL-prefix property
`https://primus-izzy.github.io/`, choose *HTML file* verification, and put the downloaded file in `publish/site-extra/` of
the GSheet-Addons repository (the website is rebuilt from that repository each time it is published,
so a file committed straight to `Primus-Izzy.github.io` would be removed). Once the website has been
published again with the file, press Verify. One verification covers all add-ons.

## 3. Create the Apps Script project

```bash
npm run deploy -- setup
npm run deploy -- push
```

`setup` creates a standalone Apps Script project called "MeetScribe" and writes `.clasp.json`
(keep it; it is ignored by git). To try the add-on before publishing: `npm run deploy -- open`, then
in the Apps Script editor **Deploy > Test deployments > Install**, open any spreadsheet and use
**Extensions > MeetScribe**.

## 4. Google Cloud project

1. In the [Google Cloud console](https://console.cloud.google.com/projectcreate) create a project
   named `meetscribe`. Note its **project number** (Dashboard).
   Publishing needs this *standard* project; the default one Apps Script creates cannot be used.
2. In the Apps Script editor: **Project Settings > Google Cloud Platform (GCP) Project > Change
   project**, paste the project number, and confirm.

## 5. OAuth consent screen (Google Auth Platform)

In the Cloud console open **Google Auth Platform** (formerly *OAuth consent screen*):

- **Branding**: App name `MeetScribe` (50 characters max, must not contain "Google"); user support
  email; app logo `docs/assets/logo-120.png`; app homepage, privacy policy and terms links from the
  table above; authorized domain `primus-izzy.github.io`; developer contact email.
- **Audience**: User type **External**, then **Publish app** so the status is *In production* (an app
  left in *Testing* or set to *Internal* is a common rejection reason).
- **Data access**: add exactly these scopes (the same list as `src/appsscript.json`):

| Scope | What users see | Justification to paste |
|---|---|---|
| `https://www.googleapis.com/auth/calendar` | See, edit, share, and permanently delete all the calendars you can access | Reads the events of the user's default calendar on the day they choose, so a meeting's title, time, location, guests and agenda can be imported. MeetScribe never creates, changes or deletes events. |
| `https://www.googleapis.com/auth/documents` | See, edit, create, and delete your Google Docs documents | Creates the meeting minutes as a Google Doc, exports it as a PDF to attach to the email, and gives the attendees view access when the user asks. |
| `https://www.googleapis.com/auth/script.container.ui` | Display and run third-party web content in prompts and sidebars inside Google applications | Shows the MeetScribe menu, the sidebar and the Help dialog inside Google Sheets. |
| `https://www.googleapis.com/auth/script.send_mail` | Send email as you | Sends the minutes email to the attendee addresses in the meeting sheet, from the user's account, when the user clicks Send (or after generating, if the user turned that on). It cannot read the user's mail. |
| `https://www.googleapis.com/auth/spreadsheets.currentonly` | View and manage the spreadsheet you use the add-on in | Creates meeting sheets, reads the meeting data and keeps the Action Items and Meeting Log sheets. Only the spreadsheet in which the add-on is used. |

- **Verification**: submit the app for verification. Record a short screen video (unlisted YouTube
  link) that shows installing MeetScribe, the consent screen with the scopes above, and each feature
  that uses them.
  You can configure the Marketplace listing while verification is pending, but cannot publish until
  it is approved.

## 6. Google Workspace Marketplace SDK

1. **APIs & Services > Library**: enable **Google Workspace Marketplace SDK**.
2. Create a version to publish:
   ```bash
   npm run deploy -- release "MeetScribe 1.1.0"
   ```
   It prints the **Script ID** and **version number**.
3. Marketplace SDK > **App Configuration**:
   - App visibility: **Public**. This choice is permanent.
   - Installation settings: Individual + Admin install.
   - App integration: **Google Workspace add-on > Editor add-on > Sheets add-on**: enter the Script
     ID and the version number.
   - OAuth scopes: the same scopes as in step 5.
   - Developer information: name, website `https://primus-izzy.github.io/MeetScribe/`, email.
4. Marketplace SDK > **Store Listing**:

| Field | Value |
|---|---|
| App name | MeetScribe |
| Short description (200 characters max) | Capture meetings in a structured sheet, generate the minutes as a Google Doc, email them to attendees, import details from Google Calendar and track action items. |
| Detailed description | the `description` text in `marketplace.json` (copy below) |
| Category | Office applications |
| Application icon 128x128 | `docs/assets/icon-128.png` |
| Application icon 32x32 | `docs/assets/icon-32.png` |
| Card banner 220x140 | `docs/assets/banner-220x140.png` |
| Screenshots (1280x800) | `docs/assets/screenshot-1.png`; add real screenshots from your own spreadsheets too |
| Terms of service URL | https://primus-izzy.github.io/MeetScribe/terms.html |
| Privacy policy URL | https://primus-izzy.github.io/MeetScribe/privacy.html |
| Support URL | https://github.com/Primus-Izzy/MeetScribe/issues |

Detailed description to paste:

```text
MeetScribe turns Google Sheets into a simple meeting notebook. Each meeting gets its own sheet with sections for the meeting details, attendees, agenda, discussion points, decisions, action items and the next meeting, with dropdowns for meeting type, priority and status.

With one click MeetScribe creates the minutes as a Google Doc: a title with the date, time and location, a heading per section, bulleted attendees, numbered agenda items and decisions, and an action item table. Empty sections are left out.

Send the minutes to everyone in one email from your own account, with the document attached as a PDF and/or shared with the attendees. Write your own message or use the standard one, which lists the decisions, action items and the next meeting. Invalid addresses are flagged before anything is sent, and the latest document is reused until the meeting sheet changes.

Import a meeting from Google Calendar by picking the day and the event: the title, date, times, location and guests are filled in, plus agenda topics from the event description.

Action items are copied to a tracking sheet with readable IDs, owners, due dates, priority and status. The sidebar shows what is open and overdue and lets you update the status. Everything stays in your spreadsheet and your Google account.

Features:
- Meeting sheet template with sections for details, attendees, agenda, discussion, decisions, action items and next meeting
- Minutes generated as a formatted Google Doc with headings, lists and an action item table
- One email to all attendees with the minutes as a PDF and/or a shared Google Doc
- Email subject and body placeholders and a standard summary message
- Import meeting details and guests from Google Calendar
- Agenda topics taken from the calendar event description
- Action item tracker with IDs, due dates, priority, status and overdue detection
- Status updates from the sidebar
- Meeting log of generated, shared and emailed minutes
- Never changes your existing sheets

How to use:
1. Open Extensions > MeetScribe > New Meeting Sheet and fill in the meeting.
2. Optionally open Calendar Integration, pick the day and event, and click Apply to Meeting Sheet.
3. Open Generate Minutes and click Generate Meeting Minutes to create the Google Doc.
4. Open Email Minutes, check the recipients and options, and click Send Meeting Minutes.
5. Open Track Action Items and click Extract Action Items, then update statuses from the list.
6. Set the default email subject and options in Settings.

MeetScribe is free and open source: https://github.com/Primus-Izzy/MeetScribe
```

5. Press **Publish**. Google reviews the listing (and the OAuth verification if needed) and emails
   you the result.

## 7. Releasing updates

```bash
npm test && npm run test:ui
npm run deploy -- release "What changed"
```

Then change the version number on the Marketplace SDK **App Configuration** page and save. Do not
create a new *deployment* for updates; editor add-ons are published by version number.
