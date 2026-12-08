# MeetScribe

**Author:** [Isreal Oyarinde](https://github.com/Primus-Izzy)

## 1. Summary

MeetScribe is a Google Sheets add-on that streamlines the process of generating structured meeting minutes. It allows users to input meeting details, agenda items, discussion points, action items, and decisions directly into a Google Sheet. With a single click, MeetScribe then generates a professional-looking meeting minutes document in Google Docs, ready for sharing or archiving.

## 2. Core Features

*   **Structured Data Entry:**
    *   A dedicated Google Sheet template for capturing meeting information (Date, Attendees, Agenda, Discussion, Decisions, Action Items).
*   **Automated Document Generation:**
    *   Generate a Google Docs meeting minutes document from the data in your Google Sheet.
    *   Uses a customizable Google Docs template with placeholders.
*   **Action Item Tracking:**
    *   Easily extract and track action items, including assignee and due date.
*   **Email Distribution (Optional):**
    *   Option to automatically email the generated meeting minutes to attendees.

## 3. Technical Stack

*   **Backend:** Google Apps Script, using the `DocumentApp` and `DriveApp` services.
*   **Frontend:** A sidebar built with HTML Service for initiating the document generation process and configuring templates.
*   **Templates:** Google Docs will be used for the meeting minutes template.
*   **Data Storage:** All meeting data will be stored in the user's Google Sheet.

## 4. Implementation Roadmap

### Phase 1: Core Document Generation (MVP)
*   Implement the core functionality of generating a Google Docs meeting minutes document from a Google Sheet.
*   Create a simple sidebar UI for triggering the generation.

### Phase 2: Action Item Extraction
*   Add features to automatically extract action items and potentially create a separate action item tracking sheet.

### Phase 3: Email Distribution
*   Implement the email distribution feature.

### Phase 4: Calendar Integration
*   Integrate with Google Calendar to automatically pull meeting details (date, time, attendees) into the meeting minutes sheet.

## 5. Market and Competition

*   **Target Audience:** Teams, project managers, and anyone who regularly conducts meetings and needs to document them efficiently.
*   **Key Competitors:** Dedicated meeting management software (e.g., Fellow, Hugo). Some Google Docs templates for meeting minutes exist, but lack automation.
*   **Competitive Advantage:**
    *   **Simplicity:** Focuses on essential meeting minutes generation without overwhelming features.
    *   **Integration:** Seamlessly integrated with Google Sheets and Google Docs.
    *   **Cost-Effective:** A free alternative to paid meeting management tools.

## 6. Go-To-Market Strategy

*   **Positioning:** "Automate your meeting minutes, focus on the discussion."
*   **Distribution:** Publish on the Google Workspace Marketplace.
*   **Content:** Create tutorials on best practices for meeting management and how MeetScribe can help.

## 7. Technical Feasibility and Quotas

*   The application is technically feasible using Google Apps Script.
*   **Quotas to consider:**
    *   **DocumentApp usage:** The number of documents that can be created per day is limited.
    *   **Email quota:** The number of emails that can be sent per day is limited.
*   **Important Considerations:**
    *   The add-on will rely on the user to input meeting data accurately into the Google Sheet.
    *   The user interface should be designed to be as clear and simple as possible.
