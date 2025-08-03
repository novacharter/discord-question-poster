# Discord Question Poster – Powered by Google Apps Script

Automate daily question posts from a Google Sheet to a Discord channel using rich embed formatting, error notifications, and activity logging. Built by Novacharter to streamline community engagement with style and precision.

## Features

- Daily posting to Discord via webhook
- Embed-style formatting with title, color, timestamp, and footer
- Sheet-based tracking of questions and posted status
- Email alerts for errors or when no questions are available
- Google Drive logging of posted messages
- Duplicate post prevention using script properties

## Setup Instructions

### 1. Prepare Your Google Sheet

- Create or open a sheet named `Questions`
- Column A: Add the questions you want posted
- Column B: Leave blank – the script will mark posted questions with `Yes`
- Add headers in Row 1 (e.g., "Question", "Posted")

### 2. Add Script to Apps Script Editor

- In your Google Sheet, go to `Extensions > Apps Script`
- Delete any placeholder code and paste in the contents of `Code.gs`
- Save the project

### 3. Configure Constants

Update these lines in the script:

```javascript
const SHEET_NAME = 'Questions';
const WEBHOOK_URL = 'Your Discord Webhook URL';
const ADMIN_EMAIL = 'your_email@example.com';
```

### 4. Create a Trigger

- In the Apps Script editor, click the clock icon to open the "Triggers" menu
- Add a new time-driven trigger for `postQuestionToDiscord`
- Set it to run daily during your desired hour block (e.g., 7–8 AM)
- Save and authorize when prompted

## Permissions Required

This script will request access to:

- View and manage your Google Sheets
- Connect to an external service (Discord webhook)
- Send email notifications
- Write to your Google Drive (for logs)
- Manage its own script properties

You will be guided through these permissions when you first run or schedule the script.

## License

This project is licensed under the MIT License. You are free to use, modify, and distribute it with proper attribution.
