/**
 * @overview
 * This Google Apps Script automates posting questions from a Google Sheet to a Discord channel
 * via a webhook. It tracks daily posts, logs activity, and sends email notifications
 * for errors or when no more questions are available.
 *
 * @author Novacharter (original base)
 * @version 1.0.0
 *
 * @requires Permissions
 * For this script to run successfully, you will need to grant the following permissions
 * when prompted by Google Apps Script:
 *
 * 1.  **View and manage your Google Spreadsheets**:
 * -   **Why**: The script needs to read question and 'posted' status from your designated Google Sheet,
 * and write 'Yes' back to the 'Posted' column after a question is sent.
 *
 * 2.  **Connect to an external service**:
 * -   **Why**: The script uses `UrlFetchApp.fetch()` to send messages to the Discord webhook URL,
 * which is an external internet service.
 *
 * 3.  **Send email as you**:
 * -   **Why**: The script uses `MailApp.sendEmail()` to send error notifications or alerts
 * (e.g., when no more questions are available) to the `ADMIN_EMAIL` address.
 *
 * 4.  **See, edit, create, and delete all of your Google Drive files**:
 * -   **Why**: The script uses `DriveApp` to create and write to a log file (`DiscordPostLog.txt`)
 * in your Google Drive. This permission allows it to manage that specific file.
 *
 * 5.  **View and manage data in the application that this script is installed in**:
 * -   **Why**: This refers to the script's ability to manage its own properties (`PropertiesService`),
 * which are used to store the `lastDiscordPostDate` to prevent multiple posts on the same day.
 *
 * Once you save the script and try to run `postQuestionToDiscord` for the first time
 * (e.g., from the Apps Script editor's Run menu, or by attaching it to a trigger),
 * you will be guided through the authorization process to accept these permissions.
 *
 * @setup
 * To get this script running in your Google Sheet:
 *
 * 1.  **Google Sheet Setup**:
 * * Create a new Google Sheet or open an existing one.
 * * Ensure you have a sheet named 'Questions' (or update the `SHEET_NAME` constant in the script).
 * * **Column A (or your `QUESTION_COLUMN`)**: This column should contain the questions you want to post.
 * * **Column B (or your `POSTED_COLUMN`)**: This column will be used by the script to mark questions as 'Yes' once they've been posted. You can leave it empty initially; the script will write 'Yes' here.
 * * It's recommended to have **headers** in your first row (e.g., "Question", "Posted"), as the script starts reading data from the second row.
 *
 * 2.  **Open the Apps Script editor**: Go to the Google Sheet you want to use,
 * then click on `Extensions > Apps Script` in the top menu.
 * 3.  **Paste the code**: Delete any existing code (usually a default `function myFunction() {}`)
 * and paste this entire script into the code editor window.
 * 4.  **Save the script**: Click the save icon (floppy disk) or press `Ctrl + S` (Windows) / `Cmd + S` (Mac).
 * 5.  **Configure the Constants**: Go to the `// --- Configuration ---` section at the top of the script
 * and update `SHEET_NAME`, `WEBHOOK_URL`, and `ADMIN_EMAIL` with your specific details.
 * 6.  **Navigate to Triggers**: In the Apps Script editor, look for the "Triggers" icon
 * on the left sidebar (it looks like an alarm clock). Click it.
 * 7.  **Add New Trigger**: Click the "+ Add Trigger" button (bottom right).
 * 8.  **Configure the Trigger**:
 * -   **Choose which function to run**: Select `postQuestionToDiscord`.
 * -   **Choose which deployment should run**: (Usually "Head" for simple projects, or your specific deployment).
 * -   **Select event source**: Choose `Time-driven`.
 * -   **Select type of time-driven trigger**: Choose `Day timer`.
 * -   **Select time of day**: Choose your preferred hour range (e.g., `[7 AM - 8 AM]`).
 * 9.  **Save the Trigger**: Click "Save".
 *
 * This will schedule the `postQuestionToDiscord` function to run once daily within the time window you specify.
 */
function postQuestionToDiscord() {
  // --- Configuration ---
  const SHEET_NAME = 'Questions';         // Name of your Google Sheet
  const QUESTION_COLUMN = 1;              // Column number where questions are (e.g., A is 1)
  const POSTED_COLUMN = 2;                // Column number for the "Posted" status (e.g., B is 2)
  const WEBHOOK_URL = 'Your Webhook Here';  // Replace with your actual webhook URL
  const SCRIPT_PROPERTY_KEY = 'lastDiscordPostDate'; // Key to store the last post date
  const LOG_FILE_NAME = 'DiscordPostLog.txt'; // Name of the log file in Drive

  // --- Email Notification Configuration ---
  const ADMIN_EMAIL = 'your_email@example.com'; // <--- IMPORTANT: CHANGE THIS TO YOUR EMAIL ADDRESS!
  const EMAIL_SUBJECT_ERROR = 'Apps Script Error: Discord Post Failure';
  const EMAIL_SUBJECT_NO_QUESTIONS = 'Apps Script Alert: No More Questions to Post';
  // --- End Configuration ---

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    Logger.log(`Error: Sheet named "${SHEET_NAME}" not found.`);
    try {
      MailApp.sendEmail(ADMIN_EMAIL, EMAIL_SUBJECT_ERROR,
        `Hello,\n\nAn error occurred in your Google Sheet script.\n\nThe sheet named "${SHEET_NAME}" could not be found.\n\nPlease check your sheet name and script configuration.`);
    } catch (mailError) {
      Logger.log('Failed to send critical error email: ' + mailError);
    }
    return;
  }

  const lastRow = sheet.getLastRow();

  if (lastRow === 0) {
    Logger.log('Sheet is completely empty. No questions to process.');
    const emailBody = `Hello,\n\nYour Google Sheet "${SHEET_NAME}" is completely empty. There are no questions to process.\n\nBest regards,\nYour Apps Script`;
    try {
      MailApp.sendEmail(ADMIN_EMAIL, EMAIL_SUBJECT_NO_QUESTIONS, emailBody);
      Logger.log('Empty sheet notification email sent successfully.');
    } catch (mailError) {
      Logger.log('Failed to send "empty sheet" notification email: ' + mailError);
    }
    return;
  }

  const scriptProperties = PropertiesService.getScriptProperties();
  const today = new Date().toDateString();
  const lastPostDate = scriptProperties.getProperty(SCRIPT_PROPERTY_KEY);

  if (lastPostDate === today) {
    Logger.log('A post has already been made today. Skipping.');
    return;
  }

  let questionRow = -1;
  let question = null;
  const postedColumnValues = sheet.getRange(1, POSTED_COLUMN, lastRow).getValues();

  for (let i = 1; i < lastRow; i++) {
    const posted = postedColumnValues[i][0];
    const currentQuestion = sheet.getRange(i + 1, QUESTION_COLUMN).getValue();

    if (posted !== 'Yes' && currentQuestion !== '' && currentQuestion !== null) {
      questionRow = i + 1;
      question = currentQuestion;
      break;
    }
  }

  if (question) {
    // --- START MODIFICATION FOR EMBED ---
    const discordEmbedColor = 16711680; // Example: Decimal value for pure Red (FF0000 in hex)

    const payload = JSON.stringify({
      embeds: [
        {
          title: "📢 Daily Question!",
          description: question,
          color: discordEmbedColor,
          footer: {
            text: "Brought to you by Novacharter"
          },
          timestamp: new Date().toISOString()
        }
      ]
    });
    // --- END MODIFICATION FOR EMBED ---

    const options = {
      method: 'POST',
      contentType: 'application/json',
      payload: payload
    };

    try {
      UrlFetchApp.fetch(WEBHOOK_URL, options);
      Logger.log('Question posted successfully: ' + question);

      let file;
      const files = DriveApp.getFilesByName(LOG_FILE_NAME);
      if (files.hasNext()) {
        file = files.next();
      } else {
        file = DriveApp.createFile(LOG_FILE_NAME, '', MimeType.PLAIN_TEXT);
      }
      file.setContent(question);
      Logger.log("Message written to: " + file.getUrl());

      sheet.getRange(questionRow, POSTED_COLUMN).setValue('Yes');
      Logger.log('Marked question as posted in row: ' + questionRow);

      scriptProperties.setProperty(SCRIPT_PROPERTY_KEY, today);

    } catch (e) {
      Logger.log('Error posting to Discord: ' + e);

      const emailBody = `Hello,\n\nAn error occurred while trying to post a question to Discord from your Google Sheet script.\n\nError details: ${e.toString()}\n\nPlease check the Apps Script logs for more information.\n\nBest regards,\nYour Apps Script`;

      try {
        MailApp.sendEmail(ADMIN_EMAIL, EMAIL_SUBJECT_ERROR, emailBody);
        Logger.log('Error notification email sent successfully.');
      } catch (mailError) {
        Logger.log('Failed to send error notification email: ' + mailError);
      }
    }
  } else {
    Logger.log('No unposted or valid questions found in the sheet.');

    const emailBody = `Hello,\n\nYour Google Sheet script ran, but no unposted or valid questions were found in the sheet "${SHEET_NAME}".\n\nIt might be time to add more questions!\n\nBest regards,\nYour Apps Script`;

    try {
      MailApp.sendEmail(ADMIN_EMAIL, EMAIL_SUBJECT_NO_QUESTIONS, emailBody);
      Logger.log('No questions found notification email sent successfully.');
    } catch (mailError) {
      Logger.log('Failed to send "no questions" notification email: ' + mailError);
    }
  }
}