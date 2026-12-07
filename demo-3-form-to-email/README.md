# Demo 3: Form to Sheet to Email (Google Apps Script)

A small demo project built to practice Google Apps Script. This is practice work, not client work.

## What it does

One menu click creates a Google Form and connects it to the spreadsheet. After that, every submission is handled automatically:

- the answer is saved as a new row in the sheet
- the sender gets a confirmation email with a copy of their message
- a **Status** column records whether the email was sent (with date and time) or what error happened

## How to use

1. Create a new Google Sheet and open **Extensions > Apps Script**.
2. Paste the contents of `Code.gs`, save, run `onOpen` once and authorize the script.
3. Reload the sheet. A **Form demo** menu appears.
4. Click **Form demo > Set up form and trigger**. The form link is shown in a dialog (authorize again for Forms and Mail).
5. Open the form, send a test answer with your own email address.
6. Check your inbox and the **Status** column in the responses sheet.

Emails are sent from the Google account that owns the script, so Gmail sending limits apply.

## Built with

Google Apps Script (JavaScript), Google Sheets, Google Forms, Gmail

## Screenshots

The confirmation email:

![Email](email.png.png)

The responses sheet with the Status column:

![Sheet](sheet.png.png)
