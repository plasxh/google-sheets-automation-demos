# Demo 7: Data Entry Sidebar (Google Apps Script)

A small demo project built to practice Google Apps Script. This is practice work, not client work. All data is made up.

## What it does

Adds a form in a sidebar next to the sheet, so people can enter data without typing into raw cells:

- opens from the **Data entry** menu as a sidebar built with HTML, CSS and JavaScript
- checks the input (required client, amount above 0, real calendar date, known category) and shows a clear message when something is wrong
- adds a new row to an **Entries** sheet and formats it
- shows the total for the current month and the last 5 entries right in the sidebar
- stores text as plain text, so nothing typed into the form can be run as a formula

## How to use

1. Create a new Google Sheet and open **Extensions > Apps Script**.
2. Paste the contents of `Code.gs`, save, run `onOpen` once and authorize the script.
3. Reload the sheet. A **Data entry** menu appears.
4. Click **Data entry > Open entry form**, fill in the form and click **Add entry**.

The **Entries** sheet is created automatically on first use.

## Built with

Google Apps Script (JavaScript), HtmlService, Google Sheets

## Screenshots

The sidebar form:

![Sidebar](sidebar.png)
