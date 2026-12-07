# Demo 8: Invoice Generator (Google Apps Script)

A demo project built to practice Google Apps Script. This is practice work, not client work. All data is made up, and the invoice is a demo document, not a legal tax document.

## What it does

Turns a row in a Google Sheet into a finished, emailed PDF invoice:

- you select one or more rows on the **Invoices** sheet and click **Invoices > Generate invoice for selected row(s)**
- the script creates a Google Docs invoice template on first use (no manual setup)
- it fills in the client, description, quantity, price, net amount, VAT and total due
- it exports the invoice to PDF and saves it to a Drive folder called **Invoices (demo)**
- it emails the PDF as an attachment
- it writes the invoice number, the status and the PDF link back to the row
- invoice numbers are sequential (`INV-2026-0001`) and protected by a lock, so two runs can never create the same number
- rows are validated first (client, email format, quantity, price); a bad row gets a red error status and does not stop the other rows
- rows that were already sent are skipped, so nothing is invoiced twice

## Demo mode

`DEMO_MODE` is `true` in the code, so every email goes to the owner of the script instead of the client. Set it to `false` to send to the real client address.

## How to use

1. Create a new Google Sheet and open **Extensions > Apps Script**.
2. Paste the contents of `Code.gs`, save and reload the sheet. An **Invoices** menu appears.
3. Click **Invoices > Load sample data** (the last sample row has an invalid email on purpose).
4. Select the rows and click **Invoices > Generate invoice for selected row(s)**. Authorize the script on the first run (it needs Docs, Drive, Gmail and Sheets).
5. **Invoices > Reset demo** restarts the numbering and rebuilds the template.

## Built with

Google Apps Script (JavaScript), Google Sheets, Google Docs, Google Drive, Gmail, LockService, PropertiesService

## Screenshots

The invoices sheet after generating:

![Sheet](sheet.png)

A generated PDF invoice:

![Invoice](invoice.png)
