# Demo 5: Weekly Report by Schedule (Google Apps Script)

A small demo project built to practice Google Apps Script. This is practice work, not client work. All data is made up.

## What it does

Builds a weekly sales report from a list of orders and emails it automatically:

- summarizes the last 7 days: orders, units sold, revenue and revenue per product
- compares them with the previous 7 days
- sends the report as an HTML email
- writes every sent report to a **Report log** sheet
- can run by itself every Monday at 9:00 using a time-driven trigger

## How to use

1. Create a new Google Sheet and open **Extensions > Apps Script**.
2. Paste the contents of `Code.gs`, save, run `onOpen` once and authorize the script.
3. Reload the sheet. A **Weekly report** menu appears.
4. Click **Weekly report > Load sample data**, then **Send report now**. Check your inbox and the **Report log** sheet.
5. Click **Weekly report > Schedule weekly (Monday 9:00)** to send it automatically. **Remove schedule** turns it off.

To use your own data, put orders in a sheet named `Data` with columns: Date, Product, Quantity, Unit price, Total.

## Built with

Google Apps Script (JavaScript), Google Sheets, Gmail, time-driven triggers

## Screenshots

The data:

![Data](demo-5-data.png)

The report log:

![Log](report-log.png)
