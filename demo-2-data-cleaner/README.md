# Demo 2: Data Cleaner (Google Apps Script)

A small demo project built to practice Google Apps Script. This is practice work, not client work.

## What it does

Adds a **Data cleaner** menu to a Google Sheet. **Clean data** takes a messy contact list and writes a cleaned copy to a new sheet called **Cleaned**. The original data is never changed.

- trims extra spaces and fixes name capitalization
- lowercases emails and removes duplicate rows (by email)
- formats Polish phone numbers as `+48 XXX XXX XXX`
- converts dates (`2026-12-03`, `03/12/2026`, `05.12.2026`, `7 Dec 2026`) to `YYYY-MM-DD`; dates with slashes or dots are read as day first
- highlights values it could not fix in red, so a person can check them
- shows a summary: rows in, rows out, duplicates removed, cells to check

## How to use

1. Create a new Google Sheet and open **Extensions > Apps Script**.
2. Paste the contents of `Code.gs`, save, run `onOpen` once and authorize the script.
3. Reload the sheet. Use **Data cleaner > Load messy sample data** to try it, or paste your own data into columns A-D (Name, Email, Phone, Date).
4. Click **Data cleaner > Clean data**.

## Built with

Google Apps Script (JavaScript), Google Sheets

## Before and after

![Before](before.png.png)

![After](after.png.png)
