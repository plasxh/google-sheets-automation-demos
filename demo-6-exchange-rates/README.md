# Demo 6: Exchange Rates Tracker

A Google Sheets automation built with Google Apps Script. It pulls official daily exchange rates from the National Bank of Poland (NBP) API and keeps a clean history, with no manual work after setup.

## What it does

- Fetches table A of average exchange rates from the public NBP API (no API key needed).
- Filters 8 currencies: USD, EUR, GBP, CHF, UAH, CZK, JPY, CAD.
- Writes the current rates to a **Rates** sheet with formatting, source and update time.
- Appends each day's rates to a **History** sheet and skips duplicates, so running the script twice on the same day does not create repeated rows.
- Logs any failure (for example, an HTTP error from the API) to an **Errors** sheet instead of crashing.
- Adds a custom **Exchange rates** menu to the spreadsheet.
- Can schedule itself to update every day around 8:00 using a time-based trigger.

## Screenshots

![Rates sheet with the latest exchange rates](exchange.png)

![Pop-up window after running the update](exchange-rates-tab.png)

## How to use

1. Create a new Google Sheet and open **Extensions > Apps Script**.
2. Paste the contents of `Code.gs` and save.
3. Reload the sheet. A new menu called **Exchange rates** appears.
4. Choose **Update rates now** to fetch rates immediately (approve the permissions on first run).
5. Choose **Schedule daily update (8:00)** to automate it. Use **Remove schedule** to stop.

## Sheets created

| Sheet | Purpose |
| --- | --- |
| Rates | Latest rates for the selected currencies |
| History | One row per currency per date, no duplicates |
| Errors | Timestamped log of failed updates |

## Customising

Change the `CURRENCIES` list at the top of `Code.gs` to track other currencies available in NBP table A.

## Tech

Google Apps Script, `UrlFetchApp`, `SpreadsheetApp`, time-based triggers, NBP Web API.

Data source: National Bank of Poland, https://api.nbp.pl
