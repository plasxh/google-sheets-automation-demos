# Demo 4: Trade Journal (Google Apps Script)

A small demo project built to practice Google Apps Script. This is practice work, not client work. All trades in the sample data are made up.

## What it does

Turns a plain list of trades into a statistics dashboard. Paste trades into the **Trades** sheet (date, symbol, direction, entry, exit, size) and click **Trade journal > Update stats & chart**:

- calculates the profit or loss of every trade (long and short) and a cumulative total
- colors winning trades green and losing trades red
- builds a **Stats** sheet with trade count, win rate, total P/L, average win, average loss, profit factor, best and worst trade
- draws an equity curve chart

The stats use live formulas, so they update when the data changes.

## How to use

1. Create a new Google Sheet and open **Extensions > Apps Script**.
2. Paste the contents of `Code.gs`, save, run `onOpen` once and authorize the script.
3. Reload the sheet. A **Trade journal** menu appears.
4. Click **Trade journal > Load sample trades** to see a demo, or paste your own trades into columns A-F of a sheet named `Trades` and click **Update stats & chart**.

## Built with

Google Apps Script (JavaScript), Google Sheets

## Screenshots

The trades sheet:

![Trades](trades.png.png)

The stats sheet with the equity curve:

![Stats](stats.png.png)
