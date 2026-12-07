/**
 * Demo 5: Weekly Report by Schedule
 * Demo project built to practice Google Apps Script. All data is made up.
 * Summarizes the last 7 days of orders from the "Data" sheet, compares them
 * with the previous 7 days, emails the report and logs it. A time-driven
 * trigger can send it automatically every Monday at 9:00.
 */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Weekly report')
    .addItem('Load sample data', 'loadSampleData')
    .addItem('Send report now', 'sendReportNow')
    .addItem('Schedule weekly (Monday 9:00)', 'scheduleWeekly')
    .addItem('Remove schedule', 'removeSchedule')
    .addToUi();
}

function loadSampleData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Data') || ss.insertSheet('Data');
  sheet.clear();

  const products = ['Notebook', 'Pen', 'Folder', 'Marker'];
  const prices = { Notebook: 3.5, Pen: 1.2, Folder: 2.0, Marker: 1.8 };
  const now = new Date();
  const rows = [['Date', 'Product', 'Quantity', 'Unit price', 'Total']];
  for (let i = 27; i >= 0; i--) {
    const day = new Date(now.getFullYear(), now.getMonth(), now.getDate() - Math.floor(i / 2));
    const product = products[(i * 3) % 4];
    const qty = ((i * 7) % 9) + 1;
    const r = rows.length + 1;
    rows.push([day, product, qty, prices[product], '=C' + r + '*D' + r]);
  }
  sheet.getRange(1, 1, rows.length, 5).setValues(rows);
  sheet.getRange(1, 1, 1, 5).setFontWeight('bold').setBackground('#d9e8f5');
  sheet.getRange(2, 1, rows.length - 1, 1).setNumberFormat('yyyy-mm-dd');
  sheet.getRange(2, 4, rows.length - 1, 2).setNumberFormat('0.00');
  sheet.autoResizeColumns(1, 5);
  ss.setActiveSheet(sheet);
}

function sendReportNow() {
  const result = sendWeeklyReport();
  SpreadsheetApp.getUi().alert(result);
}

// Called by the trigger and by the menu. Returns a short status message.
function sendWeeklyReport() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const data = ss.getSheetByName('Data');
  if (!data || data.getLastRow() < 2) return 'No data found. Use "Load sample data" first.';

  const rows = data.getDataRange().getValues().slice(1);
  const today = new Date();
  const thisStart = new Date(today.getFullYear(), today.getMonth(), today.getDate() - 6);
  const prevStart = new Date(today.getFullYear(), today.getMonth(), today.getDate() - 13);
  const end = new Date(today.getFullYear(), today.getMonth(), today.getDate() + 1);

  const thisWeek = summarize(rows, thisStart, end);
  const prevWeek = summarize(rows, prevStart, thisStart);

  const change = prevWeek.revenue > 0
    ? ((thisWeek.revenue - prevWeek.revenue) / prevWeek.revenue * 100).toFixed(1) + '%'
    : 'n/a';
  const tz = Session.getScriptTimeZone();
  const period = Utilities.formatDate(thisStart, tz, 'yyyy-MM-dd') + ' to ' +
                 Utilities.formatDate(today, tz, 'yyyy-MM-dd');

  const productRows = Object.keys(thisWeek.byProduct)
    .sort((a, b) => thisWeek.byProduct[b] - thisWeek.byProduct[a])
    .map(p => '<tr><td style="padding:4px 12px">' + p + '</td><td style="padding:4px 12px;text-align:right">' +
              thisWeek.byProduct[p].toFixed(2) + '</td></tr>')
    .join('');

  const html =
    '<h2>Weekly sales report</h2>' +
    '<p>Period: ' + period + '</p>' +
    '<ul>' +
    '<li>Orders: <b>' + thisWeek.orders + '</b></li>' +
    '<li>Units sold: <b>' + thisWeek.units + '</b></li>' +
    '<li>Revenue: <b>' + thisWeek.revenue.toFixed(2) + '</b></li>' +
    '<li>Change vs previous 7 days: <b>' + change + '</b></li>' +
    '</ul>' +
    '<table style="border-collapse:collapse"><tr><th style="padding:4px 12px;text-align:left">Product</th>' +
    '<th style="padding:4px 12px;text-align:right">Revenue</th></tr>' + productRows + '</table>' +
    '<p style="color:#777">Automatic report from a demo project.</p>';

  const to = Session.getEffectiveUser().getEmail();
  MailApp.sendEmail({ to: to, subject: 'Weekly sales report: ' + period, htmlBody: html, name: 'Report Bot' });

  const log = ss.getSheetByName('Report log') || ss.insertSheet('Report log');
  if (log.getLastRow() === 0) {
    log.getRange(1, 1, 1, 5).setValues([['Sent at', 'Period', 'Orders', 'Revenue', 'Change vs previous']])
      .setFontWeight('bold').setBackground('#d9e8f5');
  }
  log.appendRow([new Date(), period, thisWeek.orders, thisWeek.revenue, change]);
  log.autoResizeColumns(1, 5);
  return 'Report sent to ' + to + '.';
}

function summarize(rows, from, to) {
  const out = { orders: 0, units: 0, revenue: 0, byProduct: {} };
  rows.forEach(r => {
    const d = r[0];
    if (!(d instanceof Date) || d < from || d >= to) return;
    out.orders++;
    out.units += Number(r[2]) || 0;
    const total = Number(r[4]) || 0;
    out.revenue += total;
    out.byProduct[r[1]] = (out.byProduct[r[1]] || 0) + total;
  });
  return out;
}

function scheduleWeekly() {
  removeTriggers();
  ScriptApp.newTrigger('sendWeeklyReport')
    .timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(9).create();
  SpreadsheetApp.getUi().alert('Scheduled: the report will be emailed every Monday around 9:00.');
}

function removeSchedule() {
  removeTriggers();
  SpreadsheetApp.getUi().alert('Schedule removed.');
}

function removeTriggers() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'sendWeeklyReport')
    .forEach(t => ScriptApp.deleteTrigger(t));
}
