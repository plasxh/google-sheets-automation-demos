const NBP_URL = 'https://api.nbp.pl/api/exchangerates/tables/A/?format=json';
const CURRENCIES = ['USD', 'EUR', 'GBP', 'CHF', 'UAH', 'CZK', 'JPY', 'CAD'];

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Exchange rates')
    .addItem('Update rates now', 'updateRates')
    .addItem('Schedule daily update (8:00)', 'scheduleDaily')
    .addItem('Remove schedule', 'removeSchedule')
    .addToUi();
}

function updateRates() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let message;
  try {
    const resp = UrlFetchApp.fetch(NBP_URL, { muteHttpExceptions: true });
    if (resp.getResponseCode() !== 200) {
      throw new Error('NBP API returned HTTP ' + resp.getResponseCode());
    }
    const table = JSON.parse(resp.getContentText())[0];
    const wanted = table.rates.filter(r => CURRENCIES.indexOf(r.code) !== -1);
    if (wanted.length === 0) throw new Error('No matching currencies in the response.');

    const sheet = ss.getSheetByName('Rates') || ss.insertSheet('Rates');
    sheet.clear();
    const rows = [['Code', 'Currency', 'Rate (PLN)', 'Rate date']];
    wanted.forEach(r => rows.push([r.code, r.currency, r.mid, table.effectiveDate]));
    sheet.getRange(1, 1, rows.length, 4).setNumberFormat('@');
    sheet.getRange(1, 1, rows.length, 4).setValues(rows);
    sheet.getRange(2, 3, rows.length - 1, 1).setNumberFormat('0.0000');
    sheet.getRange(1, 1, 1, 4).setFontWeight('bold').setBackground('#d9e8f5');
    sheet.autoResizeColumns(1, 4);
    sheet.getRange(rows.length + 2, 1).setValue(
      'Source: National Bank of Poland, table ' + table.table + ' no. ' + table.no +
      '. Updated: ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm'));

    appendHistory(ss, wanted, table.effectiveDate);
    message = 'Updated ' + wanted.length + ' rates for ' + table.effectiveDate + '.';
  } catch (err) {
    message = 'Update failed: ' + err.message;
    logError(ss, err.message);
  }
  try {
    SpreadsheetApp.getUi().alert(message);
  } catch (e) {
    // Running from a trigger: no UI available.
  }
}

function appendHistory(ss, rates, date) {
  const hist = ss.getSheetByName('History') || ss.insertSheet('History');
  if (hist.getLastRow() === 0) {
    hist.getRange('A:A').setNumberFormat('@');
    hist.getRange(1, 1, 1, 3).setValues([['Rate date', 'Code', 'Rate (PLN)']])
      .setFontWeight('bold').setBackground('#d9e8f5');
  }
  const existing = hist.getLastRow() > 1
    ? hist.getRange(2, 1, hist.getLastRow() - 1, 2).getValues().map(r => r[0] + '|' + r[1])
    : [];
  const fresh = rates
    .filter(r => existing.indexOf(date + '|' + r.code) === -1)
    .map(r => [date, r.code, r.mid]);
  if (fresh.length) {
    hist.getRange(hist.getLastRow() + 1, 1, fresh.length, 3).setValues(fresh);
    hist.getRange(2, 3, hist.getLastRow() - 1, 1).setNumberFormat('0.0000');
    hist.autoResizeColumns(1, 3);
  }
}

function logError(ss, text) {
  const log = ss.getSheetByName('Errors') || ss.insertSheet('Errors');
  log.appendRow([new Date(), text]);
}

function scheduleDaily() {
  removeTriggers();
  ScriptApp.newTrigger('updateRates').timeBased().everyDays(1).atHour(8).create();
  SpreadsheetApp.getUi().alert('Scheduled: rates will update every day around 8:00.');
}

function removeSchedule() {
  removeTriggers();
  SpreadsheetApp.getUi().alert('Schedule removed.');
}

function removeTriggers() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'updateRates')
    .forEach(t => ScriptApp.deleteTrigger(t));
}
