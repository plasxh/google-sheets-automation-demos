/**
 * Demo 4: Trade Journal
 * Demo project built to practice Google Apps Script. All trades are made up.
 * Paste trades into the "Trades" sheet (columns A-F) and click
 * "Update stats & chart": the script fills P/L, builds a "Stats" sheet with
 * win rate, profit factor and more, and draws an equity curve.
 */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Trade journal')
    .addItem('Load sample trades', 'loadSampleTrades')
    .addItem('Update stats & chart', 'refreshStats')
    .addToUi();
}

function getOrCreateSheet(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function loadSampleTrades() {
  const sheet = getOrCreateSheet('Trades');
  sheet.clear();
  const data = [
    ["Date", "Symbol", "Direction", "Entry", "Exit", "Size"],
    ["2026-11-02", "AAPL", "Long", 185.20, 188.40, 20],
    ["2026-11-03", "TSLA", "Short", 242.10, 238.00, 10],
    ["2026-11-04", "MSFT", "Long", 410.50, 406.20, 5],
    ["2026-11-05", "NVDA", "Long", 132.40, 137.90, 15],
    ["2026-11-06", "AAPL", "Short", 189.00, 190.30, 20],
    ["2026-11-09", "TSLA", "Long", 236.50, 244.80, 10],
    ["2026-11-10", "MSFT", "Short", 412.00, 408.50, 5],
    ["2026-11-11", "NVDA", "Long", 138.20, 135.10, 15],
    ["2026-11-12", "AAPL", "Long", 186.90, 189.70, 20],
    ["2026-11-13", "TSLA", "Short", 246.00, 251.20, 10],
    ["2026-11-16", "MSFT", "Long", 405.00, 411.30, 5],
    ["2026-11-17", "NVDA", "Short", 140.50, 136.80, 15],
    ["2026-11-18", "AAPL", "Long", 188.10, 187.20, 20],
    ["2026-11-19", "TSLA", "Long", 240.20, 247.60, 10],
    ["2026-11-20", "MSFT", "Short", 414.50, 410.00, 5],
    ["2026-11-23", "NVDA", "Long", 136.00, 141.20, 15],
    ["2026-11-24", "AAPL", "Short", 190.40, 188.60, 20],
    ["2026-11-25", "TSLA", "Short", 249.00, 252.40, 10],
    ["2026-11-26", "MSFT", "Long", 408.20, 413.90, 5],
    ["2026-11-27", "NVDA", "Long", 139.80, 142.60, 15]
  ];
  sheet.getRange(1, 1, data.length, 6).setValues(data);
  refreshStats();
}

function refreshStats() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  const trades = ss.getSheetByName('Trades');
  if (!trades || trades.getLastRow() < 2) {
    ui.alert('Add trades to the "Trades" sheet first (columns A-F), or use "Load sample trades".');
    return;
  }
  const last = trades.getLastRow();

  // Formula argument separator depends on the spreadsheet locale
  // (comma in en_US, semicolon in many European locales).
  const SEP = formulaSeparator(ss);
  const fx = f => f.replace(/,/g, SEP);

  // P/L and cumulative P/L for every trade row
  const formulas = [];
  for (let r = 2; r <= last; r++) {
    formulas.push([
      fx('=IF(C' + r + '="Long",(E' + r + '-D' + r + ')*F' + r + ',(D' + r + '-E' + r + ')*F' + r + ')'),
      '=SUM($G$2:G' + r + ')'
    ]);
  }
  trades.getRange(2, 7, last - 1, 2).setFormulas(formulas);
  trades.getRange(1, 7, 1, 2).setValues([['P/L', 'Cumulative P/L']]);
  trades.getRange(1, 1, 1, 8).setFontWeight('bold').setBackground('#d9e8f5');
  trades.getRange(2, 1, last - 1, 1).setNumberFormat('yyyy-mm-dd');
  trades.getRange(2, 7, last - 1, 2).setNumberFormat('0.00');

  const plRange = trades.getRange(2, 7, last - 1, 1);
  trades.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThan(0)
      .setFontColor('#0b8043').setRanges([plRange]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenNumberLessThan(0)
      .setFontColor('#c5221f').setRanges([plRange]).build()
  ]);
  trades.autoResizeColumns(1, 8);

  // Stats sheet
  const stats = getOrCreateSheet('Stats');
  stats.clear();
  stats.getCharts().forEach(c => stats.removeChart(c));
  const g = 'Trades!G2:G' + last;
  const rows = [
    ['Metric', 'Value'],
    ['Trades', '=COUNT(' + g + ')'],
    ['Winning trades', '=COUNTIF(' + g + ',">0")'],
    ['Win rate', '=IFERROR(B3/B2,0)'],
    ['Total P/L', '=SUM(' + g + ')'],
    ['Average win', '=IFERROR(AVERAGEIF(' + g + ',">0"),0)'],
    ['Average loss', '=IFERROR(AVERAGEIF(' + g + ',"<0"),0)'],
    ['Profit factor', '=IFERROR(SUMIF(' + g + ',">0")/ABS(SUMIF(' + g + ',"<0")),0)'],
    ['Best trade', '=MAX(' + g + ')'],
    ['Worst trade', '=MIN(' + g + ')']
  ];
  stats.getRange(1, 1, rows.length, 2).setValues(
    rows.map(row => row.map(v => (typeof v === 'string' && v.charAt(0) === '=') ? fx(v) : v)));
  stats.getRange(1, 1, 1, 2).setFontWeight('bold').setBackground('#d9e8f5');
  stats.getRange(4, 2).setNumberFormat('0.0%');
  stats.getRange(5, 2, 6, 1).setNumberFormat('0.00');
  stats.autoResizeColumns(1, 2);

  // Equity curve
  const chart = stats.newChart()
    .setChartType(Charts.ChartType.LINE)
    .addRange(trades.getRange(1, 1, last, 1))
    .addRange(trades.getRange(1, 8, last, 1))
    .setNumHeaders(1)
    .setPosition(2, 4, 0, 0)
    .setOption('title', 'Equity curve (cumulative P/L)')
    .setOption('legend', { position: 'none' })
    .setOption('width', 560)
    .setOption('height', 300)
    .build();
  stats.insertChart(chart);
  ss.setActiveSheet(stats);
}

// Tests which argument separator this spreadsheet accepts: returns ',' or ';'.
function formulaSeparator(ss) {
  const previous = ss.getActiveSheet();
  const tmp = ss.insertSheet('tmp_separator_test');
  tmp.getRange('A1').setFormula('=SUM(1,2)');
  SpreadsheetApp.flush();
  const works = tmp.getRange('A1').getValue() === 3;
  ss.deleteSheet(tmp);
  ss.setActiveSheet(previous);
  return works ? ',' : ';';
}
