/**
 * Demo 1: Sales Report Generator
 * Demo project built to practice Google Apps Script.
 * Adds a "Demo" menu to the sheet. "Create sales report" fills the active
 * sheet with sample data, calculates totals with formulas and formats it.
 */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Demo')
    .addItem('Create sales report', 'createDemoReport')
    .addToUi();
}

function createDemoReport() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  sheet.clear();

  const data = [
    ["Item", "Quantity", "Price", "Total"],
    ["Notebook", 10, 3.5, ""],
    ["Pen", 25, 1.2, ""],
    ["Folder", 8, 2.0, ""],
    ["Marker", 15, 1.8, ""]
  ];
  sheet.getRange(1, 1, data.length, 4).setValues(data);

  // Line totals: quantity * price
  for (let row = 2; row <= data.length; row++) {
    sheet.getRange(row, 4).setFormula("=B" + row + "*C" + row);
  }

  // Grand total
  const lastRow = data.length + 1;
  sheet.getRange(lastRow, 3).setValue("Grand total");
  sheet.getRange(lastRow, 4).setFormula("=SUM(D2:D" + data.length + ")");

  // Formatting
  sheet.getRange(1, 1, 1, 4).setFontWeight("bold").setBackground("#d9e8f5");
  sheet.getRange(lastRow, 3, 1, 2).setFontWeight("bold");
  sheet.autoResizeColumns(1, 4);
  sheet.setColumnWidth(3, 110);
}
