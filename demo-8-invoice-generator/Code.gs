/**
 * Demo 8: Invoice Generator
 * Demo project built to practice Google Apps Script. All data is made up.
 * Select a row on the "Invoices" sheet and the script creates a numbered PDF
 * invoice from a Google Docs template, saves it to a Drive folder, emails it
 * and writes the status and the PDF link back to the row.
 *
 * DEMO_MODE = true sends every email to the script owner instead of the client.
 * The invoice is a demo document, not a legal tax document.
 */

const SHEET_NAME = 'Invoices';
const FOLDER_NAME = 'Invoices (demo)';
const VAT_RATE = 0.23;
const CURRENCY = 'PLN';
const DEMO_MODE = true;
const MAX_ROWS_PER_RUN = 10;

// Columns: A Invoice no | B Date | C Client | D Client email | E Description
//          F Qty | G Unit price | H Net | I Status | J PDF link

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Invoices')
    .addItem('Load sample data', 'loadSampleData')
    .addItem('Generate invoice for selected row(s)', 'generateSelected')
    .addItem('Reset demo (numbering and template)', 'resetDemo')
    .addToUi();
}

function resetDemo() {
  const props = PropertiesService.getDocumentProperties();
  props.deleteProperty('INVOICE_COUNTER');
  props.deleteProperty('TEMPLATE_ID');
  SpreadsheetApp.getUi().alert('Invoice numbering and template were reset. Use "Load sample data" to start again.');
}

function ensureSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
}

function loadSampleData() {
  const sheet = ensureSheet();
  sheet.clear();
  const today = new Date();
  const rows = [
    ['Invoice no', 'Date', 'Client', 'Client email', 'Description', 'Qty', 'Unit price', 'Net', 'Status', 'PDF link'],
    ['', today, 'Acme Ltd', 'billing@acme.example.com', 'Website maintenance, December', 1, 800, '=F2*G2', '', ''],
    ['', today, 'Nowak Design Studio', 'accounts@nowak.example.com', 'Logo and brand kit', 1, 1500, '=F3*G3', '', ''],
    ['', today, 'Green Bakery', 'office@greenbakery.example.com', 'Spreadsheet automation, hours', 12, 90, '=F4*G4', '', ''],
    ['', today, 'Broken Client', 'not-an-email', 'Test row with an invalid email', 1, 100, '=F5*G5', '', '']
  ];
  sheet.getRange(1, 1, rows.length, 10).setValues(rows);
  sheet.getRange(1, 1, 1, 10).setFontWeight('bold').setBackground('#d9e8f5');
  sheet.getRange(2, 2, rows.length - 1, 1).setNumberFormat('yyyy-mm-dd');
  sheet.getRange(2, 7, rows.length - 1, 2).setNumberFormat('0.00');
  sheet.setFrozenRows(1);
  sheet.setColumnWidths(1, 10, 120);
  sheet.setColumnWidth(4, 210);
  sheet.setColumnWidth(5, 230);
  sheet.setColumnWidth(9, 260);
  sheet.setColumnWidth(10, 220);
  SpreadsheetApp.getActive().setActiveSheet(sheet);
  sheet.setActiveRange(sheet.getRange(2, 1, 4, 1));
}

function generateSelected() {
  const ui = SpreadsheetApp.getUi();
  const sheet = SpreadsheetApp.getActiveSheet();
  if (sheet.getName() !== SHEET_NAME) {
    ui.alert('Open the "' + SHEET_NAME + '" sheet and select the rows to invoice.');
    return;
  }
  const range = sheet.getActiveRange();
  const rows = [];
  for (let r = range.getRow(); r < range.getRow() + range.getNumRows(); r++) {
    if (r >= 2 && rows.length < MAX_ROWS_PER_RUN) rows.push(r);
  }
  if (!rows.length) {
    ui.alert('Select at least one data row (not the header).');
    return;
  }

  let created = 0, failed = 0, skipped = 0;
  rows.forEach(row => {
    try {
      if (processRow(sheet, row) === 'skipped') skipped++; else created++;
    } catch (err) {
      failed++;
      setStatus(sheet, row, 'Error: ' + err.message, '#f4cccc');
    }
  });
  SpreadsheetApp.flush(); // make sure all statuses are visible before the dialog opens
  ui.alert('Done',
    'Invoices created: ' + created + '\nSkipped (already sent): ' + skipped + '\nFailed: ' + failed,
    ui.ButtonSet.OK);
}

function processRow(sheet, row) {
  const v = sheet.getRange(row, 1, 1, 10).getValues()[0];
  if (String(v[8]).indexOf('Sent') === 0) return 'skipped';

  const client = String(v[2]).trim();
  const email = String(v[3]).trim();
  const description = String(v[4]).trim();
  const qty = Number(v[5]);
  const price = Number(v[6]);

  if (!client) throw new Error('client name is missing');
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) throw new Error('invalid client email');
  if (!description) throw new Error('description is missing');
  if (!isFinite(qty) || qty <= 0) throw new Error('quantity must be greater than 0');
  if (!isFinite(price) || price <= 0) throw new Error('unit price must be greater than 0');

  const tz = Session.getScriptTimeZone();
  const date = v[1] instanceof Date ? v[1] : new Date();
  const due = new Date(date.getFullYear(), date.getMonth(), date.getDate() + 14);
  const net = round2(qty * price);
  const vat = round2(net * VAT_RATE);
  const gross = round2(net + vat);
  const templateId = getTemplateId();
  const invoiceNo = nextInvoiceNumber();

  const values = {
    INVOICE_NO: invoiceNo,
    DATE: Utilities.formatDate(date, tz, 'yyyy-MM-dd'),
    DUE_DATE: Utilities.formatDate(due, tz, 'yyyy-MM-dd'),
    CLIENT: client,
    CLIENT_EMAIL: email,
    DESCRIPTION: description,
    QTY: qty,
    PRICE: money(price),
    NET: money(net),
    VAT_RATE: Math.round(VAT_RATE * 100) + '%',
    VAT: money(vat),
    GROSS: money(gross)
  };

  // Copy the template, fill it in, export to PDF, then remove the temporary copy.
  const copy = DriveApp.getFileById(templateId).makeCopy('tmp ' + invoiceNo);
  let pdfFile;
  try {
    const doc = DocumentApp.openById(copy.getId());
    const body = doc.getBody();
    Object.keys(values).forEach(key => {
      body.replaceText('\\{\\{' + key + '\\}\\}', clean(values[key]));
    });
    doc.saveAndClose();
    pdfFile = getFolder().createFile(copy.getAs(MimeType.PDF).setName(invoiceNo + '.pdf'));
  } finally {
    copy.setTrashed(true);
  }

  const owner = Session.getEffectiveUser().getEmail();
  const to = DEMO_MODE ? owner : email;
  MailApp.sendEmail({
    to: to,
    subject: (DEMO_MODE ? '[DEMO] ' : '') + 'Invoice ' + invoiceNo + ' from Demo Company',
    body: 'Hello ' + client + ',\n\nPlease find invoice ' + invoiceNo + ' attached.\n' +
          'Total due: ' + money(gross) + ' ' + CURRENCY + ', due date ' + values.DUE_DATE + '.\n\n' +
          (DEMO_MODE ? 'DEMO MODE: this email was sent to you instead of ' + email + '.\n\n' : '') +
          'Thank you.',
    attachments: [pdfFile.getBlob()],
    name: 'Demo Company'
  });

  sheet.getRange(row, 1).setValue(invoiceNo);
  sheet.getRange(row, 10).setValue(pdfFile.getUrl());
  setStatus(sheet, row,
    'Sent ' + Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm') + (DEMO_MODE ? ' (demo: sent to owner)' : ''),
    '#d9ead3');
  return 'created';
}

function setStatus(sheet, row, text, color) {
  sheet.getRange(row, 9).setValue(text).setBackground(color);
}

// Sequential numbers like INV-2026-0001; the lock prevents duplicate numbers.
function nextInvoiceNumber() {
  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    const props = PropertiesService.getDocumentProperties();
    const n = Number(props.getProperty('INVOICE_COUNTER') || 0) + 1;
    props.setProperty('INVOICE_COUNTER', String(n));
    return 'INV-' + new Date().getFullYear() + '-' + ('000' + n).slice(-4);
  } finally {
    lock.releaseLock();
  }
}

function getFolder() {
  const it = DriveApp.getFoldersByName(FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_NAME);
}

// The template document is created automatically on first use.
function getTemplateId() {
  const props = PropertiesService.getDocumentProperties();
  const saved = props.getProperty('TEMPLATE_ID');
  if (saved) {
    try {
      if (!DriveApp.getFileById(saved).isTrashed()) return saved;
    } catch (e) {
      // The template was deleted: create a new one below.
    }
  }
  const id = createTemplate();
  props.setProperty('TEMPLATE_ID', id);
  return id;
}

function createTemplate() {
  const doc = DocumentApp.create('Invoice template (demo)');
  try {
    fillTemplate(doc);
  } catch (e) {
    DriveApp.getFileById(doc.getId()).setTrashed(true);
    throw e;
  }
  doc.saveAndClose();
  return doc.getId();
}

function fillTemplate(doc) {
  const body = doc.getBody();
  const title = body.getParagraphs()[0];
  title.setText('INVOICE');
  title.setHeading(DocumentApp.ParagraphHeading.TITLE);
  body.appendParagraph('Demo Company');
  body.appendParagraph('Invoice no: {{INVOICE_NO}}');
  body.appendParagraph('Date: {{DATE}}');
  body.appendParagraph('Due date: {{DUE_DATE}}');
  body.appendParagraph('');
  body.appendParagraph('Bill to:').editAsText().setBold(true);
  body.appendParagraph('{{CLIENT}}');
  body.appendParagraph('{{CLIENT_EMAIL}}');
  body.appendParagraph('');
  const table = body.appendTable([
    ['Description', 'Qty', 'Unit price', 'Net'],
    ['{{DESCRIPTION}}', '{{QTY}}', '{{PRICE}}', '{{NET}}']
  ]);
  table.getRow(0).editAsText().setBold(true);
  body.appendParagraph('');
  body.appendParagraph('Net total: {{NET}} ' + CURRENCY);
  body.appendParagraph('VAT ({{VAT_RATE}}): {{VAT}} ' + CURRENCY);
  body.appendParagraph('Total due: {{GROSS}} ' + CURRENCY).editAsText().setBold(true);
  body.appendParagraph('');
  body.appendParagraph('Payment by bank transfer within 14 days.');
  body.appendParagraph('Demo invoice created by a practice project, not a legal tax document.')
    .editAsText().setItalic(true);
}

function round2(n) {
  return Math.round(n * 100) / 100;
}

function money(n) {
  return Number(n).toFixed(2);
}

// replaceText treats $ and \ specially, so they are removed from the values.
function clean(value) {
  return String(value).replace(/[\\$]/g, '');
}
