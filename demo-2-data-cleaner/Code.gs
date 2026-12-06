/**
 * Demo 2: Data Cleaner
 * Demo project built to practice Google Apps Script.
 * Adds a "Data cleaner" menu. "Clean data" reads a contact list (Name, Email,
 * Phone, Date) from the active sheet and writes a cleaned copy to a new sheet
 * called "Cleaned". The original data is never changed.
 */

const MONTHS = { jan:1, feb:2, mar:3, apr:4, may:5, jun:6, jul:7, aug:8, sep:9, oct:10, nov:11, dec:12 };

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Data cleaner')
    .addItem('Load messy sample data', 'loadSampleData')
    .addItem('Clean data', 'cleanData')
    .addToUi();
}

function loadSampleData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getActiveSheet();
  // Never overwrite the results sheet: switch to the first sheet instead.
  if (sheet.getName() === 'Cleaned') {
    sheet = ss.getSheets()[0];
    ss.setActiveSheet(sheet);
  }
  sheet.clear();
  const data = [
    ["Name", "Email", "Phone", "Date"],
    ["  john   smith ", "John.Smith@Gmail.com ", "48 600-123-456", "03/12/2026"],
    ["ANNA KOWALSKA", "anna.k@example.com", "+48 601 234 567", "2026-12-03"],
    ["john smith", "john.smith@gmail.com", "600123456", "3 Dec 2026"],
    ["piotr  nowak", " piotr.nowak@example.com", "(48) 602 345 678", "05.12.2026"],
    ["Anna Kowalska ", "ANNA.K@EXAMPLE.COM", "601234567", "2026/12/03"],
    ["maria wiśniewska", "maria.w@example.com", "603 456 789", "7 Dec 2026"],
    ["tom brown", "tom.b@example.com", "12345", "31.02.2026"]
  ];
  sheet.getRange(1, 1, data.length, 4).setNumberFormat('@').setValues(data);
  sheet.getRange(1, 1, 1, 4).setFontWeight('bold').setBackground('#d9e8f5');
  sheet.autoResizeColumns(1, 4);
}

function cleanData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const source = ss.getActiveSheet();
  const ui = SpreadsheetApp.getUi();

  if (source.getName() === 'Cleaned') {
    ui.alert('Run this on the sheet with the original data, not on "Cleaned".');
    return;
  }
  const values = source.getDataRange().getValues();
  if (values.length < 2) {
    ui.alert('No data found.');
    return;
  }

  const out = [values[0].slice(0, 4)];
  const flagged = [];
  const seen = new Set();
  let duplicates = 0;

  for (let i = 1; i < values.length; i++) {
    const [name, email, phone, date] = values[i];
    if (!text(name) && !text(email) && !text(phone) && !text(date)) continue;

    const cleanEmail = text(email).trim().toLowerCase();
    if (cleanEmail && seen.has(cleanEmail)) {
      duplicates++;
      continue;
    }
    if (cleanEmail) seen.add(cleanEmail);

    const p = cleanPhone(phone);
    const d = cleanDate(date);
    out.push([cleanName(name), cleanEmail, p.value, d || text(date).trim()]);

    const row = out.length;
    if (!p.ok) flagged.push([row, 3]);
    if (!d) flagged.push([row, 4]);
  }

  const target = ss.getSheetByName('Cleaned') || ss.insertSheet('Cleaned');
  target.clear();
  target.getRange(1, 1, out.length, 4).setNumberFormat('@').setValues(out);
  target.getRange(1, 1, 1, 4).setFontWeight('bold').setBackground('#d9e8f5');
  flagged.forEach(([r, c]) => target.getRange(r, c).setBackground('#f4cccc'));
  target.autoResizeColumns(1, 4);
  ss.setActiveSheet(target);

  ui.alert('Done',
    'Rows in: ' + (values.length - 1) +
    '\nRows out: ' + (out.length - 1) +
    '\nDuplicates removed: ' + duplicates +
    '\nCells to check (red): ' + flagged.length,
    ui.ButtonSet.OK);
}

function text(v) {
  return (v === null || v === undefined) ? '' : String(v);
}

function cleanName(value) {
  return text(value).trim().replace(/\s+/g, ' ').toLowerCase()
    .split(' ').map(w => w.charAt(0).toUpperCase() + w.slice(1)).join(' ');
}

function cleanPhone(value) {
  const original = text(value).trim();
  let digits = original.replace(/\D/g, '');
  if (digits.length === 11 && digits.startsWith('48')) digits = digits.slice(2);
  if (digits.length !== 9) return { value: original, ok: false };
  return { value: '+48 ' + digits.slice(0, 3) + ' ' + digits.slice(3, 6) + ' ' + digits.slice(6), ok: true };
}

// Returns YYYY-MM-DD, or null if this is not a real calendar date (e.g. 31 Feb).
function buildDate(y, m, d) {
  const dt = new Date(y, m - 1, d);
  if (dt.getFullYear() !== y || dt.getMonth() !== m - 1 || dt.getDate() !== d) return null;
  return y + '-' + String(m).padStart(2, '0') + '-' + String(d).padStart(2, '0');
}

function cleanDate(value) {
  if (value instanceof Date) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  const s = text(value).trim();
  let m = s.match(/^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})$/);
  if (m) return buildDate(+m[1], +m[2], +m[3]);
  m = s.match(/^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{4})$/);
  if (m) return buildDate(+m[3], +m[2], +m[1]);
  m = s.match(/^(\d{1,2}) ([A-Za-z]{3,9}) (\d{4})$/);
  if (m && MONTHS[m[2].slice(0, 3).toLowerCase()]) {
    return buildDate(+m[3], MONTHS[m[2].slice(0, 3).toLowerCase()], +m[1]);
  }
  return null;
}
