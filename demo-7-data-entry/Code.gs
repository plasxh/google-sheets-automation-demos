/**
 * Demo 7: Data Entry Sidebar
 * Demo project built to practice Google Apps Script. All data is made up.
 * Opens a form in a sidebar next to the sheet. The form validates the input,
 * adds a row to the "Entries" sheet and shows the last entries and the total
 * for the current month, so nobody has to type into raw cells.
 */

const SHEET_NAME = 'Entries';
const CATEGORIES = ['Services', 'Products', 'Subscription', 'Other'];

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Data entry')
    .addItem('Open entry form', 'showSidebar')
    .addToUi();
}

function showSidebar() {
  const html = HtmlService.createHtmlOutput(buildSidebarHtml()).setTitle('New entry');
  SpreadsheetApp.getUi().showSidebar(html);
}

// Called from the sidebar: validates the input and adds one row.
function addEntry(p) {
  const client = String(p.client || '').trim();
  const notes = String(p.notes || '').trim();
  const amount = Number(p.amount);
  const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(p.date || ''));

  if (!client) return { ok: false, message: 'Please enter the client name.' };
  if (CATEGORIES.indexOf(p.category) === -1) return { ok: false, message: 'Please choose a category.' };
  if (!isFinite(amount) || amount <= 0) return { ok: false, message: 'Amount must be a number greater than 0.' };
  if (!match) return { ok: false, message: 'Please choose a valid date.' };

  const date = new Date(+match[1], +match[2] - 1, +match[3]);
  if (date.getMonth() !== +match[2] - 1 || date.getDate() !== +match[3]) {
    return { ok: false, message: 'That date does not exist.' };
  }

  const sheet = ensureSheet();
  sheet.appendRow([date, client, p.category, amount, notes, new Date()]);
  const row = sheet.getLastRow();
  sheet.getRange(row, 1).setNumberFormat('yyyy-mm-dd');
  sheet.getRange(row, 4).setNumberFormat('0.00');
  sheet.getRange(row, 6).setNumberFormat('yyyy-mm-dd hh:mm');
  return { ok: true, message: 'Entry added.', summary: getSummary() };
}

// Called from the sidebar: last 5 entries and the total for the current month.
function getSummary() {
  const sheet = ensureSheet();
  const last = sheet.getLastRow();
  if (last < 2) return { recent: [], monthTotal: '0.00' };

  const tz = Session.getScriptTimeZone();
  const rows = sheet.getRange(2, 1, last - 1, 4).getValues();
  const now = new Date();
  let total = 0;
  rows.forEach(r => {
    const d = r[0];
    if (d instanceof Date && d.getFullYear() === now.getFullYear() && d.getMonth() === now.getMonth()) {
      total += Number(r[3]) || 0;
    }
  });
  const recent = rows.slice(-5).reverse().map(r => ({
    date: r[0] instanceof Date ? Utilities.formatDate(r[0], tz, 'yyyy-MM-dd') : String(r[0]),
    client: String(r[1]),
    category: String(r[2]),
    amount: (Number(r[3]) || 0).toFixed(2)
  }));
  return { recent: recent, monthTotal: total.toFixed(2) };
}

function ensureSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    // Text format for text columns: typed text is never interpreted as a formula.
    sheet.getRange('B:C').setNumberFormat('@');
    sheet.getRange('E:E').setNumberFormat('@');
    sheet.getRange(1, 1, 1, 6).setValues([['Date', 'Client', 'Category', 'Amount', 'Notes', 'Added at']])
      .setFontWeight('bold').setBackground('#d9e8f5');
    sheet.setFrozenRows(1);
    sheet.setColumnWidths(1, 6, 120);
    sheet.setColumnWidth(5, 220);
  }
  return sheet;
}

function buildSidebarHtml() {
  const options = CATEGORIES.map(c => '<option>' + c + '</option>').join('');
  return '<!DOCTYPE html><html><head><base target="_top"><style>' +
    'body{font-family:Arial,sans-serif;font-size:13px;margin:12px;color:#222}' +
    'label{display:block;margin-top:10px;font-weight:bold}' +
    'input,select,textarea{width:100%;box-sizing:border-box;padding:6px;margin-top:4px;font-size:13px}' +
    'button{margin-top:14px;padding:8px 14px;background:#1a73e8;color:#fff;border:0;border-radius:4px;font-size:13px;cursor:pointer}' +
    'button:disabled{background:#9bbcf0;cursor:default}' +
    '#msg{margin-top:10px;min-height:18px}.ok{color:#0b8043}.err{color:#c5221f}' +
    '#month{margin-top:16px;font-weight:bold}h3{margin:14px 0 6px}ul{padding-left:18px;margin:0}li{margin:3px 0}' +
    '</style></head><body>' +
    '<label for="date">Date</label><input type="date" id="date">' +
    '<label for="client">Client</label><input type="text" id="client" placeholder="Client name">' +
    '<label for="category">Category</label><select id="category">' + options + '</select>' +
    '<label for="amount">Amount</label><input type="number" id="amount" min="0" step="0.01" placeholder="0.00">' +
    '<label for="notes">Notes (optional)</label><textarea id="notes" rows="3"></textarea>' +
    '<button id="save" onclick="save()">Add entry</button>' +
    '<div id="msg"></div><div id="month"></div>' +
    '<h3>Last entries</h3><ul id="recent"></ul>' +
    '<script>' +
    'function val(id){return document.getElementById(id).value;}' +
    'function today(){var d=new Date();return d.getFullYear()+"-"+("0"+(d.getMonth()+1)).slice(-2)+"-"+("0"+d.getDate()).slice(-2);}' +
    'document.getElementById("date").value=today();' +
    'function show(text,cls){var m=document.getElementById("msg");m.textContent=text;m.className=cls;}' +
    'function render(s){' +
    '  document.getElementById("month").textContent="Total this month: "+s.monthTotal;' +
    '  var ul=document.getElementById("recent");ul.innerHTML="";' +
    '  if(!s.recent.length){var e=document.createElement("li");e.textContent="No entries yet";ul.appendChild(e);return;}' +
    '  s.recent.forEach(function(r){var li=document.createElement("li");' +
    '    li.textContent=r.date+" | "+r.client+" | "+r.category+" | "+r.amount;ul.appendChild(li);});' +
    '}' +
    'function save(){' +
    '  var p={date:val("date"),client:val("client"),category:val("category"),amount:val("amount"),notes:val("notes")};' +
    '  if(!p.client.trim()||!p.amount){show("Please fill in the client and the amount.","err");return;}' +
    '  var btn=document.getElementById("save");btn.disabled=true;show("Saving...","");' +
    '  google.script.run' +
    '    .withSuccessHandler(function(res){btn.disabled=false;' +
    '      if(res.ok){show(res.message,"ok");' +
    '        document.getElementById("client").value="";document.getElementById("amount").value="";document.getElementById("notes").value="";' +
    '        render(res.summary);}else{show(res.message,"err");}})' +
    '    .withFailureHandler(function(e){btn.disabled=false;show("Error: "+e.message,"err");})' +
    '    .addEntry(p);' +
    '}' +
    'google.script.run.withSuccessHandler(render).getSummary();' +
    '</script></body></html>';
}
