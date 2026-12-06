/**
 * Demo 3: Form to Sheet to Email
 * Demo project built to practice Google Apps Script.
 * Creates a Google Form linked to this spreadsheet. Every submission is saved
 * to the sheet, the sender gets an automatic confirmation email, and a
 * "Status" column records what happened.
 */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Form demo')
    .addItem('Set up form and trigger', 'setupFormDemo')
    .addItem('Show form link', 'showFormLink')
    .addToUi();
}

function setupFormDemo() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getDocumentProperties();

  if (props.getProperty('FORM_URL')) {
    ui.alert('The form is already set up.\n\n' + props.getProperty('FORM_URL'));
    return;
  }

  const form = FormApp.create('Contact request (demo)');
  form.setDescription('Demo form: your answer is saved to a Google Sheet and you get an automatic confirmation email.');
  form.addTextItem().setTitle('Name').setRequired(true);
  form.addTextItem().setTitle('Email').setRequired(true)
    .setValidation(FormApp.createTextValidation().requireTextIsEmail().build());
  form.addListItem().setTitle('Topic')
    .setChoiceValues(['Question', 'Quote request', 'Other']).setRequired(true);
  form.addParagraphTextItem().setTitle('Message').setRequired(true);
  form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());

  // Remove old triggers for this handler, then create a fresh one
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'onFormSubmit')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('onFormSubmit').forSpreadsheet(ss).onFormSubmit().create();

  props.setProperty('FORM_URL', form.getPublishedUrl());
  ui.alert('Done', 'Form created. Open it here and send a test answer:\n\n' + form.getPublishedUrl(), ui.ButtonSet.OK);
}

function showFormLink() {
  const url = PropertiesService.getDocumentProperties().getProperty('FORM_URL');
  SpreadsheetApp.getUi().alert(url ? 'Form link:\n\n' + url : 'Run "Set up form and trigger" first.');
}

function onFormSubmit(e) {
  const sheet = e.range.getSheet();
  const row = e.range.getRow();
  const answers = e.namedValues;
  const name = (answers['Name'] || [''])[0];
  const email = (answers['Email'] || [''])[0].trim();
  const topic = (answers['Topic'] || [''])[0];
  const message = (answers['Message'] || [''])[0];

  let status;
  try {
    MailApp.sendEmail({
      to: email,
      subject: 'We received your request: ' + topic,
      body: 'Hi ' + name + ',\n\n' +
            'Thanks for your message. We received it and will reply soon.\n\n' +
            'Your message:\n' + message + '\n\n' +
            'This is an automatic confirmation from a demo project.',
      name: 'Demo Support'
    });
    status = 'Confirmation sent ' +
      Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
  } catch (err) {
    status = 'Error: ' + err.message;
  }
  setStatus(sheet, row, status);
}

function setStatus(sheet, row, status) {
  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  let col = headers.indexOf('Status') + 1;
  if (col === 0) {
    col = lastCol + 1;
    sheet.getRange(1, col).setValue('Status').setFontWeight('bold');
  }
  sheet.getRange(row, col).setValue(status);
}
