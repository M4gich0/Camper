/**
 * Kamppis enquiries — Google Apps Script
 *
 * Paste this whole file into a new project at script.google.com
 * (or into Extensions › Apps Script of a Google Sheet; both work).
 * Change SECRET_KEY below to your own long password, run `setup` once,
 * then Deploy › New deployment › Web app (Execute as: Me, Who has access: Anyone).
 * If it isn't attached to a sheet, it makes one called "Kamppis enquiries" in your Google Drive.
 * See SETUP.md for the full steps.
 */

const SECRET_KEY = 'CHANGE-THIS-TO-A-LONG-RANDOM-PASSWORD';
const NOTIFY_EMAIL = 'marcusbockerman@gmail.com';
const HEADERS = ['Received', 'Name', 'Email', 'Van', 'Package', 'Message', 'Status'];

function spreadsheet_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  const ss = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.create('Kamppis enquiries');
  props.setProperty('SHEET_ID', ss.getId());
  return ss;
}

// Run this once from the editor: it asks for permission and creates the sheet.
function setup() {
  const ss = spreadsheet_();
  sheet_();
  Logger.log('Enquiries sheet ready: ' + ss.getUrl());
}

function sheet_() {
  const sh = spreadsheet_().getSheets()[0];
  if (sh.getLastRow() === 0) sh.appendRow(HEADERS);
  return sh;
}

// Stop anything typed into the form from running as a spreadsheet formula.
function clean_(v, max) {
  v = String(v || '').slice(0, max || 500);
  return /^[=+\-@\t\r]/.test(v) ? "'" + v : v;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// The website's quote form posts here.
function doPost(e) {
  const p = (e && e.parameter) || {};
  if (p._honey) return ContentService.createTextOutput('ok'); // spam bot
  if (!p.name || !p.email) return ContentService.createTextOutput('missing');

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    sheet_().appendRow([
      new Date(),
      clean_(p.name, 120),
      clean_(p.email, 200),
      clean_(p.van, 200),
      clean_(p.package, 60),
      clean_(p.message, 3000),
      'New'
    ]);
  } finally {
    lock.releaseLock();
  }

  try {
    MailApp.sendEmail({
      to: NOTIFY_EMAIL,
      replyTo: String(p.email).slice(0, 200),
      subject: 'New Kamppis enquiry from ' + String(p.name).slice(0, 120),
      body:
        'Name: ' + p.name + '\n' +
        'Email: ' + p.email + '\n' +
        'Van: ' + (p.van || '-') + '\n' +
        'Package: ' + (p.package || '-') + '\n\n' +
        (p.message || '') + '\n\n' +
        'All enquiries: open admin.html on your site.'
    });
  } catch (err) { /* the enquiry is saved even if the email fails */ }

  return ContentService.createTextOutput('ok');
}

// The admin page reads enquiries and changes their status here.
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.key !== SECRET_KEY) return json_({ error: 'Wrong key' });
  const sh = sheet_();

  if (p.action === 'status') {
    const row = parseInt(p.row, 10);
    const allowed = ['New', 'Replied', 'Done'];
    if (row >= 2 && row <= sh.getLastRow() && allowed.indexOf(p.status) !== -1) {
      sh.getRange(row, 7).setValue(p.status);
      return json_({ ok: true });
    }
    return json_({ error: 'Bad request' });
  }

  const values = sh.getDataRange().getValues();
  const rows = [];
  for (let i = 1; i < values.length; i++) {
    const v = values[i];
    rows.push({
      row: i + 1,
      received: v[0] instanceof Date ? v[0].toISOString() : String(v[0]),
      name: v[1], email: v[2], van: v[3], package: v[4], message: v[5],
      status: v[6] || 'New'
    });
  }
  rows.reverse(); // newest first
  return json_({ enquiries: rows });
}
