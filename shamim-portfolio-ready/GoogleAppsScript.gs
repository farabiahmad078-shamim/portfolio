/**
 * Shamim Ahmad portfolio contact-form receiver.
 * Paste this into Extensions > Apps Script inside your Google Sheet.
 */
const SPREADSHEET_ID = '127E0ZJlAwkDzbUjG3ejq83A-4WRRMmta2PvEUeSzA20';
const SHEET_NAME = 'Orders';

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    let data = {};
    const raw = e && e.postData ? e.postData.contents : '';
    try { data = JSON.parse(raw || '{}'); } catch (_) { data = (e && e.parameter) || {}; }
    // Explicit ID ensures the deployed web app always writes to the intended file.
    const book = SpreadsheetApp.openById(SPREADSHEET_ID);
    let sheet = book.getSheetByName(SHEET_NAME);
    if (!sheet) {
      sheet = book.insertSheet(SHEET_NAME);
      sheet.appendRow(['Submitted At', 'Name', 'Phone / WhatsApp', 'Email', 'Service', 'Message']);
      sheet.setFrozenRows(1);
    }
    const row = [
      new Date(),
      data.name || '',
      data.phone || '',
      data.email || '',
      data.service || '',
      data.message || ''
    ];
    sheet.appendRow(row);
    SpreadsheetApp.flush();
    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, sheet: SHEET_NAME, row: sheet.getLastRow() }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (error) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: String(error) }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

function doGet() {
  return ContentService
    .createTextOutput('Shamim Portfolio form endpoint is ready for sheet: ' + SPREADSHEET_ID)
    .setMimeType(ContentService.MimeType.TEXT);
}
