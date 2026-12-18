/**
 * Shri Balaji Aqua: website enquiries to Google Sheet
 * 1. Open the Google Sheet > Extensions > Apps Script, paste this, Save.
 * 2. Deploy > New deployment > Web app. Execute as: Me. Who has access: Anyone. Deploy.
 * 3. Copy the web app URL (ends in /exec) into SHEET in index.html.
 */
const HEADERS = ['Date & time', 'Name', 'Phone', 'Requirement', 'Site type', 'Details', 'Page'];

function doPost(e) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  const p = (e && e.parameter) || {};
  const clean = v => String(v || '').slice(0, 2000).replace(/^[=+\-@]/, "'$&"); // stops formula injection
  sheet.appendRow([
    Utilities.formatDate(new Date(), 'Asia/Kolkata', 'dd-MM-yyyy HH:mm'),
    clean(p.name), clean(p.phone), clean(p.requirement), clean(p.site), clean(p.details), clean(p.page)
  ]);
  return ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON);
}
