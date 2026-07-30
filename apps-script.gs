/**
 * SITE PROGRESS LOG — Google Sheets backend
 *
 * SETUP (one time, ~5 minutes, all free):
 * 1. Go to https://sheets.google.com and create a new blank spreadsheet.
 *    Name it something like "Site Progress Log Data".
 * 2. In the sheet, click Extensions > Apps Script.
 * 3. Delete anything in the editor and paste this entire file in its place.
 * 4. Click Deploy > New deployment.
 *    - Click the gear icon next to "Select type" and choose "Web app".
 *    - Description: anything, e.g. "Site log API"
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 5. Click Deploy. Authorize the script when prompted (click Advanced >
 *    Go to project (unsafe) — this is your own script, it's safe).
 * 6. Copy the "Web app URL" it gives you (ends in /exec).
 * 7. Paste that URL into the app's "Cloud Sync" tab and click Save.
 *
 * Every save in the app will now also write to this spreadsheet, and the
 * Dashboard's "Refresh from Cloud" button will read the full history back
 * from it — so it works across multiple phones/devices/people, all writing
 * to the same free Google Sheet.
 */

function doPost(e) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Entries') || ss.insertSheet('Entries');

  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['Date', 'Sl No', 'Person Name', 'Work Description', 'Location', 'Status', 'Duration', 'Dependency', 'Remarks', 'Entry ID', 'Timestamp']);
  }

  var data = JSON.parse(e.postData.contents);

  // Remove any existing rows for this date, then write the fresh set
  // (keeps the sheet in sync rather than duplicating rows on every save).
  var values = sheet.getDataRange().getValues();
  for (var i = values.length - 1; i >= 1; i--) {
    if (values[i][0] === data.date) sheet.deleteRow(i + 1);
  }

  data.entries.forEach(function (entry, idx) {
    sheet.appendRow([
      data.date,
      idx + 1,
      entry.personName || '',
      entry.workDescription || '',
      entry.location || '',
      entry.status || '',
      entry.duration || '',
      entry.dependency || '',
      entry.remarks || '',
      entry.id || '',
      new Date().toISOString()
    ]);
  });

  return ContentService
    .createTextOutput(JSON.stringify({ ok: true, count: data.entries.length }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Entries');
  if (!sheet || sheet.getLastRow() < 2) {
    return ContentService.createTextOutput(JSON.stringify([])).setMimeType(ContentService.MimeType.JSON);
  }

  var values = sheet.getDataRange().getValues();
  var headers = values.shift();
  var rows = values.map(function (row) {
    var obj = {};
    headers.forEach(function (h, i) { obj[h] = row[i]; });
    return obj;
  });

  return ContentService.createTextOutput(JSON.stringify(rows)).setMimeType(ContentService.MimeType.JSON);
}
