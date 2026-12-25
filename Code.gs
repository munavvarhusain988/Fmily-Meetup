/**
 * കുടുംബ സംഗമം 2026 - Google Sheets integration
 *
 * IMPORTANT:
 * 1. Open your Google Sheet.
 * 2. Extensions > Apps Script.
 * 3. Paste this code and save.
 * 4. Deploy > New deployment > Web app.
 *    Execute as: Me
 *    Who has access: Anyone
 * 5. Copy the Web app URL ending in /exec into index.html.
 */

const SHEET_NAME = 'Registrations';

function doPost(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(SHEET_NAME);

    if (!sheet) {
      sheet = ss.insertSheet(SHEET_NAME);
    }

    if (sheet.getLastRow() === 0) {
      sheet.appendRow([
        'Registration Date & Time',
        'Name',
        'Mobile Number',
        'Age',
        'Father / Mother Name'
      ]);
      sheet.setFrozenRows(1);
    }

    const p = (e && e.parameter) ? e.parameter : {};
    const name = String(p.name || '').trim();
    const mobile = String(p.mobile || '').trim();
    const age = String(p.age || '').trim();
    const parent = String(p.parent || '').trim();

    if (!name || !mobile) {
      throw new Error('Name and mobile number are required.');
    }

    sheet.appendRow([
      new Date(),
      name,
      mobile,
      age,
      parent
    ]);

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
