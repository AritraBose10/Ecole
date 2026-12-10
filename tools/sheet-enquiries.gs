/**
 * École Intuit Lab Kolkata: website enquiries -> Google Sheet
 *
 * Setup (about 3 minutes):
 *  1. Create a new Google Sheet (e.g. "EIL Kolkata – Website Enquiries").
 *  2. In the sheet: Extensions > Apps Script. Delete the sample code and paste this whole file. Save.
 *  3. Deploy > New deployment > type "Web app".
 *       Execute as: Me      Who has access: Anyone
 *     Click Deploy and allow the permissions it asks for.
 *  4. Copy the Web app URL (ends in /exec) and set it as ENQUIRY_ENDPOINT in index.html.
 *
 * Each enquiry becomes one row on the "Enquiries" tab. The header row is created
 * automatically on the first submission. If you edit this script later, use
 * Deploy > Manage deployments > Edit > Version: New version, so the URL stays the same.
 */
const SHEET_NAME = 'Enquiries';
const HEADERS = ['Submitted at', 'Name', 'Email', 'Mobile', 'Programme', 'Applying as', 'Consent', 'Source', 'Page'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');

    // ignore empty or bot submissions (the honeypot field is hidden from people)
    if (d.website || !d.name || !d.email || !d.phone) return json({ ok: false });

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
    if (sh.getLastRow() === 0) {
      sh.appendRow(HEADERS);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
    }

    sh.appendRow([
      new Date(),
      clean(d.name), clean(d.email), clean(d.phone),
      clean(d.programme), clean(d.level),
      d.consent ? 'Yes' : 'No',
      clean(d.source), clean(d.page)
    ]);
    return json({ ok: true });
  } catch (err) {
    return json({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// keep cells short and stop text being read as a spreadsheet formula
function clean(v) {
  const s = String(v == null ? '' : v).slice(0, 300);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
