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
 * reCAPTCHA (optional, recommended):
 *  5. Project Settings (gear icon) > Script Properties > Add script property
 *       Property: RECAPTCHA_SECRET      Value: your reCAPTCHA v3 *secret* key
 *  6. Choose "authorize" in the function menu at the top of the editor and click Run.
 *     Allow the permission it asks for ("connect to an external service": that is
 *     the call to Google's reCAPTCHA check). Then publish a new version (see below).
 *     While RECAPTCHA_SECRET is not set, submissions are saved without the check.
 *
 * Each enquiry becomes one row on the "Enquiries" tab. The header row is created
 * automatically on the first submission. If you edit this script later, use
 * Deploy > Manage deployments > Edit > Version: New version, so the URL stays the same.
 */
const SHEET_NAME = 'Enquiries';
const HEADERS = ['Submitted at', 'Name', 'Email', 'Mobile', 'Programme', 'Applying as', 'Consent', 'Source', 'Page', 'reCAPTCHA score'];
const MIN_SCORE = 0.5; // 0.0 = almost certainly a bot, 1.0 = almost certainly a person

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');

    // ignore empty or bot submissions (the honeypot field is hidden from people)
    if (d.website || !d.name || !d.email || !d.phone) return json({ ok: false });

    // reCAPTCHA v3: ask Google whether this looks like a real person
    let score = '';
    const secret = PropertiesService.getScriptProperties().getProperty('RECAPTCHA_SECRET');
    if (secret) {
      if (!d.token) return json({ ok: false, error: 'captcha' });
      let r = null;
      try {
        r = JSON.parse(UrlFetchApp.fetch('https://www.google.com/recaptcha/api/siteverify', {
          method: 'post', payload: { secret: secret, response: String(d.token) }, muteHttpExceptions: true
        }).getContentText());
      } catch (err) {
        // the check itself could not run (Google down, permission missing): keep the
        // enquiry rather than lose a real person, and flag the row so it can be reviewed
        score = 'not checked';
      }
      if (r) {
        if (!r.success || r.action !== 'enquiry' || r.score < MIN_SCORE) return json({ ok: false, error: 'captcha' });
        score = r.score;
      }
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
    if (sh.getLastRow() === 0) {
      sh.appendRow(HEADERS);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
    } else if (sh.getRange(1, HEADERS.length).getValue() === '') {
      sh.getRange(1, HEADERS.length).setValue(HEADERS[HEADERS.length - 1]).setFontWeight('bold');
    }

    sh.appendRow([
      new Date(),
      clean(d.name), clean(d.email), clean(d.phone),
      clean(d.programme), clean(d.level),
      d.consent ? 'Yes' : 'No',
      clean(d.source), clean(d.page),
      score
    ]);
    return json({ ok: true });
  } catch (err) {
    return json({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// Run this once from the editor (pick "authorize" in the function menu, then Run)
// to give the script permission to reach Google's reCAPTCHA check.
function authorize() {
  UrlFetchApp.fetch('https://www.google.com/recaptcha/api/siteverify', { method: 'post', muteHttpExceptions: true });
}

// keep cells short and stop text being read as a spreadsheet formula
function clean(v) {
  const s = String(v == null ? '' : v).slice(0, 300);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
