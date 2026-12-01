/**
 * AI Predictions 2027 — Google Sheet backend.
 *
 * Setup (one time, ~2 minutes):
 *  1. Create a Google Sheet. Extensions → Apps Script. Replace Code.gs with this file. Save.
 *  2. Deploy → New deployment → type "Web app".
 *       Execute as: Me    Who has access: Anyone
 *     Authorize, then copy the Web app URL (ends in /exec).
 *  3. Paste that URL into SCRIPT_URL at the top of index.html.
 *
 * Submissions land in the "Predictions" tab of the Sheet. The script only appends rows;
 * it has no way to read them back, so the form link is safe to share widely.
 *
 * After editing this script, use Deploy → Manage deployments → Edit → Version: New version,
 * so the /exec URL stays the same.
 */

const SHEET_NAME = 'Predictions';

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const data = JSON.parse(e.postData.contents || '{}');
    if (data.website) return json({ ok: true }); // honeypot: bots fill it, people never see it
    const name = clean(data.name, 200);
    const prediction = clean(data.prediction, 5000);
    if (!name || !prediction) return json({ ok: false, error: 'missing' });
    sheet().appendRow([new Date(), name, prediction]);
    return json({ ok: true });
  } catch (err) {
    return json({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function sheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.appendRow(['Submitted', 'Name', 'Prediction']);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, 3).setFontWeight('bold');
    sh.setColumnWidth(2, 180);
    sh.setColumnWidth(3, 600);
    sh.getRange('C:C').setWrap(true);
  }
  return sh;
}

// Cap length, and stop entries like "=IMPORTXML(...)" from running as formulas.
function clean(v, max) {
  const s = String(v == null ? '' : v).trim().slice(0, max);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
