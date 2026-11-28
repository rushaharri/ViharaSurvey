/**
 * Central collector for the Viharamahadevi survey.
 * Setup: open the target Google Sheet > Extensions > Apps Script, paste this,
 * then Deploy > New deployment > Web app > Execute as: Me, Who has access: Anyone.
 * Paste the Web app URL into the researcher portal's "Google Sheet URL" field.
 */
const SHEET_NAME = 'Responses';
const RAW_SHEET = 'Raw JSON';

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const item = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
    const raw = ss.getSheetByName(RAW_SHEET) || ss.insertSheet(RAW_SHEET);

    // Skip duplicates (a retry after a lost reply must not add a second row)
    const ids = raw.getLastRow() ? raw.getRange(1, 1, raw.getLastRow(), 1).getValues().flat() : [];
    if (!ids.includes(item.submissionId)) {
      if (sheet.getLastRow() === 0) {
        const L = 'ABCDEFGHIJK'.split('');
        sheet.appendRow(['Submitted at', 'Participant', 'Visit frequency', 'Score', 'Accuracy',
          ...L.map(l => 'Order ' + l), ...L.map(l => 'Result ' + l)]);
      }
      sheet.appendRow(item.sheetRow);
      raw.appendRow([item.submissionId, JSON.stringify(item.submission)]);
    }
    return out({ ok: true });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet() { return out({ ok: true, service: 'viharamahadevi-survey' }); }

function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
