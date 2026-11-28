/**
 * Central collector for the Viharamahadevi survey. Writes into "Sheet1" using the
 * existing layout: Participant No | Timestamp | Score (/11) | Time Taken (s) |
 * A..K (placement order of each monument, 1 = placed first) | Raw Placements JSON | Submission ID
 *
 * Setup: open the Google Sheet > Extensions > Apps Script, paste this over the old code,
 * Deploy > New deployment > Web app > Execute as: Me, Who has access: Anyone.
 * Paste the Web app URL into the researcher portal's "Google Sheet URL" field.
 */
const SHEET_NAME = 'Sheet1';
const LETTERS = 'ABCDEFGHIJK'.split('');

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const item = JSON.parse(e.postData.contents);
    const sub = item.submission;
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);

    if (sheet.getLastRow() === 0) {
      sheet.appendRow(['Participant No', 'Timestamp', 'Score (/11)', 'Time Taken (s)']
        .concat(LETTERS, ['Raw Placements JSON', 'Submission ID']));
    }
    sheet.getRange(1, 17).setValue('Submission ID');

    // Skip duplicates (a retry after a lost reply must not add a second row)
    const last = sheet.getLastRow();
    const ids = last > 1 ? sheet.getRange(2, 17, last - 1, 1).getValues().flat() : [];
    if (!ids.includes(item.submissionId)) {
      const started = new Date(sub.participant.startedAt).getTime();
      const ended = new Date(sub.submittedAt).getTime();
      const seconds = isFinite(started) && isFinite(ended) ? Math.round((ended - started) / 1000) : '';
      const orders = LETTERS.map(l => (sub.monumentOrders[l] || {}).orderNum || '');
      sheet.appendRow([sub.participant.participantNo, sub.submittedAt, sub.score, seconds]
        .concat(orders, [JSON.stringify(sub), item.submissionId]));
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
