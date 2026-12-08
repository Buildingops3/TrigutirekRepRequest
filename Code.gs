/**
 * TriGutirek XR · Rep request form → Google Sheet
 * Paste into the sheet: Extensions → Apps Script. Then Deploy → New deployment → Web app
 * (Execute as: Me · Who has access: Anyone). Copy the Web app URL into SCRIPT_URL in index.html.
 */
const SHEET_ID = '1_Wp0V_oJDWZdKGm5KItYXRcSa2s2UquQlPQZhWHi_wI';
const SHEET_NAME = 'Responses';

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.consent !== 'Yes') return out({ ok: false, error: 'consent' });
    const sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName(SHEET_NAME);
    const ts = Utilities.formatDate(new Date(), 'Asia/Riyadh', 'yyyy-MM-dd HH:mm');
    const t = v => String(v || '').slice(0, 200);           // trim and cap length
    const txt = v => v ? "'" + t(v) : '';                    // keep as text (keeps the + and leading zeros)
    sh.appendRow([
      ts, t(d.source), t(d.fullName), t(d.specialty), t(d.hospital), t(d.city),
      txt(d.mobile), t(d.email), t(d.visited), t(d.contact), t(d.time), t(d.topic),
      txt(d.scfhs), t(d.consent), '', 'New', ''
    ]);
    return out({ ok: true });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
