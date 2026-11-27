/**
 * DS-160 form -> Google Sheet.
 * Paste this into the Sheet's Extensions > Apps Script, then
 * Deploy > New deployment > Web app, Execute as: Me, Who has access: Anyone.
 *
 * It only writes. Nothing here lets anyone read the Sheet.
 * Each phone has its own form ID, so sending again updates that
 * person's row instead of adding a new one.
 */
const SHEET_NAME = 'Responses';
const HEADERS = ['Form ID', 'Person', 'Name', 'Role', 'Last sent', 'Pages to fill later', 'Answers', 'Raw answers (JSON)'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const body = JSON.parse(e && e.postData ? e.postData.contents : '{}');
    if (!body || typeof body.sid !== 'string' || !/^[a-z0-9]{8,40}$/.test(body.sid) ||
        !Array.isArray(body.people) || body.people.length < 1 || body.people.length > 3) {
      return reply({ ok: false });
    }
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName(SHEET_NAME);
    if (!sh) {
      sh = ss.insertSheet(SHEET_NAME);
      sh.appendRow(HEADERS);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
      sh.setColumnWidth(7, 500);
    }
    const ids = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues() : [];
    body.people.forEach(function (p, i) {
      p = p || {};
      const row = [
        body.sid, i + 1, safe(p.name, 200), safe(p.role, 50), new Date(),
        safe((Array.isArray(p.later) ? p.later : []).join('\n'), 5000),
        safe(p.text, 45000), safe(JSON.stringify(p.answers || {}), 45000),
      ];
      const at = ids.findIndex(function (r) { return r[0] === body.sid && Number(r[1]) === i + 1; });
      if (at >= 0) sh.getRange(at + 2, 1, 1, row.length).setValues([row]);
      else sh.appendRow(row);
    });
    return reply({ ok: true });
  } catch (err) {
    return reply({ ok: false });
  } finally {
    lock.releaseLock();
  }
}

// Opening the address in a browser shows nothing from the Sheet.
function doGet() { return reply({ ok: true }); }

// Plain text only: anything that starts like a formula is stored as text.
function safe(v, max) {
  let s = v == null ? '' : String(v);
  if (s.length > max) s = s.slice(0, max);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function reply(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
