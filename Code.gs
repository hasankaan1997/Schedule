/** @OnlyCurrentDoc */
/**
 * Front Desk Schedule — shared storage
 * Paste into Extensions → Apps Script of a Google Sheet, then Deploy → New deployment → Web app.
 *   Execute as: Me      Who has access: Anyone
 * Viewing is open to anyone with the page; saving needs the PIN below.
 */
const EDIT_PIN = 'CHANGE-ME';   // live PIN is set only in the deployed script   // ← pick a PIN for managers

function doGet() {
  const cfgSheet = sheet_('Config'), daySheet = sheet_('Days');
  const cfgRaw = cfgSheet.getRange('A1').getValue();
  const days = {};
  const last = daySheet.getLastRow();
  if (last > 0) {
    daySheet.getRange(1, 1, last, 2).getDisplayValues().forEach(([k, v]) => {
      if (k && v) try { days[k] = JSON.parse(v); } catch (e) {}
    });
  }
  return json_({ config: cfgRaw ? JSON.parse(cfgRaw) : null, days });
}

function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'bad request' }); }
  if (String(body.pin) !== EDIT_PIN) return json_({ ok: false, error: 'pin' });

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    if (body.config) sheet_('Config').getRange('A1').setValue(JSON.stringify(body.config));
    const days = body.days || {};
    const keys = Object.keys(days);
    if (keys.length) {
      const sh = sheet_('Days');
      const last = sh.getLastRow();
      const rowOf = {};
      if (last > 0) sh.getRange(1, 1, last, 1).getDisplayValues().forEach(([k], i) => rowOf[k] = i + 1);
      const appends = [];
      keys.forEach(k => {
        const v = JSON.stringify(days[k]);
        if (rowOf[k]) sh.getRange(rowOf[k], 2).setValue(v);
        else appends.push([k, v]);
      });
      if (appends.length) {
        appends.sort((a, b) => a[0] < b[0] ? -1 : 1);
        sh.getRange(sh.getLastRow() + 1, 1, appends.length, 2).setNumberFormat('@').setValues(appends);
      }
    }
    return json_({ ok: true });
  } finally {
    lock.releaseLock();
  }
}

function sheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(name) || ss.insertSheet(name);
}
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
