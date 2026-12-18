/**
 * «نبض» survey receiver.
 * Paste into the Apps Script editor of your Google Sheet (Extensions > Apps Script).
 * Each POST from the questionnaire appends one row to the "responses" sheet.
 * The dashboard reads rows only with the key stored in Script Properties (DASH_KEY).
 */
const SHEET_NAME = 'responses';
const MAX_BYTES = 30000;

function doGet() {
  return out_({ ok: true, service: 'nabz' });
}

function doPost(e) {
  let body;
  try {
    const raw = (e && e.postData && e.postData.contents) || '';
    if (raw.length > MAX_BYTES) return out_({ ok: false, error: 'too large' });
    body = JSON.parse(raw);
  } catch (err) {
    return out_({ ok: false, error: 'bad json' });
  }
  if (body && body.action === 'read') return read_(body.key);
  return save_(body);
}

function save_(body) {
  if (!body || typeof body.rid !== 'string' || !/^[A-Za-z0-9-]{8,64}$/.test(body.rid) ||
      typeof body.qv !== 'string' || !body.row || typeof body.row !== 'object') {
    return out_({ ok: false, error: 'bad payload' });
  }
  const row = { received_at: new Date(), rid: body.rid, qv: clean_(body.qv) };
  Object.keys(body.row).forEach(function (k) {
    if (/^[A-Za-z0-9_]{1,40}$/.test(k)) row[k] = clean_(body.row[k]);
  });
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = sheet_();
    const lastCol = sh.getLastColumn();
    let header = lastCol ? sh.getRange(1, 1, 1, lastCol).getValues()[0] : [];
    const ridCol = header.indexOf('rid');
    if (ridCol >= 0 && sh.getLastRow() > 1) {
      const rids = sh.getRange(2, ridCol + 1, sh.getLastRow() - 1, 1).getValues().map(function (r) { return r[0]; });
      if (rids.indexOf(body.rid) >= 0) return out_({ ok: true, duplicate: true });
    }
    const missing = Object.keys(row).filter(function (k) { return header.indexOf(k) < 0; });
    if (missing.length) {
      header = header.concat(missing);
      sh.getRange(1, 1, 1, header.length).setValues([header]);
    }
    sh.appendRow(header.map(function (k) { return row[k] === undefined ? '' : row[k]; }));
    return out_({ ok: true });
  } finally {
    lock.releaseLock();
  }
}

function read_(key) {
  const k = PropertiesService.getScriptProperties().getProperty('DASH_KEY');
  if (!k || key !== k) return out_({ ok: false, error: 'key' });
  const v = sheet_().getDataRange().getValues();
  if (!v.length || !v[0].length || v[0][0] === '') return out_({ ok: true, header: [], rows: [] });
  return out_({ ok: true, header: v[0], rows: v.slice(1) });
}

// Numbers stay numbers. Text is cut short and can never start a formula in the sheet.
function clean_(v) {
  if (v === null || v === undefined) return '';
  if (typeof v === 'number') return isFinite(v) ? v : '';
  if (typeof v === 'boolean') return v ? 1 : 0;
  let s = String(v).slice(0, 200);
  if (/^[=+\-@\t\r]/.test(s)) s = "'" + s;
  return s;
}

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/** Run once from the editor: makes a new dashboard key and prints it in the execution log. */
function setKey() {
  const key = Utilities.getUuid();
  PropertiesService.getScriptProperties().setProperty('DASH_KEY', key);
  Logger.log('Dashboard key: ' + key);
}
