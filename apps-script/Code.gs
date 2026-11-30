/**
 * رسائل الدكاترة — نادي العلوم البيولوجية
 * Backend for https://q8hitman.github.io/bsc-letters/
 *
 * Sheet "الرسائل":  الوقت | اسم الدكتور (كما كتبه الطالب) | الرسالة | اسم الطالب | الدكتور (من قائمتنا) | موافقة | المعرّف
 * Sheet "الدكاترة": اسم الدكتور | الرمز | الرابط الخاص
 *
 * A doctor only ever sees rows where "موافقة" is ticked AND "الدكتور (من قائمتنا)" is that doctor.
 * Deleting a row removes the message for good.
 * The members' review page (admin.html) talks to this script with ADMIN_KEY, which lives only in the
 * deployed project (Secret.js), never in the public GitHub copy.
 */

const SITE_URL = 'https://q8hitman.github.io/bsc-letters/letter.html';
const MSG = 'الرسائل';
const DOC = 'الدكاترة';
const MAX_LEN = 800;
const C = { TIME: 1, TYPED: 2, TEXT: 3, NAME: 4, DOCTOR: 5, OK: 6, ID: 7 };

function onOpen() {
  ensure();
  SpreadsheetApp.getUi()
    .createMenu('📬 رسائل الدكاترة')
    .addItem('تجهيز الشيت (أول مرة بس)', 'setup')
    .addItem('إنشاء روابط الدكاترة', 'makeLinks')
    .addToUi();
}

// Creates the tabs the first time anything runs, so no manual setup step is needed.
function ensure() {
  const ss = SpreadsheetApp.getActive();
  const m = ss.getSheetByName(MSG);
  if (!m || !ss.getSheetByName(DOC) || m.getRange(1, C.ID).getValue() === '') setup();
}

function setup() {
  const ss = SpreadsheetApp.getActive();
  const m = ss.getSheetByName(MSG) || ss.insertSheet(MSG);
  const d = ss.getSheetByName(DOC) || ss.insertSheet(DOC);

  m.getRange(1, 1, 1, 7).setValues([['الوقت', 'اسم الدكتور (كما كتبه الطالب)', 'الرسالة', 'اسم الطالب', 'الدكتور (من قائمتنا)', 'موافقة ✅', 'المعرّف']]);
  d.getRange(1, 1, 1, 3).setValues([['اسم الدكتور', 'الرمز', 'الرابط الخاص']]);

  [m, d].forEach(s => {
    s.setRightToLeft(true);
    s.setFrozenRows(1);
    s.getRange(1, 1, 1, s.getLastColumn()).setFontWeight('bold').setBackground('#ffc4df');
  });

  m.getRange('E2:E').setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInRange(d.getRange('A2:A'), true).setAllowInvalid(false).build()
  );
  m.setColumnWidth(1, 140); m.setColumnWidth(2, 200); m.setColumnWidth(3, 440);
  m.setColumnWidth(4, 140); m.setColumnWidth(5, 200); m.setColumnWidth(6, 90); m.setColumnWidth(7, 110);
  m.getRange('C:C').setWrap(true);
  d.setColumnWidth(1, 220); d.setColumnWidth(2, 200); d.setColumnWidth(3, 520);

  const sheet1 = ss.getSheetByName('Sheet1') || ss.getSheetByName('ورقة1');
  if (sheet1 && sheet1.getLastRow() === 0 && ss.getSheets().length > 2) ss.deleteSheet(sheet1);
}

function newToken() { return Utilities.getUuid().replace(/-/g, '').slice(0, 20); }

function makeLinks() {
  const d = SpreadsheetApp.getActive().getSheetByName(DOC);
  const n = d.getLastRow();
  if (n < 2) { SpreadsheetApp.getUi().alert('اكتب أسماء الدكاترة في عمود "اسم الدكتور" أول.'); return; }
  const rows = d.getRange(2, 1, n - 1, 3).getValues();
  rows.forEach(r => {
    if (String(r[0]).trim() && !r[1]) r[1] = newToken();
    if (r[1]) r[2] = SITE_URL + '?d=' + r[1];
  });
  d.getRange(2, 1, n - 1, 3).setValues(rows);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const b = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    ensure();
    if (b.action) return out(admin(b));
    return out(submit(b));
  } catch (err) {
    return out({ ok: false, error: 'server' });
  } finally {
    lock.releaseLock();
  }
}

// A student sends a message.
function submit(b) {
  const doctor = clean(b.doctor, 80);
  const text = clean(b.message, MAX_LEN);
  const name = clean(b.name, 60);
  if (doctor.length < 4 || text.length < 6) return { ok: false, error: 'missing' };
  const m = SpreadsheetApp.getActive().getSheetByName(MSG);
  m.appendRow([new Date(), doctor, text, name, '', false, newToken().slice(0, 12)]);
  m.getRange(m.getLastRow(), C.OK).insertCheckboxes();
  return { ok: true };
}

// A doctor opens their private link.
function doGet(e) {
  const key = String((e && e.parameter && e.parameter.d) || '').trim();
  if (!/^[a-f0-9]{16,32}$/.test(key)) return out({ ok: false, error: 'notfound' });

  ensure();
  const ss = SpreadsheetApp.getActive();
  const docs = ss.getSheetByName(DOC).getDataRange().getValues().slice(1);
  const row = docs.find(r => String(r[1]) === key);
  if (!row) return out({ ok: false, error: 'notfound' });

  const doctor = String(row[0]).trim();
  const messages = ss.getSheetByName(MSG).getDataRange().getValues().slice(1)
    .filter(r => r[C.OK - 1] === true && String(r[C.DOCTOR - 1]).trim() === doctor && String(r[C.TEXT - 1]).trim())
    .map(r => ({ text: String(r[C.TEXT - 1]), name: String(r[C.NAME - 1] || '') }));

  return out({ ok: true, doctor: doctor, messages: messages });
}

/* ---------- members' review page ---------- */

function admin(b) {
  const real = (typeof ADMIN_KEY === 'string') ? ADMIN_KEY : '';
  if (!real || String(b.key || '') !== real) return { ok: false, error: 'denied' };

  const ss = SpreadsheetApp.getActive();
  const m = ss.getSheetByName(MSG);
  const d = ss.getSheetByName(DOC);

  if (b.action === 'list') return listAll(m, d);

  if (b.action === 'addDoctor') {
    const name = String(b.name || '').trim().slice(0, 80);
    if (name.length < 3) return { ok: false, error: 'name' };
    const names = doctorRows(d).map(r => r.name);
    if (names.indexOf(name) === -1) {
      const t = newToken();
      d.appendRow(["'" + name, t, SITE_URL + '?d=' + t]);
    }
    return listAll(m, d);
  }

  if (b.action === 'removeDoctor') {
    const name = String(b.name || '').trim();
    const n = d.getLastRow();
    if (n >= 2) {
      const names = d.getRange(2, 1, n - 1, 1).getValues().map(r => String(r[0]).trim());
      for (let i = names.length - 1; i >= 0; i--) if (names[i] === name) d.deleteRow(i + 2);
    }
    const last = m.getLastRow();
    if (last >= 2) {
      const r = m.getRange(2, C.DOCTOR, last - 1, 2);
      const v = r.getValues();
      let changed = false;
      v.forEach(x => { if (String(x[0]).trim() === name) { x[0] = ''; x[1] = false; changed = true; } });
      if (changed) r.setValues(v);
    }
    return listAll(m, d);
  }

  const row = findRow(m, String(b.id || ''));
  if (!row) return { ok: false, error: 'gone' };

  if (b.action === 'update') {
    if ('doctor' in b) {
      const doc = String(b.doctor || '').trim();
      if (doc && doctorRows(d).map(r => r.name).indexOf(doc) === -1) return { ok: false, error: 'doctor' };
      m.getRange(row, C.DOCTOR).setValue(doc ? "'" + doc : '');
      if (!doc) m.getRange(row, C.OK).setValue(false);
    }
    if ('approved' in b) {
      const docNow = String(m.getRange(row, C.DOCTOR).getValue()).trim();
      if (b.approved && !docNow) return { ok: false, error: 'needDoctor' };
      m.getRange(row, C.OK).setValue(!!b.approved);
    }
    return listAll(m, d);
  }

  if (b.action === 'delete') {
    m.deleteRow(row);
    return listAll(m, d);
  }
  return { ok: false, error: 'action' };
}

function doctorRows(d) {
  const n = d.getLastRow();
  if (n < 2) return [];
  return d.getRange(2, 1, n - 1, 3).getValues()
    .filter(r => String(r[0]).trim())
    .map(r => ({ name: String(r[0]).trim(), link: r[1] ? SITE_URL + '?d=' + r[1] : '' }));
}

// Gives every message row an id (older rows may not have one) and returns the row number for an id.
function ids(m) {
  const n = m.getLastRow();
  if (n < 2) return [];
  const range = m.getRange(2, C.ID, n - 1, 1);
  const vals = range.getValues();
  let changed = false;
  vals.forEach(v => { if (!v[0]) { v[0] = newToken().slice(0, 12); changed = true; } });
  if (changed) range.setValues(vals);
  return vals.map(v => String(v[0]));
}

function findRow(m, id) {
  if (!id) return 0;
  const i = ids(m).indexOf(id);
  return i === -1 ? 0 : i + 2;
}

function listAll(m, d) {
  const idList = ids(m);
  const n = m.getLastRow();
  const rows = n < 2 ? [] : m.getRange(2, 1, n - 1, 7).getValues();
  const messages = rows.map((r, i) => ({
    id: idList[i],
    time: r[0] instanceof Date ? r[0].toISOString() : '',
    typed: String(r[C.TYPED - 1] || ''),
    text: String(r[C.TEXT - 1] || ''),
    name: String(r[C.NAME - 1] || ''),
    doctor: String(r[C.DOCTOR - 1] || '').trim(),
    approved: r[C.OK - 1] === true
  })).filter(x => x.text.trim());
  const doctors = doctorRows(d).map(doc => Object.assign(doc, {
    approved: messages.filter(x => x.approved && x.doctor === doc.name).length
  }));
  return { ok: true, messages: messages.reverse(), doctors: doctors };
}

function clean(v, max) {
  v = String(v == null ? '' : v).replace(/\r\n/g, '\n').trim().slice(0, max);
  return v ? "'" + v : v;   // leading ' keeps it plain text (no formulas, dates or #ERROR)
}

function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
