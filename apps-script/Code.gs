/**
 * رسائل الدكاترة — نادي العلوم البيولوجية
 * Backend for https://q8hitman.github.io/bsc-letters/
 *
 * Sheet "الرسائل":  الوقت | اسم الدكتور (كما كتبه الطالب) | الرسالة | اسم الطالب | الدكتور (من قائمتنا) | موافقة
 * Sheet "الدكاترة": اسم الدكتور | الرمز | الرابط الخاص
 *
 * A doctor only ever sees rows where "موافقة" is ticked AND "الدكتور (من قائمتنا)" is that doctor.
 * Deleting a row removes the message for good.
 */

const SITE_URL = 'https://q8hitman.github.io/bsc-letters/letter.html';
const MSG = 'الرسائل';
const DOC = 'الدكاترة';
const MAX_LEN = 800;

function onOpen() {
  ensure();
  SpreadsheetApp.getUi()
    .createMenu('📬 رسائل الدكاترة')
    .addItem('تجهيز الشيت (أول مرة بس)', 'setup')
    .addItem('إنشاء روابط الدكاترة', 'makeLinks')
    .addToUi();
}

// Creates the two tabs the first time anything runs, so no manual setup step is needed.
function ensure() {
  const ss = SpreadsheetApp.getActive();
  if (!ss.getSheetByName(MSG) || !ss.getSheetByName(DOC)) setup();
}

function setup() {
  const ss = SpreadsheetApp.getActive();
  const m = ss.getSheetByName(MSG) || ss.insertSheet(MSG);
  const d = ss.getSheetByName(DOC) || ss.insertSheet(DOC);

  m.getRange(1, 1, 1, 6).setValues([['الوقت', 'اسم الدكتور (كما كتبه الطالب)', 'الرسالة', 'اسم الطالب', 'الدكتور (من قائمتنا)', 'موافقة ✅']]);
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
  m.setColumnWidth(4, 140); m.setColumnWidth(5, 200); m.setColumnWidth(6, 90);
  m.getRange('C:C').setWrap(true);
  d.setColumnWidth(1, 220); d.setColumnWidth(2, 200); d.setColumnWidth(3, 520);

  const sheet1 = ss.getSheetByName('Sheet1') || ss.getSheetByName('ورقة1');
  if (sheet1 && sheet1.getLastRow() === 0 && ss.getSheets().length > 2) ss.deleteSheet(sheet1);
}

function makeLinks() {
  const d = SpreadsheetApp.getActive().getSheetByName(DOC);
  const n = d.getLastRow();
  if (n < 2) { SpreadsheetApp.getUi().alert('اكتب أسماء الدكاترة في عمود "اسم الدكتور" أول.'); return; }
  const rows = d.getRange(2, 1, n - 1, 3).getValues();
  rows.forEach(r => {
    if (String(r[0]).trim() && !r[1]) r[1] = Utilities.getUuid().replace(/-/g, '').slice(0, 20);
    if (r[1]) r[2] = SITE_URL + '?d=' + r[1];
  });
  d.getRange(2, 1, n - 1, 3).setValues(rows);
}

// Students send a message.
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const b = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const doctor = clean(b.doctor, 80);
    const text = clean(b.message, MAX_LEN);
    const name = clean(b.name, 60);
    if (doctor.length < 3 || text.length < 5) return out({ ok: false, error: 'missing' });

    ensure();
    const m = SpreadsheetApp.getActive().getSheetByName(MSG);
    m.appendRow([new Date(), doctor, text, name, '']);
    m.getRange(m.getLastRow(), 6).insertCheckboxes();
    return out({ ok: true });
  } catch (err) {
    return out({ ok: false, error: 'server' });
  } finally {
    lock.releaseLock();
  }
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
    .filter(r => r[5] === true && String(r[4]).trim() === doctor && String(r[2]).trim())
    .map(r => ({ text: String(r[2]), name: String(r[3] || '') }));

  return out({ ok: true, doctor: doctor, messages: messages });
}

function clean(v, max) {
  v = String(v == null ? '' : v).replace(/\r\n/g, '\n').trim().slice(0, max);
  return v ? "'" + v : v;   // leading ' keeps it plain text (no formulas, dates or #ERROR)
}

function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
