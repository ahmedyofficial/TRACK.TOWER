/**
 * YEHIA - ربط الموقع بـ Google Sheet
 * 1) افتح Google Sheet جديد ثم Extensions > Apps Script (السكريبت يتربط بالشيت تلقائياً).
 * 2) لو السكريبت مش مربوط بشيت: حط ID الشيت في SHEET_ID تحت.
 * البيانات بتتخزن في تاب اسمه YEHIA_DATA (key | part | value).
 */
var SHEET_ID = '';          // اختياري: ID الشيت لو السكريبت مش مربوط بيه
var DATA_SHEET = 'YEHIA_DATA';
// كلمة مرور التعديل: غيّرها لحاجة قوية. الناس التانية بتشوف العرض فقط.
var ADMIN_PASSWORD = 'غيّر-كلمة-المرور-دي';
var CHUNK = 40000;          // حد الخلية 50000 حرف

function getSpreadsheet_() {
  var ss = SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('السكريبت مش مربوط بشيت. حط SHEET_ID في أول الكود.');
  return ss;
}

function getSheet_() {
  var ss = getSpreadsheet_();
  var sh = ss.getSheetByName(DATA_SHEET);
  if (!sh) {
    sh = ss.insertSheet(DATA_SHEET);
    sh.getRange(1, 1, 1, 3).setValues([['key', 'part', 'value']]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function loadAll_() {
  var sh = getSheet_();
  var last = sh.getLastRow();
  var out = {};
  if (last < 2) return out;
  var rows = sh.getRange(2, 1, last - 1, 3).getValues();
  var parts = {};
  rows.forEach(function (r) {
    if (!r[0]) return;
    (parts[r[0]] = parts[r[0]] || []).push({ i: Number(r[1]) || 0, v: String(r[2]) });
  });
  Object.keys(parts).forEach(function (k) {
    out[k] = parts[k].sort(function (a, b) { return a.i - b.i; }).map(function (p) { return p.v; }).join('');
    if (out[k] === '') delete out[k];
  });
  return out;
}

function doGet() {
  var html = HtmlService.createHtmlOutputFromFile('Index').getContent();
  var json = JSON.stringify(loadAll_()).replace(/</g, '\\u003c');
  html = html.replace('/*__INITIAL_DATA__*/null', function () { return json; });
  return HtmlService.createHtmlOutput(html)
    .setTitle('YEHIA | متابعة أوامر الأبراج')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// بيتنادى من الموقع كل ما تتغير البيانات
function checkPassword(pw) {
  if (!ADMIN_PASSWORD || String(pw) !== ADMIN_PASSWORD) {
    Utilities.sleep(1000); // يبطّئ التخمين
    return false;
  }
  return true;
}

function saveKey(key, value, pw) {
  if (!ADMIN_PASSWORD || String(pw) !== ADMIN_PASSWORD) {
    Utilities.sleep(1000);
    throw new Error('غير مصرح: كلمة المرور غلط');
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sh = getSheet_();
    var last = sh.getLastRow();
    var keep = [];
    if (last > 1) {
      keep = sh.getRange(2, 1, last - 1, 3).getValues().filter(function (r) { return r[0] !== key; });
    }
    value = String(value || '');
    var add = [];
    for (var i = 0, p = 0; i < value.length; i += CHUNK, p++) add.push([key, p, value.substr(i, CHUNK)]);
    var all = keep.concat(add);
    if (last > 1) sh.getRange(2, 1, last - 1, 3).clearContent();
    if (all.length) {
      sh.getRange(2, 1, all.length, 3).setNumberFormat('@').setValues(all);
    }
    return true;
  } finally {
    lock.releaseLock();
  }
}
