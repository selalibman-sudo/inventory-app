/**
 * ניהול מלאי והזמנות – כפר הנופש רמות
 * Apps Script שיושב בתוך הגיליון ומשמש כ"שליח" בין האתר בטלפון לבין Google Sheets.
 *
 * שלבי הקמה:
 * 1. שנה את SECRET לטקסט ארוך ואקראי משלך (באנגלית ומספרים, 20 תווים ומעלה).
 * 2. הרץ פעם אחת את הפונקציה setup  (היא יוצרת את כל הלשוניות).
 * 3. פרסם: פריסה > פריסה חדשה > אפליקציית אינטרנט.
 */

// ===== הגדרות =====
const SECRET = 'CHANGE_ME_TO_A_LONG_RANDOM_TEXT';
const TZ = 'Asia/Jerusalem';

const SH = {
  PRODUCTS: 'מוצרים',
  COUNTS: 'ספירות',
  ORDERS: 'הזמנות',
  IMPORT: 'ייבוא_הזמנה',
  TRACK: 'מעקב_אספקות',
  LOG: 'יומן_שליחות',
  VEG: 'ירקות',
  VEG_ORDERS: 'הזמנות_ירקות',
  PHOTOS: 'תמונות',
  NOTES: 'הערות',
  ORDER: 'סדר_תצוגה'
};

const WAREHOUSES = [
  'יבשים', 'מקרר שתייה', 'מקפיא פילסברי חיצוני', 'מקפיא בשר', 'מקרר ירקות',
  'מקרר סלטים', 'מקפיא פילסברי פנימי', 'מתכלים', 'טקסטיל ולובנה', 'ביגוד', 'משק'
];

const HEADERS = {
  PRODUCTS: ['מק"ט', 'שם מוצר', 'מחסן', 'יחידת מפעל (ספירה)', 'יחידת קנייה (הזמנה)', 'קישור תמונה (לא חובה)', 'מלאי בטחון (לעתיד)', 'פעיל (כן/לא)', 'ספק מועדף'],
  COUNTS: ['תאריך ושעה', 'מחסן', 'מק"ט', 'שם מוצר', 'כמות נספרה (יח\' מפעל)', 'יחידה', 'מזהה שליחה'],
  ORDERS: ['תאריך ושעה', 'מזהה הזמנה', 'מק"ט', 'שם מוצר', 'כמות להזמנה (יח\' קנייה)', 'יחידה', 'מחסן מקור', 'סטטוס', 'מזהה שליחה'],
  IMPORT: ['מק"ט', 'כמות'],
  TRACK: ['שם הספק', 'תאריך הזמנה יוצאת', 'סטטוס אספקה', 'יום אספקה', 'הערות/חוסרים', 'קישור קובץ ההזמנה'],
  LOG: ['מזהה שליחה', 'זמן', 'סוג'],
  VEG: ['ספק', 'פריט', 'יחידה (יחיד)', 'יחידה (רבים)'],
  VEG_ORDERS: ['תאריך ושעה', 'ספק', 'פריט', 'כמות', 'יחידה', 'מזהה שליחה'],
  PHOTOS: ['מק"ט', 'תמונה (base64)', 'עודכן'],
  NOTES: ['תאריך ושעה', 'מק"ט', 'שם מוצר', 'הערה'],
  ORDER: ['תחום', 'סדר (JSON)', 'עודכן']
};

// ===== הקמה (מריצים פעם אחת) =====
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(SH).forEach(function (key) {
    let sheet = ss.getSheetByName(SH[key]);
    if (!sheet) sheet = ss.insertSheet(SH[key]);
    const hdr = HEADERS[key];
    sheet.getRange(1, 1, 1, hdr.length).setValues([hdr]).setFontWeight('bold').setBackground('#e8f0fe');
    sheet.setFrozenRows(1);
    sheet.setRightToLeft(true);
  });

  // מק"ט תמיד כטקסט
  ss.getSheetByName(SH.PRODUCTS).getRange('A2:A').setNumberFormat('@');
  ss.getSheetByName(SH.COUNTS).getRange('C2:C').setNumberFormat('@');
  ss.getSheetByName(SH.ORDERS).getRange('C2:C').setNumberFormat('@');
  ss.getSheetByName(SH.IMPORT).getRange('A2:A').setNumberFormat('@');

  // רשימה נפתחת של מחסנים בלשונית מוצרים
  const whRule = SpreadsheetApp.newDataValidation().requireValueInList(WAREHOUSES, true).setAllowInvalid(false).build();
  ss.getSheetByName(SH.PRODUCTS).getRange('C2:C2000').setDataValidation(whRule);

  // רשימות נפתחות במעקב אספקות
  const track = ss.getSheetByName(SH.TRACK);
  track.getRange('C2:C1000').setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(['טרם סופק', 'סופק', 'סופק חלקית'], true).build());
  track.getRange('D2:D1000').setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(['ראשון', 'שני', 'שלישי', 'רביעי', 'חמישי', 'שישי'], true).build());

  // מוחק את הלשונית הריקה שנוצרת עם גיליון חדש
  ['Sheet1', 'גיליון1'].forEach(function (n) {
    const s = ss.getSheetByName(n);
    if (s && ss.getSheets().length > 1) ss.deleteSheet(s);
  });
  SpreadsheetApp.getUi().alert('ההקמה הסתיימה. עכשיו אפשר לפרסם את הקוד.');
}

// ===== קריאה (GET) =====
function doGet(e) {
  try {
    const p = e.parameter || {};
    if (!authorized_(p.token)) return json_({ ok: false, error: 'unauthorized' });
    if (p.action === 'ping') return json_({ ok: true, time: now_() });
    if (p.action === 'products') return json_({ ok: true, warehouses: WAREHOUSES, products: readProducts_(), veg: readVeg_(), last: readLast_(), notes: readNotes_(), order: readOrder_() });
    if (p.action === 'photos') return json_({ ok: true, photos: readPhotos_() });
    if (p.action === 'state') return json_(Object.assign({ ok: true }, openOrderState_()));
    if (p.action === 'history') return json_({ ok: true, counts: tail_(SH.COUNTS, 7, 400), orders: tail_(SH.ORDERS, 9, 800), veg: tail_(SH.VEG_ORDERS, 6, 300) });
    if (p.action === 'track') return json_({ ok: true, rows: tail_(SH.TRACK, 6, 500, true) });
    return json_({ ok: false, error: 'unknown action' });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

// ===== כתיבה (POST) =====
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const body = JSON.parse(e.postData.contents);
    if (!authorized_(body.token)) return json_({ ok: false, error: 'unauthorized' });

    if (body.action === 'submit') return json_(submit_(body));
    if (body.action === 'closeOrder') return json_(closeOrder_(body));
    if (body.action === 'submitVeg') return json_(submitVeg_(body));
    if (body.action === 'saveOrder') return json_(saveOrder_(body));
    if (body.action === 'note') return json_(addNote_(body));
    if (body.action === 'photo') return json_(savePhoto_(body));
    if (body.action === 'trackSave') return json_(trackSave_(body));
    return json_({ ok: false, error: 'unknown action' });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

// ===== אישור ספירה והזמנה של מחסן אחד =====
// body: { id, warehouse, counts:[{sku,name,qty,unit}], orders:[{sku,name,qty,unit}] }
function submit_(body) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!body.id) return { ok: false, error: 'missing id' };
  if (seen_(body.id)) return { ok: true, duplicate: true, openOrderId: currentOrderId_(false) };

  const ts = now_();
  const counts = (body.counts || []).filter(function (r) { return r.qty !== '' && r.qty !== null && r.qty !== undefined; });
  const orders = (body.orders || []).filter(function (r) { return Number(r.qty) !== 0 && r.qty !== '' && r.qty !== null && r.qty !== undefined; });

  if (counts.length) {
    appendRows_(ss.getSheetByName(SH.COUNTS), counts.map(function (r) {
      return [ts, body.warehouse, String(r.sku), r.name || '', Number(r.qty), r.unit || '', body.id];
    }));
  }
  let orderId = currentOrderId_(false);
  if (orders.length) {
    orderId = currentOrderId_(true);
    appendRows_(ss.getSheetByName(SH.ORDERS), orders.map(function (r) {
      return [ts, orderId, String(r.sku), r.name || '', Number(r.qty), r.unit || '', body.warehouse, 'פתוחה', body.id];
    }));
  }
  log_(body.id, 'submit');
  return { ok: true, counted: counts.length, ordered: orders.length, openOrderId: orderId };
}

// ===== סגירת ההזמנה: איחוד כל המחסנים לקובץ ייבוא אחד =====
function closeOrder_(body) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!body.id) return { ok: false, error: 'missing id' };
  if (seen_(body.id)) return { ok: true, duplicate: true };

  const state = openOrderState_();
  if (!state.lines.length) return { ok: false, error: 'אין שורות פתוחות להזמנה' };

  // ייבוא_הזמנה: מק"ט + כמות, מאוחד
  const imp = ss.getSheetByName(SH.IMPORT);
  imp.getRange(2, 1, Math.max(imp.getLastRow() - 1, 1), 2).clearContent();
  const rows = state.lines.map(function (l) { return [String(l.sku), l.qty]; });
  imp.getRange(2, 1, rows.length, 1).setNumberFormat('@');
  imp.getRange(2, 1, rows.length, 2).setValues(rows);

  // סימון השורות כנסגרו
  const ord = ss.getSheetByName(SH.ORDERS);
  const last = ord.getLastRow();
  if (last > 1) {
    const range = ord.getRange(2, 8, last - 1, 1);
    const vals = range.getValues().map(function (r) { return [r[0] === 'פתוחה' ? 'נסגרה' : r[0]]; });
    range.setValues(vals);
  }
  PropertiesService.getScriptProperties().deleteProperty('OPEN_ORDER_ID');
  log_(body.id, 'closeOrder');
  return { ok: true, orderId: state.orderId, lines: rows.length };
}

// ===== ירקות: body { id, lines:[{supplier,name,qty,unit}] } =====
function submitVeg_(body) {
  if (!body.id) return { ok: false, error: 'missing id' };
  if (seen_(body.id)) return { ok: true, duplicate: true };
  const lines = (body.lines || []).filter(function (l) { return Number(l.qty) > 0; });
  if (lines.length) {
    const ts = now_();
    const sh = sheet_(SH.VEG_ORDERS);
    sh.getRange(sh.getLastRow() + 1, 1, lines.length, 6).setValues(lines.map(function (l) {
      return [ts, l.supplier, l.name, Number(l.qty), l.unit || '', body.id];
    }));
  }
  log_(body.id, 'veg');
  return { ok: true, lines: lines.length };
}

// ===== סדר תצוגה מותאם (גרירה באפליקציה): body { scope, keys:[...] } =====
function saveOrder_(body) {
  if (!body.scope || !body.keys) return { ok: false, error: 'missing data' };
  const json = JSON.stringify(body.keys);
  if (json.length > 45000) return { ok: false, error: 'order too long' };
  const sh = sheet_(SH.ORDER);
  sh.getRange('B2:B').setNumberFormat('@');
  const f = sh.createTextFinder(String(body.scope)).matchEntireCell(true).findNext();
  const row = f && f.getColumn() === 1 ? f.getRow() : sh.getLastRow() + 1;
  sh.getRange(row, 1, 1, 3).setValues([[String(body.scope), json, now_()]]);
  return { ok: true };
}

function readOrder_() {
  const sh = sheet_(SH.ORDER), last = sh.getLastRow(), out = {};
  if (last < 2) return out;
  sh.getRange(2, 1, last - 1, 2).getValues().forEach(function (r) {
    try { if (r[0] !== '') out[String(r[0])] = JSON.parse(r[1]); } catch (e) {}
  });
  return out;
}

// ===== ספירה אחרונה לכל מוצר =====
function readLast_() {
  const sh = sheet_(SH.COUNTS), last = sh.getLastRow(), out = {};
  if (last < 2) return out;
  sh.getRange(2, 1, last - 1, 6).getDisplayValues().forEach(function (r) {
    out[String(r[2])] = { q: r[4], u: r[5], t: r[0], w: r[1] };
  });
  return out;
}

// ===== הערות למוצר: body { id, sku, name, text } =====
function addNote_(body) {
  if (!body.id || !body.sku || !body.text) return { ok: false, error: 'missing data' };
  if (seen_(body.id)) return { ok: true, duplicate: true };
  const sh = sheet_(SH.NOTES);
  sh.getRange('B2:B').setNumberFormat('@');
  sh.getRange(sh.getLastRow() + 1, 1, 1, 4).setValues([[now_(), String(body.sku), body.name || '', String(body.text)]]);
  log_(body.id, 'note');
  return { ok: true };
}

function readNotes_() {
  const sh = sheet_(SH.NOTES), last = sh.getLastRow(), out = {};
  if (last < 2) return out;
  sh.getRange(2, 1, last - 1, 4).getDisplayValues().forEach(function (r) {
    const k = String(r[1]); (out[k] = out[k] || []).push([r[0], r[3]]);
  });
  return out;
}

// ===== תמונת מוצר (קטנה, base64) =====
function savePhoto_(body) {
  if (!body.sku || !body.data) return { ok: false, error: 'missing data' };
  if (String(body.data).length > 45000) return { ok: false, error: 'photo too large' };
  const sh = sheet_(SH.PHOTOS);
  sh.getRange('A2:A').setNumberFormat('@');
  const f = sh.createTextFinder(String(body.sku)).matchEntireCell(true).findNext();
  const row = f && f.getColumn() === 1 ? f.getRow() : sh.getLastRow() + 1;
  sh.getRange(row, 1, 1, 3).setValues([[String(body.sku), body.data, now_()]]);
  return { ok: true };
}

function readPhotos_() {
  const sh = sheet_(SH.PHOTOS);
  const last = sh.getLastRow();
  const out = {};
  if (last < 2) return out;
  sh.getRange(2, 1, last - 1, 2).getValues().forEach(function (r) { if (r[0] !== '' && r[1]) out[String(r[0])] = r[1]; });
  return out;
}

// ===== מעקב אספקות: החלפת כל השורות =====
function trackSave_(body) {
  const sh = sheet_(SH.TRACK);
  const rows = (body.rows || []).map(function (r) {
    const a = []; for (let i = 0; i < 6; i++) a.push(r[i] === undefined || r[i] === null ? '' : String(r[i])); return a;
  });
  const last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, 6).clearContent();
  if (rows.length) {
    sh.getRange(2, 1, rows.length, 6).setNumberFormat('@');
    sh.getRange(2, 1, rows.length, 6).setValues(rows);
  }
  return { ok: true, rows: rows.length };
}

// ===== עזרים =====
function sheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    Object.keys(SH).forEach(function (k) {
      if (SH[k] === name) { sh.getRange(1, 1, 1, HEADERS[k].length).setValues([HEADERS[k]]).setFontWeight('bold'); }
    });
    sh.setFrozenRows(1); sh.setRightToLeft(true);
  }
  return sh;
}

// מחזיר את השורות האחרונות (החדשות ראשונות) – asArray=true להחזיר מערכים
function tail_(name, cols, max, inOrder) {
  const sh = sheet_(name);
  const last = sh.getLastRow();
  if (last < 2) return [];
  const n = Math.min(max, last - 1);
  const vals = sh.getRange(last - n + 1, 1, n, cols).getDisplayValues();
  return inOrder ? vals : vals.reverse();
}

function readVeg_() {
  const sh = sheet_(SH.VEG);
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, 4).getValues()
    .filter(function (r) { return r[0] !== '' && r[1] !== ''; })
    .map(function (r) { return { supplier: String(r[0]), name: String(r[1]), one: String(r[2] || 'קרטון'), many: String(r[3] || r[2] || 'קרטונים') }; });
}

function readProducts_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH.PRODUCTS);
  const last = sheet.getLastRow();
  if (last < 2) return [];
  const vals = sheet.getRange(2, 1, last - 1, 10).getValues();
  const out = [];
  vals.forEach(function (r) {
    if (r[0] === '' || String(r[7]).trim() === 'לא') return;
    out.push({
      sku: String(r[0]), name: r[1], warehouse: r[2],
      countUnit: r[3], buyUnit: r[4], image: r[5] || '', safety: r[6] === '' ? null : r[6], supplier: String(r[8] || ''), shelf: r[9] === '' ? '' : String(r[9])
    });
  });
  return out;
}

function openOrderState_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH.ORDERS);
  const last = sheet.getLastRow();
  const totals = {};
  let orderId = PropertiesService.getScriptProperties().getProperty('OPEN_ORDER_ID') || null;
  if (last > 1) {
    sheet.getRange(2, 1, last - 1, 9).getValues().forEach(function (r) {
      if (r[7] !== 'פתוחה') return;
      const k = String(r[2]);
      if (!totals[k]) totals[k] = { sku: k, name: r[3], unit: r[5], qty: 0 };
      totals[k].qty += Number(r[4]);
    });
  }
  const lines = Object.keys(totals).map(function (k) { return totals[k]; }).filter(function (l) { return l.qty !== 0; });
  return { orderId: orderId, lines: lines };
}

function currentOrderId_(create) {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('OPEN_ORDER_ID');
  if (!id && create) {
    id = 'ORD-' + Utilities.formatDate(new Date(), TZ, 'yyyyMMdd-HHmm');
    props.setProperty('OPEN_ORDER_ID', id);
  }
  return id || null;
}

function appendRows_(sheet, rows) {
  const start = sheet.getLastRow() + 1;
  sheet.getRange(start, 3, rows.length, 1).setNumberFormat('@'); // עמודת מק"ט
  sheet.getRange(start, 1, rows.length, rows[0].length).setValues(rows);
}

function seen_(id) {
  const log = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH.LOG);
  return !!log.createTextFinder(String(id)).matchEntireCell(true).findNext();
}

function log_(id, type) {
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH.LOG).appendRow([String(id), now_(), type]);
}

function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); }

function authorized_(token) {
  return SECRET !== 'CHANGE_ME_TO_A_LONG_RANDOM_TEXT' && token === SECRET;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
