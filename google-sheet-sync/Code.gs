/**
 * סנכרון "מחסן ביתי" ⇄ גיליון גוגל (גרסה 2: כל האפליקציה).
 * רץ בשרתי Google (Apps Script) כל 5 דקות, גם כשהאפליקציה סגורה.
 *
 * לשוניות:
 *   מוצרים        — קריאה ועדכון: שם, קטגוריה, כמות, מינימום, ברשימת קניות (כן/לא), כמות לקנות, יחידה.
 *                   שורה חדשה (בלי מזהה) = מוצר חדש. שינוי כמות נרשם גם כתנועת מלאי.
 *   קניות         — תצוגה בלבד: המוצרים שברשימת הקניות. מוסיפים/מורידים מהרשימה בלשונית "מוצרים".
 *   פרטים אישיים  — קריאה ועדכון. שורה חדשה = פרט חדש. הקובץ/תמונה — תצוגה בלבד.
 *   מתכונים       — קריאה ועדכון: שם, קטגוריה, מועדף (כן/לא), טקסט המתכון. שורה חדשה = מתכון חדש.
 *   תנועות        — תצוגה בלבד: 300 התנועות האחרונות.
 * מחיקת שורה בגיליון לא מוחקת כלום באפליקציה. שינוי בלשונית לתצוגה בלבד נדרס בסנכרון הבא.
 *
 * איך מזהים שינוי בגיליון: אחרי כל סנכרון נשמרת "טביעת אצבע" של כל תא בלשונית הנסתרת "_סנכרון".
 * תא שהשתנה מאז = שינוי שנעשה בגיליון, והוא נכתב לאפליקציה. כל השאר נכתב מהאפליקציה לגיליון.
 * הכתיבה ל-Firebase עם ETag (if-match), כמו באפליקציה — אין דריסה של שינוי שנעשה באותו רגע.
 */
var FIREBASE_URL = 'https://warehouse-sync-fcfd6-default-rtdb.asia-southeast1.firebasedatabase.app/wh_1276374bcaa2ee53f6dfc384/warehouse.json';
var SHEET_ID = '1s1RnkHK9_PGK14MWvI9LK-o52s4jvgleUyxeoIMYg1c';
var TZ = 'Asia/Jerusalem';
var SNAP_SHEET = '_סנכרון';
var MAX_CELL = 49000;   // גוגל שיטס מגביל תא ל-50,000 תווים

function byCatName_(a, b) { return cmp_(a.category, b.category) || cmp_(a.name, b.name); }

// עמודות: [כותרת, שדה, סוג]   סוגים: id | text | num | bool | html | ro (תצוגה בלבד)
var TABS = [
  { name: 'מוצרים', coll: 'products', counter: 'nextProductId', required: 'name', sort: byCatName_,
    cols: [['מזהה', 'id', 'id'], ['שם', 'name', 'text'], ['קטגוריה', 'category', 'text'], ['כמות', 'quantity', 'num'],
           ['מינימום', 'minQuantity', 'num'], ['ברשימת קניות', 'shopping', 'bool'], ['כמות לקנות', 'shopQty', 'num'], ['יחידה', 'shopUnit', 'text']],
    defaults: { category: 'אחר', quantity: 0, minQuantity: 1 } },
  { name: 'קניות', view: 'shopping',
    cols: [['מזהה', 'id', 'ro'], ['שם', 'name', 'ro'], ['קטגוריה', 'category', 'ro'], ['כמות לקנות', 'shopQty', 'ro'], ['יחידה', 'shopUnit', 'ro'], ['במלאי', 'quantity', 'ro']] },
  { name: 'פרטים אישיים', coll: 'personal', counter: 'nextPersonalId', required: 'name', sort: byCatName_,
    cols: [['מזהה', 'id', 'id'], ['שם', 'name', 'text'], ['סוג', 'category', 'text'], ['מספר', 'number', 'text'],
           ['בנק', 'bankName', 'text'], ['סניף', 'bankBranch', 'text'], ['חשבון', 'bankAccount', 'text'], ['קובץ', 'image', 'ro']],
    defaults: { category: 'אחר' } },
  { name: 'מתכונים', coll: 'recipes', counter: 'nextRecipeId', required: 'name', sort: byCatName_,
    cols: [['מזהה', 'id', 'id'], ['שם', 'name', 'text'], ['קטגוריה', 'category', 'text'], ['מועדף', 'favorite', 'bool'], ['מתכון', 'content', 'html']],
    defaults: { category: 'מאכלים', content: '' } },
  { name: 'תנועות', view: 'movements',
    cols: [['תאריך', 'date', 'ro'], ['שעה', 'time', 'ro'], ['מוצר', 'product', 'ro'], ['סוג', 'kind', 'ro'], ['כמות', 'quantity', 'ro'], ['הערה', 'note', 'ro'], ['מי', 'by', 'ro']] }
];

/** הפעלה (וגם אחרי כל עדכון קוד): אישור הרשאות, טריגר כל 5 דקות, סנכרון ראשון */
function setup() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'syncNow') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('syncNow').timeBased().everyMinutes(5).create();
  syncNow();
  Logger.log('✅ הסנכרון הופעל (גרסה 2 — כל הלשוניות). הגיליון: https://docs.google.com/spreadsheets/d/' + SHEET_ID);
}

function syncNow() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return;
  try {
    for (var attempt = 0; attempt < 3; attempt++) {
      if (syncOnce_() !== 'conflict') return;
      Utilities.sleep(1500);   // מישהו שמר באמצע — קוראים שוב וממזגים
    }
  } finally {
    lock.releaseLock();
  }
}

function syncOnce_() {
  var db = fetchDb_();
  var data = db.data;
  if (!data || !Array.isArray(data.products)) throw new Error('לא הצלחתי לקרוא את המחסן מ-Firebase');
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var snap = readSnap_(ss);
  var now = new Date();
  var changed = false, log = [];

  // 1. שינויים מהגיליון → לאפליקציה
  TABS.forEach(function (tab) {
    if (tab.view) return;
    var res = applyEdits_(data, tab, readRows_(getTab_(ss, tab), tab), snap, now);
    if (res.changed) { changed = true; log = log.concat(res.log); }
  });
  if (changed) {
    Logger.log('מהגיליון לאפליקציה:\n' + log.join('\n'));
    data.lastModified = Date.now();
    if (putDb_(data, db.etag) === 'conflict') return 'conflict';
  }

  // 2. המצב העדכני → לגיליון, ושמירת טביעות אצבע לפעם הבאה
  var newSnap = {};
  TABS.forEach(function (tab) {
    var values = buildValues_(data, tab);
    writeTab_(getTab_(ss, tab), tab, values);
    if (tab.view) return;
    values.slice(1).forEach(function (row) {
      var h = {};
      tab.cols.forEach(function (c, j) {
        if (c[2] === 'id' || c[2] === 'ro') return;
        h[c[1]] = row.truncated && row.truncated[j] ? 'T' : hash_(norm_(row[j], c[2]));
      });
      newSnap[tab.coll + '|' + row[0]] = h;
    });
  });
  writeSnap_(ss, newSnap);
  return changed ? 'saved' : 'ok';
}

/** משווה כל תא לטביעת האצבע מהסנכרון הקודם, ומחיל על האפליקציה רק את מה ששונה בגיליון */
function applyEdits_(data, tab, rows, snap, now) {
  var list = data[tab.coll] || (data[tab.coll] = []);
  var byId = {};
  list.forEach(function (r) { if (r) byId[String(r.id)] = r; });
  var changed = false, log = [];
  rows.forEach(function (row) {
    var id = String(row.id === undefined || row.id === null ? '' : row.id).trim();
    if (id) {
      var rec = byId[id], s = snap[tab.coll + '|' + id];
      if (!rec || !s) return;   // נמחק באפליקציה, או שורה שעוד לא סונכרנה
      tab.cols.forEach(function (c) {
        var key = c[1], type = c[2];
        if (type === 'id' || type === 'ro') return;
        if (s[key] === undefined || s[key] === 'T') return;   // עמודה חדשה / תא ארוך שנחתך — לא נוגעים
        var v = norm_(row[key], type);
        if (hash_(v) === s[key]) return;                      // לא שונה בגיליון
        if (v === norm_(fromDb_(rec[key], type), type)) return;
        if (v === '' && (type === 'num' || key === tab.required)) return;   // תא שנמחק או מספר לא תקין — מתעלמים
        var before = rec[key];
        rec[key] = toDb_(v, type);
        if (type === 'bool' && !rec[key]) delete rec[key];
        if (tab.coll === 'products' && key === 'shopping' && rec.shopping && !rec.shopQty) rec.shopQty = 1;
        if (tab.coll === 'products' && key === 'quantity') movement_(data, rec, Number(before) || 0, rec.quantity, now);
        changed = true; log.push(tab.name + ': ' + (rec.name || id) + ' — ' + c[0]);
      });
    } else if (String(row[tab.required] || '').trim()) {
      if (!data[tab.counter]) data[tab.counter] = Math.max.apply(null, [0].concat(list.map(function (x) { return Number(x && x.id) || 0; }))) + 1;
      var nr = { id: data[tab.counter]++ };
      tab.cols.forEach(function (c) {
        if (c[2] === 'id' || c[2] === 'ro') return;
        var v = norm_(row[c[1]], c[2]);
        if (v === '') return;
        nr[c[1]] = toDb_(v, c[2]);
        if (c[2] === 'bool' && !nr[c[1]]) delete nr[c[1]];
      });
      Object.keys(tab.defaults || {}).forEach(function (k) { if (nr[k] === undefined) nr[k] = tab.defaults[k]; });
      if (tab.coll === 'products' && nr.shopping && !nr.shopQty) nr.shopQty = 1;
      list.push(nr);
      if (tab.coll === 'products' && nr.quantity) movement_(data, nr, 0, nr.quantity, now);
      changed = true; log.push(tab.name + ': חדש — ' + nr.name);
    }
  });
  return { changed: changed, log: log };
}

function movement_(data, p, before, after, now) {
  if (before === after) return;
  if (!data.movements) data.movements = [];
  if (!data.nextMovementId) data.nextMovementId = 1;
  data.movements.push({
    id: data.nextMovementId++, productId: p.id, type: after > before ? 'in' : 'out',
    quantity: Math.round(Math.abs(after - before) * 1000) / 1000,
    note: 'עדכון מהגיליון', date: Utilities.formatDate(now, TZ, 'd.M.yyyy'), ts: now.getTime(), by: 'גיליון'
  });
}

// ── המרות: ערך באפליקציה ⇄ ערך בגיליון ⇄ ערך להשוואה ──
function norm_(v, type) {
  if (v === null || v === undefined) return '';
  if (type === 'num') {
    if (String(v).trim() === '') return '';
    var n = Number(String(v).replace(',', '.').trim());
    return isNaN(n) || n < 0 ? '' : String(n);
  }
  if (type === 'bool') {
    var s = String(v).trim().toLowerCase();
    return (s === 'כן' || s === 'true' || s === 'v' || s === '✓' || s === '✔' || s === '1') ? 'כן' : 'לא';
  }
  return String(v).replace(/\r\n/g, '\n').trim();
}
function fromDb_(v, type) {
  if (type === 'bool') return v ? 'כן' : 'לא';
  if (type === 'html') return htmlToText_(v);
  return v === undefined || v === null ? '' : v;
}
function toDb_(v, type) {
  if (type === 'num') return Number(v);
  if (type === 'bool') return v === 'כן';
  if (type === 'html') return textToHtml_(v);
  return v;
}
function htmlToText_(h) {
  return String(h || '').replace(/<br\s*\/?>/gi, '\n').replace(/<\/(p|div|li|h\d)>/gi, '\n').replace(/<[^>]+>/g, '')
    .replace(/&nbsp;/g, ' ').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&#39;/g, "'").replace(/&amp;/g, '&')
    .replace(/[ \t]+\n/g, '\n').replace(/\n{3,}/g, '\n\n').trim();
}
function textToHtml_(t) {
  return String(t || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/\n/g, '<br>');
}
function hash_(s) {
  var h = 5381; s = String(s);
  for (var i = 0; i < s.length; i++) h = ((h * 33) ^ s.charCodeAt(i)) >>> 0;
  return h.toString(36) + ':' + s.length;
}
function cmp_(a, b) { return String(a || '').localeCompare(String(b || ''), 'he'); }

// ── התוכן של כל לשונית ──
function buildValues_(data, tab) {
  var head = tab.cols.map(function (c) { return c[0]; });
  var rows;
  if (tab.view === 'shopping') {
    rows = (data.products || []).filter(function (p) { return p && p.shopping; }).sort(byCatName_)
      .map(function (p) { return [p.id, p.name || '', p.category || '', p.shopQty == null ? 1 : p.shopQty, p.shopUnit || "יח'", p.quantity || 0]; });
  } else if (tab.view === 'movements') {
    var names = {};
    (data.products || []).forEach(function (p) { if (p) names[p.id] = p.name; });
    var kinds = { 'in': 'כניסה', 'out': 'יציאה' };
    rows = (data.movements || []).filter(Boolean).slice(-300).reverse().map(function (m) {
      return [m.date || '', m.ts ? Utilities.formatDate(new Date(m.ts), TZ, 'HH:mm') : '', names[m.productId] || 'מוצר שנמחק',
              kinds[m.type] || 'תיקון', m.quantity == null ? '' : m.quantity, m.note || '', m.by || ''];
    });
  } else {
    rows = (data[tab.coll] || []).filter(Boolean).slice().sort(tab.sort).map(function (r) {
      var trunc = {};
      var row = tab.cols.map(function (c, j) {
        var v = fromDb_(r[c[1]], c[2]);
        if (c[2] === 'num' && v === '') v = c[1] === 'minQuantity' ? 1 : (c[1] === 'quantity' ? 0 : '');
        if (c[1] === 'image' && v) v = /^https?:/.test(v) ? v : '(קובץ שמור באפליקציה)';
        if (typeof v === 'string' && v.length > MAX_CELL) { v = v.slice(0, MAX_CELL); trunc[j] = true; }
        return v;
      });
      row.truncated = trunc;
      return row;
    });
  }
  return [head].concat(rows);
}

function getTab_(ss, tab) {
  var sh = ss.getSheetByName(tab.name);
  if (!sh && tab.coll === 'products') {
    sh = ss.getSheets()[0];      // הלשונית הראשונה מגרסה 1 — מקבלת את השם "מוצרים"
    sh.setName(tab.name);
  }
  if (!sh) sh = ss.insertSheet(tab.name);
  return sh;
}

function readRows_(sh, tab) {
  var last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, tab.cols.length).getValues().map(function (v) {
    var o = {};
    tab.cols.forEach(function (c, j) { o[c[1]] = v[j]; });
    return o;
  });
}

function sameValues_(cur, values) {
  return cur.length === values.length && cur.every(function (r, i) {
    return r.length >= values[i].length && values[i].every(function (v, j) { return String(r[j]) === String(v); })
      && r.slice(values[i].length).every(function (x) { return x === ''; });
  });
}

function writeTab_(sh, tab, values) {
  if (sameValues_(sh.getDataRange().getValues(), values)) return;   // אין שינוי — לא נוגעים בגיליון
  var n = tab.cols.length;
  sh.clearContents();
  // עמודות שאינן מספרים בפורמט טקסט: ת"ז/חשבון שומרים 0 בהתחלה, ותאריכים לא הופכים לתאריך של שיטס
  tab.cols.forEach(function (c, j) {
    if (c[2] !== 'num' && !(tab.view && /כמות|במלאי|מזהה/.test(c[0]))) sh.getRange(1, j + 1, sh.getMaxRows(), 1).setNumberFormat('@');
  });
  sh.getRange(1, 1, values.length, n).setValues(values.map(function (r) { return r.slice(0, n); }));
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, n).setFontWeight('bold');
  sh.setRightToLeft(true);
}

// ── טביעות האצבע (לשונית נסתרת "_סנכרון") ──
function readSnap_(ss) {
  var sh = ss.getSheetByName(SNAP_SHEET);
  var snap = {};
  if (!sh || sh.getLastRow() < 1) return snap;
  sh.getRange(1, 1, sh.getLastRow(), 2).getValues().forEach(function (r) {
    if (r[0]) { try { snap[r[0]] = JSON.parse(r[1]); } catch (e) {} }
  });
  return snap;
}
function writeSnap_(ss, snap) {
  var sh = ss.getSheetByName(SNAP_SHEET);
  if (!sh) { sh = ss.insertSheet(SNAP_SHEET); sh.hideSheet(); }
  var rows = Object.keys(snap).map(function (k) { return [k, JSON.stringify(snap[k])]; });
  if (sameValues_(sh.getDataRange().getValues(), rows)) return;
  sh.clearContents();
  if (rows.length) {
    sh.getRange(1, 1, rows.length, 2).setNumberFormat('@');
    sh.getRange(1, 1, rows.length, 2).setValues(rows);
  }
}

// ── Firebase ──
function fetchDb_() {
  var r = UrlFetchApp.fetch(FIREBASE_URL + '?access_token=' + ScriptApp.getOAuthToken(), {
    headers: { 'X-Firebase-ETag': 'true' }, muteHttpExceptions: true
  });
  if (r.getResponseCode() !== 200) throw new Error('Firebase: ' + r.getResponseCode() + ' ' + r.getContentText().slice(0, 200));
  var h = r.getHeaders();
  return { data: JSON.parse(r.getContentText()), etag: h['ETag'] || h['Etag'] || h['etag'] };
}

function putDb_(data, etag) {
  var r = UrlFetchApp.fetch(FIREBASE_URL + '?access_token=' + ScriptApp.getOAuthToken(), {
    method: 'put', contentType: 'application/json', payload: JSON.stringify(data),
    headers: etag ? { 'if-match': etag } : {}, muteHttpExceptions: true
  });
  if (r.getResponseCode() === 412) return 'conflict';
  if (r.getResponseCode() !== 200) throw new Error('Firebase PUT: ' + r.getResponseCode() + ' ' + r.getContentText().slice(0, 200));
  return 'ok';
}
