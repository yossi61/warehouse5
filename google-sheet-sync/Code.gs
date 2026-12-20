/**
 * סנכרון "מחסן ביתי" ⇄ גיליון גוגל "מחסן ביתי – מוצרים".
 * רץ בשרתי Google (Apps Script) כל 5 דקות, גם כשהאפליקציה סגורה:
 *  1. קורא את המחסן מ-Firebase ואת הגיליון.
 *  2. שינויים שנעשו בגיליון (כמות, מינימום, שם, קטגוריה, שורה חדשה) → נכתבים ל-Firebase (עם תנועת מלאי).
 *  3. כותב לגיליון את המצב העדכני של כל המוצרים.
 * רק מוצרים עוברים לגיליון — לא פרטים אישיים, לא מתכונים.
 * הכתיבה ל-Firebase עם ETag (if-match), בדיוק כמו האפליקציה, כך שאין דריסה של שינוי שנעשה באמצע.
 */
var FIREBASE_URL = 'https://warehouse-sync-fcfd6-default-rtdb.asia-southeast1.firebasedatabase.app/wh_1276374bcaa2ee53f6dfc384/warehouse.json';
var SHEET_ID = '1s1RnkHK9_PGK14MWvI9LK-o52s4jvgleUyxeoIMYg1c';
var HEADERS = ['מזהה', 'שם', 'קטגוריה', 'כמות', 'מינימום'];
var TZ = 'Asia/Jerusalem';

/** הפעלה ראשונה: מאשרים הרשאות, יוצרים סנכרון אוטומטי כל 5 דקות ומסנכרנים פעם אחת */
function setup() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'syncNow') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('syncNow').timeBased().everyMinutes(5).create();
  syncNow();
  Logger.log('✅ הסנכרון הופעל. הגיליון: https://docs.google.com/spreadsheets/d/' + SHEET_ID);
}

/** סנכרון אחד (רץ אוטומטית כל 5 דקות; אפשר גם להריץ ידנית) */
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
  var sh = SpreadsheetApp.openById(SHEET_ID).getSheets()[0];
  var props = PropertiesService.getScriptProperties();
  var snapshot = JSON.parse(props.getProperty('snapshot') || '{}');

  var res = applySheetEdits_(data, readSheetRows_(sh), snapshot, new Date());
  if (res.changed) {
    data.lastModified = Date.now();
    if (putDb_(data, db.etag) === 'conflict') return 'conflict';
  }
  var values = buildValues_(data.products);
  writeSheet_(sh, values);
  props.setProperty('snapshot', JSON.stringify(snapshotOf_(data.products)));
  return res.changed ? 'saved' : 'ok';
}

/** הלב של הסנכרון: משווה את הגיליון לתמונה מהסנכרון הקודם, ומחיל על המחסן רק מה ששונה בגיליון */
function applySheetEdits_(data, rows, snapshot, now) {
  var byId = {};
  data.products.forEach(function (p) { byId[String(p.id)] = p; });
  var date = Utilities.formatDate(now, TZ, 'd.M.yyyy');
  var changed = false, log = [];
  function move(p, before, after) {
    if (!data.movements) data.movements = [];
    if (!data.nextMovementId) data.nextMovementId = 1;
    data.movements.push({
      id: data.nextMovementId++, productId: p.id, type: after > before ? 'in' : 'out',
      quantity: Math.round(Math.abs(after - before) * 1000) / 1000,
      note: 'עדכון מהגיליון', date: date, ts: now.getTime(), by: 'גיליון'
    });
  }
  rows.forEach(function (r) {
    var id = String(r.id || '').trim();
    var name = String(r.name || '').trim(), cat = String(r.category || '').trim();
    var qty = num_(r.qty), min = num_(r.min);
    if (id) {
      var p = byId[id], s = snapshot[id];
      if (!p || !s) return;   // מוצר שנמחק באפליקציה, או שורה שעוד לא סונכרנה
      if (name && name !== s.name && name !== p.name) { p.name = name; changed = true; log.push('שם: ' + name); }
      if (cat && cat !== s.category && cat !== p.category) { p.category = cat; changed = true; log.push('קטגוריה: ' + name); }
      if (qty !== null && qty !== s.qty && qty !== (p.quantity || 0)) {
        var before = p.quantity || 0; p.quantity = qty; move(p, before, qty); changed = true; log.push('כמות: ' + p.name + ' ' + before + '→' + qty);
      }
      if (min !== null && min !== s.min && min !== (p.minQuantity || 0)) { p.minQuantity = min; changed = true; log.push('מינימום: ' + p.name + ' → ' + min); }
    } else if (name) {
      // שורה חדשה בלי מזהה → מוצר חדש
      if (!data.nextProductId) data.nextProductId = Math.max.apply(null, [0].concat(data.products.map(function (x) { return Number(x.id) || 0; }))) + 1;
      var np = { id: data.nextProductId++, name: name, category: cat || 'אחר', quantity: qty || 0, minQuantity: min === null ? 1 : min };
      data.products.push(np); byId[String(np.id)] = np;
      if (np.quantity) move(np, 0, np.quantity);
      changed = true; log.push('מוצר חדש: ' + name);
    }
  });
  if (log.length) Logger.log(log.join('\n'));
  return { changed: changed, log: log };
}

function num_(v) {
  if (v === '' || v === null || v === undefined) return null;
  var n = Number(String(v).replace(',', '.').trim());
  return isNaN(n) || n < 0 ? null : n;
}

function readSheetRows_(sh) {
  var last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, HEADERS.length).getValues().map(function (v) {
    return { id: v[0], name: v[1], category: v[2], qty: v[3], min: v[4] };
  });
}

function buildValues_(products) {
  var list = products.slice().sort(function (a, b) {
    return String(a.category || '').localeCompare(String(b.category || ''), 'he') || String(a.name || '').localeCompare(String(b.name || ''), 'he');
  });
  return [HEADERS].concat(list.map(function (p) {
    return [p.id, p.name || '', p.category || '', p.quantity || 0, p.minQuantity == null ? 1 : p.minQuantity];
  }));
}

function writeSheet_(sh, values) {
  var cur = sh.getDataRange().getValues();
  var same = cur.length === values.length && cur.every(function (r, i) {
    return values[i].every(function (v, j) { return String(r[j]) === String(v); });
  });
  if (same) return;   // אין שינוי — לא נוגעים בגיליון
  sh.clearContents();
  sh.getRange(1, 1, values.length, HEADERS.length).setValues(values);
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
  sh.setRightToLeft(true);
}

function snapshotOf_(products) {
  var s = {};
  products.forEach(function (p) {
    s[String(p.id)] = { name: p.name || '', category: p.category || '', qty: p.quantity || 0, min: p.minQuantity == null ? 1 : p.minQuantity };
  });
  return s;
}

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
