/** @OnlyCurrentDoc */
// סקריפט מסירות בלבד, לגיליון שממנו מוסרים את החולצות.
// פריסה: Deploy > New deployment > Web app, Execute as: Me, Who has access: Anyone.

const TABS = { orders: 'הזמנות', settings: 'הגדרות' };

function doPost(e) {
  return json_(safe_(function () {
    const body = JSON.parse(e.postData.contents);
    let res;
    if (body && body.action === 'deliveries') res = listDeliveries_(body);
    else if (body && body.action === 'deliver') res = setDelivered_(body);
    else throw new Error('פעולה לא מוכרת');
    res.ok = true;
    return res;
  }));
}

function safe_(fn) {
  try {
    return fn();
  } catch (err) {
    return { ok: false, error: String((err && err.message) || err), code: (err && err.code) || '' };
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------------- מסירות ---------------- */
// אתר המסירות (deliveries.html) קורא את לשונית "הזמנות" ומסמן מסירה בשתי עמודות חדשות.
// הגישה מוגנת בקוד שנקבע בלשונית "הגדרות" בשורה "קוד מסירות".

const DELIVERY = { status: 'סטטוס מסירה', info: 'פרטי מסירה', done: 'נמסרה', pinSetting: 'קוד מסירות' };

function pinError_(msg) {
  const err = new Error(msg);
  err.code = 'pin';
  return err;
}

function checkPin_(pin) {
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('deliveryPinFails') || 0);
  if (fails >= 30) throw pinError_('יותר מדי ניסיונות שגויים. נסו שוב בעוד 10 דקות');
  const row = rows_(SpreadsheetApp.getActiveSpreadsheet(), TABS.settings)
    .filter(function (r) { return String(r[0] || '').trim() === DELIVERY.pinSetting; })[0];
  const want = row ? String(row[1] == null ? '' : row[1]).trim() : '';
  if (!want) throw pinError_('לא הוגדר קוד מסירות בלשונית "הגדרות"');
  if (String(pin == null ? '' : pin).trim() !== want) {
    cache.put('deliveryPinFails', String(fails + 1), 600);
    throw pinError_('הקוד שגוי');
  }
}

function ordersSheet_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TABS.orders);
  if (!sh) throw new Error('לא נמצאה לשונית "' + TABS.orders + '"');
  return sh;
}

/** מוצא את עמודות המסירה לפי הכותרת, ויוצר אותן אחרי העמודה האחרונה שיש בה תוכן אם חסרות */
function deliveryColumns_(sh) {
  function find() {
    const head = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getDisplayValues()[0]
      .map(function (h) { return String(h).trim(); });
    return { st: head.indexOf(DELIVERY.status) + 1, inf: head.indexOf(DELIVERY.info) + 1 };
  }
  let c = find();
  if (c.st && c.inf) return c;
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    c = find();
    let next = sh.getLastColumn();
    if (!c.st) { c.st = ++next; sh.getRange(1, c.st).setValue(DELIVERY.status).setFontWeight('bold'); }
    if (!c.inf) { c.inf = ++next; sh.getRange(1, c.inf).setValue(DELIVERY.info).setFontWeight('bold'); }
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return c;
}

/** מזהה שורה שלא תלוי במספר השורה, למקרה שמישהו מיין או הוסיף שורות בזמן המסירות */
function deliveryKey_(r) {
  return [r[1], r[2], r[5], r[6], r[7], r[8]].map(function (x) { return String(x).trim(); }).join('|');
}

function listDeliveries_(body) {
  checkPin_(body.pin);
  const sh = ordersSheet_();
  const c = deliveryColumns_(sh);
  const last = sh.getLastRow();
  const rows = [];
  if (last >= 2) {
    const width = Math.max(c.st, c.inf, 9);
    sh.getRange(2, 1, last - 1, width).getDisplayValues().forEach(function (r, i) {
      if (!String(r[1]).trim() && !String(r[2]).trim()) return;
      rows.push({
        r: i + 2, k: deliveryKey_(r),
        id: r[1], name: r[2], phone: r[3], print: r[5], shirt: r[6], size: r[7],
        qty: Number(r[8]) || 1,
        done: String(r[c.st - 1]).trim() === DELIVERY.done,
        info: r[c.inf - 1]
      });
    });
  }
  return { rows: rows, at: Date.now() };
}

function setDelivered_(body) {
  checkPin_(body.pin);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = ordersSheet_();
    const c = deliveryColumns_(sh);
    const last = sh.getLastRow();
    const width = Math.max(c.st, c.inf, 9);
    const key = String(body.k || '');
    let row = Math.floor(Number(body.r));
    const same = row >= 2 && row <= last &&
      deliveryKey_(sh.getRange(row, 1, 1, width).getDisplayValues()[0]) === key;
    if (!same) {
      const i = last >= 2 ? sh.getRange(2, 1, last - 1, width).getDisplayValues()
        .findIndex(function (r) { return deliveryKey_(r) === key; }) : -1;
      if (i < 0) throw new Error('השורה לא נמצאה בטבלה. רעננו את הרשימה');
      row = i + 2;
    }
    const done = body.done === true;
    const tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
    const who = clean_(body.by, 40);
    const info = done ? cellText_((who ? who + ' · ' : '') + Utilities.formatDate(new Date(), tz, 'dd/MM HH:mm')) : '';
    sh.getRange(row, c.st).setValue(done ? DELIVERY.done : '');
    sh.getRange(row, c.inf).setValue(info);
    SpreadsheetApp.flush();
    return { r: row, k: key, done: done, info: info };
  } finally {
    lock.releaseLock();
  }
}

function cellText_(s) {
  return /^[=+\-@\t\r]/.test(s) ? "'" + s : s;
}

function rows_(ss, name) {
  const sh = ss.getSheetByName(name);
  if (!sh) return [];
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, Math.max(sh.getLastColumn(), 1)).getValues();
}

function clean_(v, max) {
  return String(v == null ? '' : v).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, max);
}
