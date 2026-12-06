/** @OnlyCurrentDoc */

/**
 * הזמנת חולצות צוותיות - Google Apps Script
 * הסקריפט צמוד לגיליון גוגל ומשמש כ"שרת" של האתר שב-GitHub Pages:
 *   GET  -> מחזיר לאתר את הפרינטים, החולצות, המחירים וההגדרות מהגיליון
 *   POST -> בודק הזמנה שנשלחה מהאתר וכותב שורה לכל חולצה בלשונית "הזמנות"
 * הפרינטים, סוגי החולצות, המחירים והקישור לפייבוקס נערכים בלשוניות הגיליון, בלי לגעת בקוד.
 * פריסה: Deploy > New deployment > Web app, Execute as: Me, Who has access: Anyone.
 */

const TABS = {
  orders: 'הזמנות',
  summary: 'סיכום',
  prints: 'פרינטים',
  images: 'תמונות',
  shirts: 'חולצות',
  settings: 'הגדרות'
};

const ORDER_HEADERS = ['תאריך', 'מספר הזמנה', 'שם מלא', 'טלפון', 'מייל', 'פרינט', 'סוג חולצה', 'מידה', 'כמות', 'מחיר ליחידה', 'סהכ לפריט', 'אישור תשלום', 'מזהה שליחה'];
const DEFAULT_PAYBOX = 'https://links.payboxapp.com/oFRZxusD67b';
const DEFAULT_TITLE = 'חנות המרצ׳ של המסייעת';
const DEFAULT_INTRO = 'בוחרים פרינט, סוג חולצה ומידה, משלמים בפייבוקס ושולחים. אפשר להזמין כמה חולצות בהזמנה אחת.';
const DEFAULT_CLOSED = 'ההזמנות נסגרו. תודה לכל מי שהזמין.';
const IMMODEST_NOTE = 'שימו לב: הפרינט הזה אינו צנוע ולכן מוצג מטושטש. לחיצה על התמונה תציג אותו בתצוגה מקדימה.';
const SAMPLE_SIZES = 'S, M, L, XL, XXL';
const TEE_SIZES = 'S, M, L, XL, XXL, XXXL';
const DEFAULT_BANNER = 'לאור הביקוש, החנות נפתחה שוב לזמן מוגבל עבור מי שלא הספיק להזמין.';
const DEFAULT_NOTICE = 'זו הזמנה לרשימת המתנה: היא תצא להדפסה רק אם נגיע לכמות המינימלית שהמדפיס דורש. אם לא נגיע למינימום, התשלום יוחזר.\n' +
  'איסוף: בפתח תקווה, או באירוע הגדודי ב-23.12 ביד בנימין.';
const MAX_ITEMS = 30;
const MAX_QTY = 20;

/** תפריט בגיליון */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('חולצות')
    .addItem('הקמת הלשוניות', 'setup')
    .addItem('טלגרם: חיבור ושליחת הודעת בדיקה', 'telegramTest')
    .addToUi();
}

/** יוצר את הלשוניות החסרות. לא נוגע בלשוניות קיימות. */
function setup() {
  ensureTabs_(SpreadsheetApp.getActiveSpreadsheet());
}

/** האתר מבקש את ההגדרות */
function doGet() {
  return json_(safe_(function () {
    const cfg = getConfig();
    cfg.ok = true;
    return cfg;
  }));
}

/** האתר שולח הזמנה (JSON בגוף הבקשה) */
function doPost(e) {
  return json_(safe_(function () {
    const body = JSON.parse(e.postData.contents);
    let res;
    if (body && body.action === 'deliveries') res = listDeliveries_(body);       // אתר המסירות: רשימה
    else if (body && body.action === 'deliver') res = setDelivered_(body);       // אתר המסירות: סימון
    else res = submitOrder(body);                                                // החנות: הזמנה חדשה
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

/** מחזיר פרינטים, חולצות והגדרות מהגיליון */
function getConfig() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureTabs_(ss);

  const settings = {};
  rows_(ss, TABS.settings).forEach(function (r) {
    const key = String(r[0] || '').trim();
    if (key) settings[key] = r[1];
  });

  // תמונות לפי פרינט וסוג חולצה (מלפנים ומאחור), ומחיר מיוחד לצירוף אם הוגדר
  const variants = {};
  rows_(ss, TABS.images).forEach(function (r) {
    const print = String(r[0] || '').trim();
    const images = [imageUrl_(r[2]), imageUrl_(r[3])].filter(String);
    const price = Number(r[4]);
    const v = { shirt: String(r[1] || '').trim(), images: images };
    if (price > 0) v.price = price;
    if (!print || !(images.length || v.price)) return;
    (variants[print] = variants[print] || []).push(v);
  });

  const prints = rows_(ss, TABS.prints)
    .filter(function (r) { return String(r[0] || '').trim() && yes_(r[4], true); })
    .map(function (r) {
      const name = String(r[0]).trim();
      return {
        name: name,
        image: imageUrl_(r[1]),
        blurred: yes_(r[2], false),
        note: String(r[3] || '').trim(),
        cover: /אחור|back/i.test(String(r[5] || '')) ? 'back' : 'front',
        variants: variants[name] || []
      };
    });

  const shirts = rows_(ss, TABS.shirts)
    .filter(function (r) { return String(r[0] || '').trim() && yes_(r[3], true); })
    .map(function (r) {
      return {
        name: String(r[0]).trim(),
        price: Number(r[1]) || 0,
        sizes: String(r[2] || '').split(/[,\n]+/).map(function (s) { return s.trim(); }).filter(String)
      };
    })
    .filter(function (s) { return s.sizes.length; });

  return {
    title: String(settings['כותרת'] || DEFAULT_TITLE),
    intro: String(settings['טקסט פתיחה'] || DEFAULT_INTRO),
    payboxUrl: payboxUrl_(settings['קישור פייבוקס']),
    banner: String(settings['באנר עליון'] || '').trim(),
    submitNotice: String(settings['הודעה לפני תשלום'] || '').trim(),
    open: yes_(settings['פתוח להזמנות'], true),
    closedText: String(settings['הודעת סגירה'] || DEFAULT_CLOSED),
    prints: prints,
    shirts: shirts
  };
}

/** בודק את ההזמנה וכותב שורה לכל פריט */
function submitOrder(order) {
  const cfg = getConfig();
  if (!cfg.open) throw new Error('ההזמנות סגורות כרגע');
  if (!cfg.payboxUrl) throw new Error('ההזמנות עוד לא נפתחו');
  if (!order || typeof order !== 'object') throw new Error('ההזמנה ריקה');

  const name = clean_(order.name, 80);
  const phone = clean_(order.phone, 20).replace(/[^\d+]/g, '');
  const email = clean_(order.email, 120);
  if (name.length < 2) throw new Error('חסר שם מלא');
  if (!/^0\d{8,9}$/.test(phone) && !/^\+?972\d{8,9}$/.test(phone)) throw new Error('מספר הטלפון לא תקין');
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(email)) throw new Error('כתובת המייל לא תקינה');
  if (order.paid !== true) throw new Error('צריך לאשר שבוצע תשלום');
  const submitId = clean_(order.submitId, 40).replace(/[^\w-]/g, '');

  const items = Array.isArray(order.items) ? order.items : [];
  if (!items.length) throw new Error('לא נבחרו חולצות');
  if (items.length > MAX_ITEMS) throw new Error('יותר מדי פריטים בהזמנה אחת');

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const now = new Date();
  const orderId = Utilities.formatDate(now, ss.getSpreadsheetTimeZone(), 'MMdd-HHmmss');
  let total = 0;

  const rows = items.map(function (it, i) {
    const print = cfg.prints.filter(function (p) { return p.name === it.print; })[0];
    const shirt = cfg.shirts.filter(function (s) { return s.name === it.shirt; })[0];
    const n = i + 1;
    if (!print) throw new Error('בחולצה ' + n + ' הפרינט כבר לא זמין, רעננו את הדף');
    if (!shirt) throw new Error('בחולצה ' + n + ' סוג החולצה כבר לא זמין, רעננו את הדף');
    if (shirt.sizes.indexOf(it.size) < 0) throw new Error('בחולצה ' + n + ' המידה לא זמינה');
    const qty = Math.floor(Number(it.qty));
    if (!(qty >= 1 && qty <= MAX_QTY)) throw new Error('בחולצה ' + n + ' הכמות לא תקינה');
    const price = priceOf_(print, shirt);
    const line = price * qty;
    total += line;
    return [now, orderId, cellText_(name), cellText_(phone), cellText_(email), print.name, shirt.name, it.size, qty, price, line, 'כן', submitId];
  });

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = ss.getSheetByName(TABS.orders);
    const last = sh.getLastRow();

    // אותה שליחה הגיעה פעמיים (למשל ניסיון חוזר אחרי תקלת רשת): לא כותבים שוב
    if (submitId && last > 1) {
      const from = Math.max(2, last - 499);
      const recent = sh.getRange(from, 1, last - from + 1, ORDER_HEADERS.length).getValues()
        .filter(function (r) { return String(r[12]) === submitId; });
      if (recent.length) {
        return {
          orderId: String(recent[0][1]),
          total: recent.reduce(function (sum, r) { return sum + (Number(r[10]) || 0); }, 0)
        };
      }
    }

    sh.getRange(last + 1, 1, rows.length, ORDER_HEADERS.length).setValues(rows);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  // התראה בטלגרם. תקלה כאן לא מבטלת את ההזמנה, שכבר נשמרה
  try {
    notifyOrder_(orderId, name, phone, rows, total);
  } catch (err) {
    console.warn('telegram: ' + ((err && err.message) || err));
  }

  return { orderId: orderId, total: total };
}

/* ---------------- טלגרם ---------------- */
// שורות בלשונית "הגדרות": "טלגרם טוקן" (מ-@BotFather) ו"טלגרם צ׳אט" (מתמלא לבד).

const TG = { token: 'טלגרם טוקן', chat: 'טלגרם צ׳אט' };

function settingRow_(key) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TABS.settings);
  if (!sh || sh.getLastRow() < 2) return null;
  const vals = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
  for (let i = 0; i < vals.length; i++) {
    if (String(vals[i][0] || '').trim() === key) return { sh: sh, row: i + 2, value: String(vals[i][1] == null ? '' : vals[i][1]).trim() };
  }
  return null;
}

function setSetting_(key, value) {
  const found = settingRow_(key);
  const sh = found ? found.sh : SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TABS.settings);
  if (!sh) return;
  if (found) sh.getRange(found.row, 2).setValue(value);
  else sh.appendRow([key, value]);
}

function tgCall_(token, method, payload) {
  const res = UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/' + method, {
    method: 'post', contentType: 'application/json', payload: JSON.stringify(payload || {}), muteHttpExceptions: true
  });
  const body = JSON.parse(res.getContentText() || '{}');
  if (!body.ok) throw new Error('Telegram ' + method + ': ' + (body.description || res.getResponseCode()));
  return body.result;
}

/** מחזיר את מזהי הצ׳אט. אם עוד לא נשמרו, מחפש מי שלח לאחרונה הודעה לבוט ושומר אותו */
function tgChats_(token) {
  const saved = ((settingRow_(TG.chat) || {}).value || '').replace(/'/g, '');
  if (saved) return saved.split(/[,\s]+/).filter(String);
  const updates = tgCall_(token, 'getUpdates', { allowed_updates: ['message', 'my_chat_member'] });
  const ids = [];
  updates.forEach(function (u) {
    const chat = (u.message && u.message.chat) || (u.my_chat_member && u.my_chat_member.chat);
    if (chat && ids.indexOf(String(chat.id)) < 0) ids.push(String(chat.id));
  });
  if (!ids.length) return [];
  const id = ids[ids.length - 1];
  setSetting_(TG.chat, "'" + id);     // כטקסט, כדי שמזהה של קבוצה (מינוס) לא יהפוך למספר
  return [id];
}

function tgSend_(text) {
  const token = ((settingRow_(TG.token) || {}).value || '').replace(/\s/g, '');
  if (!token) return 0;
  const chats = tgChats_(token);
  chats.forEach(function (id) {
    tgCall_(token, 'sendMessage', { chat_id: id, text: text, parse_mode: 'HTML', disable_web_page_preview: true });
  });
  return chats.length;
}

function esc_(s) {
  return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

function money_(n) {
  return '₪' + Math.round(Number(n) || 0).toLocaleString('en-US');
}

/** סיכום מצטבר של כל ההזמנות בגיליון: מספר הזמנות, חולצות וסכום */
function orderTotals_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TABS.orders);
  const out = { orders: 0, shirts: 0, sum: 0 };
  if (!sh || sh.getLastRow() < 2) return out;
  const ids = {};
  sh.getRange(2, 1, sh.getLastRow() - 1, 11).getValues().forEach(function (r) {
    if (!String(r[1]).trim()) return;
    ids[String(r[1])] = true;
    out.shirts += Number(r[8]) || 0;
    out.sum += Number(r[10]) || 0;
  });
  out.orders = Object.keys(ids).length;
  return out;
}

function notifyOrder_(orderId, name, phone, rows, total) {
  if (!((settingRow_(TG.token) || {}).value)) return;
  const t = orderTotals_();
  const lines = rows.map(function (r) {
    return '• ' + esc_(r[5]) + ' · ' + esc_(r[6]) + ' · ' + esc_(r[7]) + (Number(r[8]) > 1 ? ' ×' + r[8] : '') + ' · ' + money_(r[10]);
  });
  tgSend_([
    '🛒 <b>הזמנה חדשה ' + esc_(orderId) + '</b>',
    esc_(String(name).replace(/^'/, '')) + ' · ' + esc_(String(phone).replace(/^'/, '')),
    '',
    lines.join('\n'),
    '<b>סה״כ: ' + money_(total) + '</b>',
    '',
    'עד עכשיו: ' + t.orders + ' הזמנות · ' + t.shirts + ' פריטים · ' + money_(t.sum)
  ].join('\n'));
}

/** מהתפריט: מחבר את הצ׳אט ושולח הודעת בדיקה */
function telegramTest() {
  const ui = SpreadsheetApp.getUi();
  try {
    const token = ((settingRow_(TG.token) || {}).value || '');
    if (!token) { ui.alert('קודם מדביקים את הטוקן של הבוט בלשונית "הגדרות", בשורה "' + TG.token + '".'); return; }
    const t = orderTotals_();
    const n = tgSend_('✅ החיבור לטלגרם עובד.\nעד עכשיו: ' + t.orders + ' הזמנות · ' + t.shirts + ' פריטים · ' + money_(t.sum));
    ui.alert(n ? 'נשלחה הודעת בדיקה לטלגרם.' : 'לא נמצא צ׳אט. שלחו הודעה כלשהי לבוט בטלגרם (או הוסיפו אותו לקבוצה וכתבו שם משהו), ונסו שוב.');
  } catch (err) {
    ui.alert('החיבור לטלגרם נכשל: ' + ((err && err.message) || err));
  }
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

/* ---------------- עזר ---------------- */

/** טקסט שהמזמין הקליד לא ייכתב לגיליון כנוסחה (למשל שם שמתחיל ב-=) */
function cellText_(s) {
  return /^[=+\-@\t\r]/.test(s) ? "'" + s : s;
}

/** רק קישור של פייבוקס יוצג באתר ככפתור תשלום. בלי קישור תקין החנות נשארת סגורה */
function payboxUrl_(v) {
  const s = String(v || '').trim();
  return /^https:\/\/([\w-]+\.)*payboxapp\.com\/[^\s"'<>]*$/i.test(s) ? s : '';
}

/** מחיר לצירוף של פרינט וסוג חולצה: מחיר מיוחד מלשונית "תמונות" אם הוגדר, אחרת המחיר של סוג החולצה */
function priceOf_(print, shirt) {
  const v = (print.variants || []).filter(function (x) { return x.shirt === shirt.name && x.price > 0; })[0];
  return v ? v.price : shirt.price;
}

function ensureTabs_(ss) {
  tab_(ss, TABS.orders, ORDER_HEADERS, [], function (sh) {
    sh.getRange('C:E').setNumberFormat('@');          // שם, טלפון ומייל כטקסט (שומר על 0 בתחילת הטלפון)
    sh.getRange('M:M').setNumberFormat('@');
    sh.getRange('A:A').setNumberFormat('dd/MM/yyyy HH:mm');
  });

  tab_(ss, TABS.summary, [], [], function (sh) {
    // מספרים נכפים כמספר (*1) כדי ש-QUERY לא יזהה את העמודה כטקסט כשאין עדיין הזמנות
    sh.getRange('A1').setFormula(
      `=IFERROR(QUERY({'${TABS.orders}'!F2:H, ARRAYFORMULA('${TABS.orders}'!I2:I*1)}, "select Col1, Col2, Col3, sum(Col4) where Col1 <> '' group by Col1, Col2, Col3 label Col1 'פרינט', Col2 'סוג חולצה', Col3 'מידה', sum(Col4) 'כמות'", 0), "אין הזמנות עדיין")`);
    sh.getRange('F1').setFormula(
      `=IFERROR(QUERY({'${TABS.orders}'!B2:D, ARRAYFORMULA('${TABS.orders}'!K2:K*1)}, "select Col1, Col2, Col3, sum(Col4) where Col2 <> '' group by Col1, Col2, Col3 label Col1 'מספר הזמנה', Col2 'שם מלא', Col3 'טלפון', sum(Col4) 'לתשלום'", 0), "")`);
  });

  tab_(ss, TABS.prints, ['שם הפרינט', 'קישור לתמונה', 'מטושטש', 'הערה', 'פעיל', 'תמונה ראשית'], [
    ['לוגו מסייעת', '', 'לא', '', 'כן', 'מלפנים'],
    ['שלחי ניוד', '', 'כן', IMMODEST_NOTE, 'כן', 'מאחור'],
    ['777 בום', '', 'לא', '', 'כן', 'מאחור']
  ], function (sh) {
    sh.getRange('F1').setNote('מלפנים או מאחור: איזה צד של החולצה מוצג בכרטיס ובתמונה הקטנה.');
    sh.getRange('B1').setNote('תמונה כללית לפרינט. לא חובה אם יש תמונות בלשונית "תמונות".');
    sh.getRange('C1').setNote('כן = התמונה מוצגת מטושטשת ונפתחת רק בלחיצה. הערה מומלצת: ' + IMMODEST_NOTE);
  });

  tab_(ss, TABS.images, ['פרינט', 'סוג חולצה', 'תמונה מלפנים', 'תמונה מאחור', 'מחיר מיוחד'], [
    ['לוגו מסייעת', 'אוברסייז', 'mesayaat-oversize-front', 'mesayaat-oversize-back', ''],
    ['לוגו מסייעת', 'טי רגילה', 'mesayaat-tee-front', 'mesayaat-tee-back', ''],
    ['שלחי ניוד', 'אוברסייז', 'mesayaat-oversize-front', 'shalhi-oversize-back', 100],
    ['שלחי ניוד', 'טי רגילה', 'mesayaat-tee-front', 'shalhi-tee-back', 60],
    ['777 בום', 'אוברסייז', 'mesayaat-oversize-front', 'boom-oversize-back', 100],
    ['777 בום', 'טי רגילה', 'mesayaat-tee-front', 'boom-tee-back', 60]
  ], function (sh) {
    sh.getRange('E1').setNote('מחיר לצירוף הזה של פרינט וסוג חולצה. ריק = המחיר מלשונית "חולצות".');
    sh.getRange('C1').setNote('שם של תמונה שנמצאת בתיקיית img באתר (בלי הסיומת), קישור שיתוף מגוגל דרייב עם גישה לכל מי שיש לו את הקישור, או כתובת תמונה.');
  });

  tab_(ss, TABS.shirts, ['סוג חולצה', 'מחיר', 'מידות', 'פעיל'], [
    ['אוברסייז', 70, SAMPLE_SIZES, 'כן'],
    ['טי רגילה', 50, TEE_SIZES, 'כן']
  ]);

  tab_(ss, TABS.settings, ['הגדרה', 'ערך'], [
    ['כותרת', DEFAULT_TITLE],
    ['טקסט פתיחה', DEFAULT_INTRO],
    ['קישור פייבוקס', ''],
    ['פתוח להזמנות', 'כן'],
    ['הודעת סגירה', DEFAULT_CLOSED],
    ['באנר עליון', DEFAULT_BANNER],
    ['הודעה לפני תשלום', DEFAULT_NOTICE],
    ['טלגרם טוקן', ''],
    ['טלגרם צ׳אט', '']
  ], function (sh) {
    sh.getRange('B9').setNote('הטוקן של הבוט מ-@BotFather. ריק = בלי התראות.');
    sh.getRange('B10').setNote('מתמלא לבד: שולחים הודעה כלשהי לבוט (או מוסיפים אותו לקבוצה), והמזהה נשמר בהזמנה הבאה או בתפריט חולצות ← טלגרם. אפשר כמה מזהים מופרדים בפסיק.');
    sh.getRange('B4').setNote('מדביקים כאן את קישור הפייבוקס. עד שיש קישור, החנות מציגה "ההזמנות ייפתחו בקרוב".');
    sh.getRange('B7').setNote('טקסט בראש העמוד. ריק = בלי באנר.');
    sh.getRange('B8').setNote('מוצג מעל כפתור התשלום ובחלון אישור לפני שליחת ההזמנה. ריק = בלי הודעה.');
    sh.setColumnWidth(2, 520);
  });
}

function tab_(ss, name, headers, rows, after) {
  let sh = ss.getSheetByName(name);
  if (sh) return sh;
  sh = ss.insertSheet(name);
  sh.setRightToLeft(true);
  if (headers.length) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  if (rows.length) sh.getRange(2, 1, rows.length, headers.length).setValues(rows);
  if (after) after(sh);
  return sh;
}

function rows_(ss, name) {
  const sh = ss.getSheetByName(name);
  if (!sh) return [];
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, Math.max(sh.getLastColumn(), 1)).getValues();
}

function yes_(v, dflt) {
  if (v === true || v === false) return v;
  const s = String(v == null ? '' : v).trim().toLowerCase();
  if (!s) return dflt;
  return ['כן', 'yes', 'y', 'true', '1', 'v', 'x'].indexOf(s) >= 0;
}

function clean_(v, max) {
  return String(v == null ? '' : v).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, max);
}

/** מקבל קישור שיתוף של גוגל דרייב, מזהה קובץ או כתובת תמונה רגילה, ומחזיר כתובת שאפשר להציג באתר */
function imageUrl_(v) {
  const s = String(v || '').trim();
  if (!s) return '';
  const m = s.match(/\/d\/([\w-]{20,})/) || s.match(/[?&]id=([\w-]{20,})/);
  if (m) return 'https://drive.google.com/thumbnail?id=' + m[1] + '&sz=w1200';
  if (/^[\w-]{25,}$/.test(s)) return 'https://drive.google.com/thumbnail?id=' + s + '&sz=w1200';
  if (/^https:\/\//i.test(s)) return s;
  if (/^img\/[\w.\/-]{1,80}$/.test(s) && s.indexOf('..') < 0) return s;   // קובץ בתיקיית img של האתר
  return /^[\w-]{1,24}$/.test(s) ? s : '';   // שם של תמונה שמוגדרת ב-index.html
}
