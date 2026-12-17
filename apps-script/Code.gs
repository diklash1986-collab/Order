// פעמיים כי טוב – שרת דף ההזמנה (order.twicecuzgood.co.il)
// התפריט נקרא ישירות מהלשונית "תפריט השבוע", וההזמנות נשמרות בלשונית "הזמנות" בגיליון הסיכום.

var MENU_SHEET_ID = '1Xr_hReZ41SWa8vLK_fd3FxRu_HEHdjS1lB9C7HfQk-M';
var MENU_TAB = 'תפריט השבוע';
var ORDERS_SHEET_ID = '1IkZFpzZ-whjQgUh_5Wnqsm6BZxbOruxajH09JmPpvkE';
var ORDERS_TAB = 'הזמנות';
var SHEET_URL = 'https://docs.google.com/spreadsheets/d/' + ORDERS_SHEET_ID + '/edit';
var FOLDER_ID = '1WOZpyjNwkKTTpncPYTXFMoIUVZPswOAp';
var PAYS = ['ביט', 'פייבוקס', 'מזומן'];
var BROWN = '#4a3424', GOLD = '#b0803f';

// ================= הפעלה חד-פעמית =================
function setup() {
  ordersSheet();
  ScriptApp.getProjectTriggers().forEach(function (t) { ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('weeklySummary').timeBased().onWeekDay(ScriptApp.WeekDay.WEDNESDAY)
    .atHour(10).nearMinute(5).inTimezone('Asia/Jerusalem').create();
  Logger.log(JSON.stringify(getMenu()).slice(0, 500));
}

// להריץ פעם אחת מהעורך: מאשר את הרשאת שליחת המיילים ושולח מייל בדיקה
function testEmail() {
  MailApp.sendEmail(Session.getEffectiveUser().getEmail(), 'בדיקה: מיילים מדף ההזמנה עובדים', 'אם המייל הזה הגיע, ההרשאה לשליחת מיילים פעילה.');
}

// מייל הזמנה לדוגמה, בלי לשמור שורה בגיליון
function testOrderEmail() {
  sendOrderEmails({ name: 'בדיקה – הזמנה לדוגמה', phone: '050-0000000', email: '', pay: 'מזומן', notes: 'זו בדיקה בלבד',
    lines: [{ dish: 'קציצות חריימה טופו ברוטב פיקנטי אדום', qty: 1, unit: 'ליטר', price: 115, sum: 115 },
            { dish: 'פירה', qty: 1, unit: 'ליטר', price: 65, sum: 65 }], total: 180, liters: 2 });
}

// ================= API לדף ההזמנה =================
function doGet(e) {
  return json({ menu: getMenu() });
}

function doPost(e) {
  try {
    var o = JSON.parse(e.postData.contents);
    submitOrder(o);
    return json({ ok: true });
  } catch (err) {
    return json({ ok: false, error: String(err) });
  }
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function getMenu() {
  var sh = SpreadsheetApp.openById(MENU_SHEET_ID).getSheetByName(MENU_TAB);
  var last = sh.getLastRow(), dishes = [];
  if (last >= 5) {
    var rows = sh.getRange(5, 1, last - 4, 5).getValues();
    for (var i = 0; i < rows.length; i++) {
      var r = rows[i], name = String(r[0]).trim();
      if (!name) break;
      var box = /250/.test(String(r[2]));
      var vegan = r[4] === true || String(r[4]).toUpperCase() == 'TRUE';
      dishes.push({
        id: String(i + 5),
        name: box ? name + ' (250 גרם)' : name,
        price: Number(r[1]) || 0,
        help: (String(r[3] || '').trim() + (vegan ? ' #vegan' : '')).trim()
      });
    }
  }
  return { dishes: dishes, pays: PAYS };
}

// ================= קבלת הזמנה =================
function submitOrder(o) {
  if (!o.name || !o.phone || !o.pay || !o.items || !o.items.length) throw new Error('חסרים פרטים');
  var menu = getMenu().dishes, byId = {};
  menu.forEach(function (d) { byId[d.id] = d; });
  var s = { name: o.name, phone: o.phone, email: o.email || '', pay: o.pay, notes: o.notes || '', lines: [], total: 0, liters: 0 };
  o.items.forEach(function (it) {
    var d = byId[String(it.id)], q = Number(it.qty) || 0;
    if (!d || q <= 0) return;
    var box = isBox(d.name);
    s.lines.push({ dish: d.name, qty: q, unit: box ? 'קופסה' : 'ליטר', price: d.price, sum: q * d.price });
    s.total += q * d.price;
    if (!box) s.liters += q;
  });
  if (!s.lines.length) throw new Error('אין מנות');
  var text = s.lines.map(function (l) { return l.dish + ': ' + qtyText(l); }).join('\n');
  ordersSheet().appendRow([new Date(), s.name, "'" + s.phone, s.email, s.pay, s.notes, text, s.liters, s.total, JSON.stringify(s.lines)]);
  try { sendOrderEmails(s); } catch (err) { console.error('שליחת מייל נכשלה: ' + err); }
}

function ordersSheet() {
  var ss = SpreadsheetApp.openById(ORDERS_SHEET_ID), sh = ss.getSheetByName(ORDERS_TAB);
  if (!sh) {
    sh = ss.insertSheet(ORDERS_TAB, 0);
    sh.setRightToLeft(true);
    sh.appendRow(['חותמת זמן', 'שם', 'טלפון', 'מייל', 'אמצעי תשלום', 'הערות', 'מה הוזמן', 'ליטרים', 'סה"כ (₪)', 'נתונים']);
    sh.getRange(1, 1, 1, 10).setFontWeight('bold').setBackground('#e8c99a').setHorizontalAlignment('center');
    sh.setFrozenRows(1);
    sh.setColumnWidth(7, 320);
    sh.hideColumns(10);
  }
  return sh;
}

// ================= עזרים =================
function isBox(n) { return /250\s*גרם/.test(n); }
function fmt(n) { return (Math.round(n * 100) / 100).toString(); }
function esc(s) { return String(s || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }
function qtyText(l) {
  if (l.unit == 'קופסה') return fmt(l.qty) + (l.qty == 1 ? ' קופסה' : ' קופסאות');
  return fmt(l.qty) + ' ליטר';
}

function linesHtml(s) {
  return s.lines.map(function (l) {
    return '<div style="margin:6px 0">• ' + esc(l.dish) + ': ' + qtyText(l) + ' × ' + l.price + ' ₪ = <b>' + fmt(l.sum) + ' ₪</b></div>';
  }).join('');
}

function wrap(inner) {
  return '<div dir="rtl" style="font-family:Arial,sans-serif;color:' + BROWN + ';font-size:15px;line-height:1.6;max-width:560px">' +
    inner + '<div style="margin-top:18px;color:' + GOLD + '">פעמיים כי טוב · דקלה · 058-6370216</div></div>';
}

// ================= מיילים =================
function sendOrderEmails(s) {
  var owner = Session.getEffectiveUser().getEmail();
  MailApp.sendEmail({ to: owner, subject: 'הזמנה חדשה: ' + s.name + ' · ' + fmt(s.total) + ' ₪', name: 'טופס הזמנות – פעמיים כי טוב', htmlBody: wrap(
    '<h2 style="margin:0 0 8px">הזמנה חדשה נכנסה</h2>' +
    '<div><b>' + esc(s.name) + '</b> · ' + esc(s.phone) + (s.email ? ' · ' + esc(s.email) : '') + '</div>' +
    '<div style="margin:12px 0 4px"><b>מה הוזמן:</b></div>' + linesHtml(s) +
    '<div style="margin-top:10px">סה״כ ליטרים: <b>' + fmt(s.liters) + '</b></div>' +
    '<div>סה״כ לתשלום: <b>' + fmt(s.total) + ' ₪</b> · ' + esc(s.pay) + '</div>' +
    (s.notes ? '<div style="margin-top:10px">דברים שחשוב לדעת: ' + esc(s.notes) + '</div>' : '') +
    '<div style="margin-top:14px"><a href="' + SHEET_URL + '">לגיליון ההזמנות</a></div>') });
  if (s.email) {
    MailApp.sendEmail({ to: s.email, subject: 'סיכום ההזמנה שלך – פעמיים כי טוב', name: 'דקלה – פעמיים כי טוב', htmlBody: wrap(
      '<h2 style="margin:0 0 8px">תודה ' + esc(s.name) + ', ההזמנה התקבלה</h2>' +
      '<div style="margin:12px 0 4px"><b>פירוט ההזמנה:</b></div>' + linesHtml(s) +
      '<div style="margin-top:10px;font-size:17px">סה״כ לתשלום: <b>' + fmt(s.total) + ' ₪</b></div>' +
      '<div>אמצעי תשלום: ' + esc(s.pay) + '</div>' +
      '<div style="margin-top:12px">איסוף מקריית שמונה בתיאום מראש.</div>' +
      '<div style="margin-top:8px">מחכה לבשל לכם ולהכיר</div>') });
  }
}

// ================= סיכום שבועי (רביעי 10:05) =================
function weekOrders() {
  var sh = ordersSheet(), last = sh.getLastRow();
  if (last < 2) return [];
  var since = Date.now() - 7 * 24 * 3600 * 1000;
  return sh.getRange(2, 1, last - 1, 10).getValues().filter(function (r) {
    return r[0] instanceof Date && r[0].getTime() >= since;
  }).map(function (r) {
    var lines = []; try { lines = JSON.parse(r[9]); } catch (e) {}
    return { name: r[1], phone: String(r[2]), email: r[3], pay: r[4], notes: r[5], lines: lines, liters: Number(r[7]) || 0, total: Number(r[8]) || 0 };
  });
}

function weeklySummary() {
  var orders = weekOrders(), owner = Session.getEffectiveUser().getEmail();
  archiveWeek(orders);
  if (!orders.length) {
    MailApp.sendEmail({ to: owner, subject: 'סיכום שבועי: לא התקבלו הזמנות השבוע', htmlBody: wrap('<h2>לא התקבלו הזמנות השבוע</h2>'), name: 'טופס הזמנות – פעמיים כי טוב' });
    return;
  }
  var agg = aggregate(orders);
  var cook = agg.order.map(function (d) { var x = agg.dishes[d]; return '<div style="margin:6px 0">• <b>' + esc(d) + '</b>: ' + qtyText({ qty: x.qty, unit: x.unit }) + ' (' + x.count + ' הזמנות)</div>'; }).join('');
  var pack = orders.map(function (o) {
    return '<div style="margin:10px 0;padding:8px 10px;background:#fbf6f2;border-radius:8px"><b>' + esc(o.name) + '</b> · ' + esc(o.phone) + '<br>' +
      o.lines.map(function (l) { return esc(l.dish) + ': ' + qtyText(l); }).join('<br>') +
      '<br>לתשלום: <b>' + fmt(o.total) + ' ₪</b> · ' + esc(o.pay) + (o.notes ? '<br>הערות: ' + esc(o.notes) : '') + '</div>';
  }).join('');
  MailApp.sendEmail({ to: owner, subject: 'סיכום שבועי: ' + fmt(agg.liters) + ' ליטר לבשל · ' + orders.length + ' הזמנות', name: 'טופס הזמנות – פעמיים כי טוב', htmlBody: wrap(
    '<h2 style="margin:0 0 6px">סיכום ההזמנות של השבוע</h2>' +
    '<div>' + orders.length + ' הזמנות · ' + fmt(agg.liters) + ' ליטר · ' + fmt(agg.money) + ' ₪ הזמנות (לפני עלויות)</div>' +
    '<h3 style="margin:16px 0 4px;color:' + GOLD + '">מה מבשלים</h3>' + cook +
    '<h3 style="margin:16px 0 4px;color:' + GOLD + '">אריזה לפי לקוח</h3>' + pack +
    '<div style="margin-top:14px"><a href="' + SHEET_URL + '">לגיליון ההזמנות</a> · <a href="' + archiveSpreadsheet().getUrl() + '">לארכיון השבועות</a></div>') });
}

function aggregate(orders) {
  var a = { dishes: {}, order: [], liters: 0, money: 0 };
  orders.forEach(function (o) {
    o.lines.forEach(function (l) {
      if (!a.dishes[l.dish]) { a.dishes[l.dish] = { qty: 0, unit: l.unit, count: 0, sum: 0, price: l.price }; a.order.push(l.dish); }
      a.dishes[l.dish].qty += l.qty; a.dishes[l.dish].count += 1; a.dishes[l.dish].sum += l.sum;
    });
    a.liters += o.liters; a.money += o.total;
  });
  return a;
}

function archiveSpreadsheet() {
  var p = PropertiesService.getScriptProperties(), id = p.getProperty('ARCHIVE_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  var found = DriveApp.getFilesByName('ארכיון שבועות – תפריטים והזמנות');
  var ss = found.hasNext() ? SpreadsheetApp.open(found.next()) : null;
  if (!ss) {
    ss = SpreadsheetApp.create('ארכיון שבועות – תפריטים והזמנות');
    DriveApp.getFileById(ss.getId()).moveTo(DriveApp.getFolderById(FOLDER_ID));
    ss.getSheets()[0].setName('איך זה עובד').setRightToLeft(true)
      .getRange('A1').setValue('בכל רביעי ב-10:05 נוסף כאן גיליון חדש עם התפריט, הכמויות וההזמנות של אותו שבוע.');
  }
  p.setProperty('ARCHIVE_ID', ss.getId());
  return ss;
}

function archiveWeek(orders) {
  var ss = archiveSpreadsheet();
  var name = 'שבוע ' + Utilities.formatDate(new Date(), 'Asia/Jerusalem', 'dd.MM.yy');
  if (ss.getSheetByName(name)) ss.deleteSheet(ss.getSheetByName(name));
  var sh = ss.insertSheet(name, 0); sh.setRightToLeft(true);
  var menu = getMenu().dishes, agg = aggregate(orders), rows = [];
  rows.push(['תפריט ' + name, '', '', '', '']);
  rows.push(['מנה', 'מחיר (₪)', 'כמות שהוזמנה', 'מספר הזמנות', 'סכום הזמנות (₪)']);
  menu.forEach(function (m) { var d = agg.dishes[m.name] || { qty: 0, count: 0, sum: 0 }; rows.push([m.name, m.price, d.qty, d.count, d.sum]); });
  rows.push(['סך הכול', '', agg.liters + ' ליטר', orders.length, agg.money]);
  rows.push(['', '', '', '', '']);
  rows.push(['שם', 'טלפון', 'מה הוזמן', 'לתשלום (₪)', 'אמצעי תשלום']);
  orders.forEach(function (o) { rows.push([o.name, o.phone, o.lines.map(function (l) { return l.dish + ': ' + qtyText(l); }).join('\n'), o.total, o.pay]); });
  sh.getRange(1, 1, rows.length, 5).setValues(rows).setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
  sh.getRange(1, 1, 1, 5).merge().setFontSize(16).setFontWeight('bold').setBackground('#f3dfc1');
  sh.getRange(2, 1, 1, 5).setFontWeight('bold').setBackground('#e8c99a');
  sh.getRange(menu.length + 3, 1, 1, 5).setFontWeight('bold').setBackground('#dde9f8');
  sh.getRange(menu.length + 5, 1, 1, 5).setFontWeight('bold').setBackground('#e8c99a');
  sh.setColumnWidth(1, 260); sh.setColumnWidths(2, 4, 140); sh.setColumnWidth(3, 280);
}
