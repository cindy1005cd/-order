/**
 * 享糕點 年節訂購 後端(Google Apps Script)
 * 貼到試算表「享糕點 年節訂單」的 擴充功能 > Apps Script,部署成網頁應用程式。
 * 商品、價格、日期、名額、優惠都在試算表改,不用動這裡。
 */

var LINE_CHANNEL_ID = '2013088641'; // LIFF ID 前面那段數字
var SHEET_ID = '1Stglsvh2kEsSziOhfDIiB8DNk_js07ckaBR-pgJ0PSk'; // 試算表「享糕點 年節訂單」
function ss() { return SpreadsheetApp.openById(SHEET_ID); }
var SHEET_ORDERS = '訂單';
var SHEET_PRODUCTS = '商品';
var SHEET_SETTINGS = '設定';
var STATUS_WAIT = '待取貨', STATUS_DONE = '已取貨', STATUS_CANCEL = '已取消';
var WEEK = ['日', '一', '二', '三', '四', '五', '六'];

/* ---------- 純計算(不碰試算表,可單獨測試) ---------- */

function tpeParts(ms) { // 台灣時間的年月日時分
  var d = new Date(ms + 8 * 3600 * 1000);
  return { y: d.getUTCFullYear(), m: d.getUTCMonth() + 1, d: d.getUTCDate(), h: d.getUTCHours(), min: d.getUTCMinutes(), wd: d.getUTCDay() };
}
function pad2(n) { return (n < 10 ? '0' : '') + n; }
function tpeMs(dateStr, h, min) { // 'YYYY-MM-DD' + 台灣時間 -> 時間戳
  var p = String(dateStr).split(/[-\/]/).map(Number);
  return Date.UTC(p[0], p[1] - 1, p[2], (h || 0) - 8, min || 0);
}
function parseDateTime(s) { // 'YYYY-MM-DD HH:mm'(台灣時間)
  s = String(s || '').trim();
  if (!s) return null;
  var m = s.match(/^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})(?:\s+(\d{1,2}):(\d{2}))?/);
  if (!m) return null;
  var hasTime = m[4] !== undefined;
  return Date.UTC(+m[1], +m[2] - 1, +m[3], hasTime ? +m[4] - 8 : 23 - 8, hasTime ? +m[5] : 59);
}
function normDate(s) {
  var m = String(s || '').match(/^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})/);
  return m ? m[1] + '-' + pad2(+m[2]) + '-' + pad2(+m[3]) : '';
}
function dateLabel(dateStr) {
  var p = tpeParts(tpeMs(dateStr, 12));
  return p.m + '/' + p.d + '(' + WEEK[p.wd] + ')';
}
function slotList(cfg) {
  var out = [];
  for (var h = cfg.slotStart; h < cfg.slotEnd; h++) out.push(pad2(h) + ':00–' + pad2(h + 1) + ':00');
  return out;
}
function dateList(cfg) {
  var out = [], ms = tpeMs(cfg.startDate, 12), end = tpeMs(cfg.endDate, 12);
  while (ms <= end) { var p = tpeParts(ms); out.push(p.y + '-' + pad2(p.m) + '-' + pad2(p.d)); ms += 86400000; }
  return out;
}
function cutoffMs(cfg, dateStr) { // 取貨前一天 cutoffHour 點
  return tpeMs(dateStr, cfg.cutoffHour) - 86400000;
}

/** 每天剩幾條、每個時段剩幾位 */
function availability(cfg, orders, nowMs) {
  var used = {}, slotUsed = {};
  orders.forEach(function (o) {
    if (o.status === STATUS_CANCEL) return;
    used[o.date] = (used[o.date] || 0) + (Number(o.strips) || 0);
    var k = o.date + '|' + o.slot;
    slotUsed[k] = (slotUsed[k] || 0) + 1;
  });
  var slots = slotList(cfg);
  return dateList(cfg).map(function (date) {
    var remaining = cfg.dailyCap - (used[date] || 0);
    var reason = '';
    if (cfg.closedDates.indexOf(date) >= 0) reason = '不開放';
    else if (nowMs >= cutoffMs(cfg, date)) reason = '已截單';
    else if (remaining <= 0) reason = '額滿';
    return {
      date: date, label: dateLabel(date), remaining: Math.max(0, remaining), open: !reason, reason: reason,
      cutoff: dateLabel(normDateFromMs(cutoffMs(cfg, date))) + ' ' + pad2(cfg.cutoffHour) + ':00',
      slots: slots.map(function (s) {
        var left = cfg.slotCap - (slotUsed[date + '|' + s] || 0);
        return { slot: s, remaining: Math.max(0, left) };
      })
    };
  });
}
function normDateFromMs(ms) { var p = tpeParts(ms); return p.y + '-' + pad2(p.m) + '-' + pad2(p.d); }

/** 算錢:秤重品項不計入合計;早鳥與首購擇優 */
function quote(cfg, products, items, isFirst, nowMs) {
  var byId = {};
  products.forEach(function (p) { byId[p.id] = p; });
  var lines = [], subtotal = 0, strips = 0, weigh = [];
  (items || []).forEach(function (it) {
    var p = byId[it.id], qty = Math.floor(Number(it.qty) || 0);
    if (!p || !p.on || qty <= 0) return;
    if (qty > 99) qty = 99;
    var name = p.name + (p.spec ? ' ' + p.spec : '');
    strips += p.strips * qty;
    if (p.weigh) { weigh.push(name + ' ×' + qty); lines.push({ id: p.id, name: name, qty: qty, amount: null }); return; }
    subtotal += p.price * qty;
    lines.push({ id: p.id, name: name, qty: qty, amount: p.price * qty });
  });
  var early = 0, first = 0;
  if (cfg.earlyEnd && nowMs <= cfg.earlyEnd) early = Math.round(subtotal * (1 - cfg.earlyRate));
  var firstValid = !cfg.firstEnd || nowMs <= cfg.firstEnd;
  if (isFirst && firstValid && subtotal >= cfg.firstMin) first = Math.min(cfg.firstOff, subtotal);
  var discount = 0, discountType = '';
  if (first > 0 && first >= early) { discount = first; discountType = '首購券'; }
  else if (early > 0) { discount = early; discountType = '早鳥 ' + Math.round(cfg.earlyRate * 100) / 10 + ' 折'; }
  return {
    lines: lines, subtotal: subtotal, strips: strips, weigh: weigh,
    discount: discount, discountType: discountType, total: subtotal - discount,
    firstGap: (isFirst && firstValid && subtotal < cfg.firstMin) ? cfg.firstMin - subtotal : 0
  };
}

function sortMyOrders(list) {
  return list.filter(function (o) { return o.status !== STATUS_CANCEL; }).sort(function (a, b) {
    var da = a.status === STATUS_DONE ? 1 : 0, db = b.status === STATUS_DONE ? 1 : 0;
    if (da !== db) return da - db;
    if (da === 1) return (b.date + b.slot) < (a.date + a.slot) ? -1 : 1; // 已取貨:新的在上
    return (a.date + a.slot) < (b.date + b.slot) ? -1 : 1;
  });
}

/* ---------- 試算表讀寫 ---------- */

function readConfig() {
  var rows = ss().getSheetByName(SHEET_SETTINGS).getDataRange().getDisplayValues();
  var s = {};
  rows.slice(1).forEach(function (r) { if (r[0]) s[String(r[0]).trim()] = String(r[1]).trim(); });
  return {
    startDate: normDate(s['取貨開始日']), endDate: normDate(s['取貨結束日']),
    closedDates: String(s['不開放日期'] || '').split(/[,,、\s]+/).map(normDate).filter(String),
    slotStart: Number(s['時段開始(點)'] || 7), slotEnd: Number(s['時段結束(點)'] || 20),
    dailyCap: Number(s['每日蘿蔔糕上限(條)'] || 100), slotCap: Number(s['每時段人數上限'] || 40),
    cutoffHour: Number(s['截單時間'] || 20),
    firstMin: Number(s['首購門檻'] || 300), firstOff: Number(s['首購折抵'] || 50), firstEnd: parseDateTime(s['首購截止日']),
    earlyEnd: parseDateTime(s['早鳥截止']), earlyRate: Number(s['早鳥折數'] || 0.95),
    place: s['取貨地點'] || '', payment: s['付款方式'] || '取貨時付款',
    paused: s['暫停接單'] === '是'
  };
}

function readProducts() {
  var rows = ss().getSheetByName(SHEET_PRODUCTS).getDataRange().getDisplayValues().slice(1);
  return rows.filter(function (r) { return r[0] && r[2]; }).map(function (r) {
    return {
      id: r[0], cat: r[1], name: r[2], spec: r[3], desc: r[4],
      price: Number(String(r[5]).replace(/[^\d.]/g, '')) || 0, orig: Number(String(r[6]).replace(/[^\d.]/g, '')) || 0,
      strips: Number(r[7]) || 0, weigh: r[8] === '是', on: r[9] === '是', sort: Number(r[10]) || 999, img: r[11]
    };
  }).sort(function (a, b) { return a.sort - b.sort; });
}

// 訂單欄位(A~T)
var COL = { id: 0, time: 1, date: 2, slot: 3, name: 4, phone: 5, items: 6, strips: 7, subtotal: 8, dtype: 9, discount: 10, total: 11, weigh: 12, note: 13, status: 14, paid: 15, pickedAt: 16, lineName: 17, userId: 18, codes: 19 };

function readOrders() {
  var sh = ss().getSheetByName(SHEET_ORDERS);
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 20).getDisplayValues().filter(function (r) { return r[0]; }).map(function (r) {
    return {
      id: r[COL.id], time: r[COL.time], date: normDate(r[COL.date]), slot: r[COL.slot], name: r[COL.name], phone: r[COL.phone],
      items: r[COL.items], strips: Number(r[COL.strips]) || 0, subtotal: Number(r[COL.subtotal]) || 0, discountType: r[COL.dtype],
      discount: Number(r[COL.discount]) || 0, total: Number(r[COL.total]) || 0, weigh: r[COL.weigh], note: r[COL.note],
      status: r[COL.status] || STATUS_WAIT, pickedAt: r[COL.pickedAt], userId: r[COL.userId]
    };
  });
}

function verifyUser(idToken) {
  if (!idToken) throw new Error('請從 LINE 打開訂購頁');
  var key = 'tok_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, idToken));
  var cache = CacheService.getScriptCache(), hit = cache.get(key);
  if (hit) return JSON.parse(hit);
  var res = UrlFetchApp.fetch('https://api.line.me/oauth2/v2.1/verify', {
    method: 'post', payload: { id_token: idToken, client_id: LINE_CHANNEL_ID }, muteHttpExceptions: true
  });
  var j = JSON.parse(res.getContentText());
  if (res.getResponseCode() !== 200 || !j.sub) throw new Error('LINE 登入已過期,請關掉頁面重新打開');
  var user = { userId: j.sub, lineName: j.name || '' };
  cache.put(key, JSON.stringify(user), 600);
  return user;
}

function userSummary(orders, userId) {
  var mine = orders.filter(function (o) { return o.userId === userId; });
  var active = mine.filter(function (o) { return o.status !== STATUS_CANCEL; });
  var last = mine[mine.length - 1];
  return { isFirst: active.length === 0, name: last ? last.name : '', phone: last ? last.phone : '' };
}

function publicOrder(o, cfg) {
  return {
    id: o.id, date: o.date, dateLabel: dateLabel(o.date), slot: o.slot, name: o.name, items: o.items,
    subtotal: o.subtotal, discountType: o.discountType, discount: o.discount, total: o.total, weigh: o.weigh,
    status: o.status, pickedAt: o.pickedAt, place: cfg.place
  };
}

/* ---------- 網頁 API ---------- */

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    var p = (e && e.parameter) || {};
    var cfg = readConfig(), orders = readOrders(), now = Date.now();
    if (p.action === 'myorders') {
      var u = verifyUser(p.idToken);
      var list = sortMyOrders(orders.filter(function (o) { return o.userId === u.userId; }));
      return json({ ok: true, orders: list.map(function (o) { return publicOrder(o, cfg); }) });
    }
    // 預設:訂購頁需要的所有資料
    var user = null;
    if (p.idToken) { var v = verifyUser(p.idToken); user = userSummary(orders, v.userId); }
    return json({
      ok: true, paused: cfg.paused,
      settings: { firstMin: cfg.firstMin, firstOff: cfg.firstOff, earlyEnd: cfg.earlyEnd, earlyRate: cfg.earlyRate,
        firstEnd: cfg.firstEnd, place: cfg.place, payment: cfg.payment, cutoffHour: cfg.cutoffHour,
        startLabel: dateLabel(cfg.startDate), endLabel: dateLabel(cfg.endDate) },
      products: readProducts().filter(function (x) { return x.on; }),
      dates: availability(cfg, orders, now), user: user, now: now
    });
  } catch (err) {
    return json({ ok: false, error: String(err.message || err) });
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    var body = JSON.parse(e.postData.contents || '{}');
    if (body.action !== 'order') throw new Error('未知的操作');
    var u = verifyUser(body.idToken);
    var name = String(body.name || '').trim().slice(0, 30), phone = String(body.phone || '').replace(/[^\d+\-]/g, '').slice(0, 20);
    if (!name) throw new Error('請填寫姓名');
    if (phone.replace(/\D/g, '').length < 8) throw new Error('請填寫正確的手機號碼');
    lock.waitLock(20000);
    var cfg = readConfig(), orders = readOrders(), now = Date.now(), products = readProducts();
    if (cfg.paused) throw new Error('目前暫停接單');
    var day = availability(cfg, orders, now).filter(function (d) { return d.date === body.date; })[0];
    if (!day) throw new Error('取貨日期不正確');
    if (!day.open) throw new Error(day.label + ' ' + day.reason + ',請改選其他日期');
    var slot = day.slots.filter(function (s) { return s.slot === body.slot; })[0];
    if (!slot) throw new Error('請選擇取貨時段');
    if (slot.remaining <= 0) throw new Error(body.slot + ' 已額滿,請改選其他時段');
    var q = quote(cfg, products, body.items, userSummary(orders, u.userId).isFirst, now);
    if (!q.lines.length) throw new Error('請至少選一樣商品');
    if (q.strips > day.remaining) throw new Error(day.label + ' 只剩 ' + day.remaining + ' 條蘿蔔糕,請減少數量或改日期');

    var p = tpeParts(tpeMs(body.date, 12));
    var seq = orders.filter(function (o) { return o.date === body.date; }).length + 1;
    var id = 'XG' + pad2(p.m) + pad2(p.d) + '-' + ('00' + seq).slice(-3);
    var itemsText = q.lines.map(function (l) { return l.name + ' ×' + l.qty; }).join('、');
    var codes = q.lines.map(function (l) { return l.id + 'x' + l.qty; }).join(',');
    var t = tpeParts(now);
    var row = [id, t.y + '-' + pad2(t.m) + '-' + pad2(t.d) + ' ' + pad2(t.h) + ':' + pad2(t.min), body.date, body.slot, name, phone,
      itemsText, q.strips, q.subtotal, q.discountType, q.discount, q.total, q.weigh.join('、'), String(body.note || '').slice(0, 200),
      STATUS_WAIT, '否', '', u.lineName, u.userId, codes];
    var sh = ss().getSheetByName(SHEET_ORDERS);
    sh.getRange(sh.getLastRow() + 1, 1, 1, row.length).setValues([row]);
    SpreadsheetApp.flush();
    var saved = { id: id, date: body.date, slot: body.slot, name: name, items: itemsText, subtotal: q.subtotal,
      discountType: q.discountType, discount: q.discount, total: q.total, weigh: q.weigh.join('、'), status: STATUS_WAIT };
    return json({ ok: true, order: publicOrder(saved, cfg), lines: q.lines });
  } catch (err) {
    return json({ ok: false, error: String(err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

/** 第一次部署後,在編輯器選「setupTrigger」按一次執行:之後把狀態改成「已取貨」會自動填取貨時間、已付款 */
function setupTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'onStatusEdit') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('onStatusEdit').forSpreadsheet(SHEET_ID).onEdit().create();
}
function onStatusEdit(e) {
  var sh = e.range.getSheet();
  if (sh.getName() !== SHEET_ORDERS || e.range.getColumn() !== COL.status + 1 || e.range.getRow() < 2) return;
  var cell = sh.getRange(e.range.getRow(), COL.pickedAt + 1);
  if (e.value === STATUS_DONE && !cell.getValue()) {
    var t = tpeParts(Date.now());
    cell.setValue(t.m + '/' + t.d + ' ' + pad2(t.h) + ':' + pad2(t.min));
    sh.getRange(e.range.getRow(), COL.paid + 1).setValue('是');
  }
}
