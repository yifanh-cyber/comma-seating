/**
 * 場地座位表 — 共用同步後端（Google Apps Script）
 *
 * 部署步驟：
 * 1. 開一個新的 Google 試算表 → 擴充功能 → Apps Script
 * 2. 把這個檔案的內容整個貼進 Code.gs，儲存
 * 3. 右上角「部署」→「新增部署作業」→ 類型選「網頁應用程式」
 *    - 執行身分：我
 *    - 具有存取權的使用者：知道連結的任何人
 * 4. 複製 /exec 結尾的網址，貼到座位表右上角「單機」按鈕裡的「同步網址」
 *
 * 之後所有人（手機、電腦）填同一組網址＋場次代號，就會看到同一份即時資料。
 */

var SHEET = 'state';
var CHUNK = 45000;   // 單一儲存格字數上限保守值

function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.getRange(1, 1).setValue('room');
    sh.getRange(1, 2).setValue('data');
  }
  return sh;
}

function findRow_(sh, room) {
  var n = sh.getLastRow();
  if (n < 2) return 0;
  var col = sh.getRange(2, 1, n - 1, 1).getValues();
  for (var i = 0; i < col.length; i++) if (String(col[i][0]) === room) return i + 2;
  return 0;
}

function readState_(room) {
  var sh = sheet_();
  var r = findRow_(sh, room);
  if (!r) return null;
  var last = sh.getLastColumn();
  var cells = sh.getRange(r, 2, 1, Math.max(1, last - 1)).getValues()[0];
  var txt = cells.join('');
  if (!txt) return null;
  try { return JSON.parse(txt); } catch (e) { return null; }
}

function writeState_(room, obj) {
  var sh = sheet_();
  var r = findRow_(sh, room);
  if (!r) { r = sh.getLastRow() + 1; sh.getRange(r, 1).setValue(room); }

  var txt = JSON.stringify(obj);
  var parts = [];
  for (var i = 0; i < txt.length; i += CHUNK) parts.push(txt.substr(i, CHUNK));
  if (!parts.length) parts = [''];

  // 清掉舊資料再寫入
  var last = sh.getLastColumn();
  if (last > 1) sh.getRange(r, 2, 1, last - 1).clearContent();
  sh.getRange(r, 2, 1, parts.length).setValues([parts]);
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  var room = (e && e.parameter && e.parameter.room) || 'default';
  try {
    return json_({ ok: true, room: room, data: readState_(room) });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

/**
 * 逐筆合併（和 index.html 裡的 mergeState 必須一模一樣）
 *
 * 以前是「版本比較新的整包蓋掉舊的」，兩台同時報到時後寫的那台會把前一台的
 * 資料整個洗掉。現在每筆家長／老師／座位都帶一個 u（最後更新時間），
 * 刪除寫成 tomb 墓碑，合併時逐筆取比較新的那筆。
 */
function mergeState_(a, b) {
  a = a || {}; b = b || {};
  var out = { rev: Math.max(a.rev || 0, b.rev || 0) + 1, tomb: {}, parents: [], teachers: [], assign: {}, startAt: '', startAtU: 0 };
  [a.tomb || {}, b.tomb || {}].forEach(function (t) {
    Object.keys(t).forEach(function (k) { if ((t[k] || 0) > (out.tomb[k] || 0)) out.tomb[k] = t[k]; });
  });
  out.layoutU = Math.max(a.layoutU || 0, b.layoutU || 0);
  out.layout = ((b.layoutU || 0) >= (a.layoutU || 0) ? b.layout : a.layout) || a.layout || b.layout;
  // 活動開始時間（遲到統計用）。'' 是合法值＝沒設定，所以不能像 layout 那樣往下 fallback
  out.startAtU = Math.max(a.startAtU || 0, b.startAtU || 0);
  out.startAt = ((b.startAtU || 0) >= (a.startAtU || 0) ? b.startAt : a.startAt) || '';
  // 墓碑只有「比那筆資料更新」才算數：刪掉後重新加會活回來，別台在刪除後才改的也留著
  var alive = function (o, pre) { return !((out.tomb[pre + o.id] || 0) > (o.u || 0)); };
  ['parents', 'teachers'].forEach(function (kind, i) {
    var pre = i ? 't:' : 'p:', m = {};
    (a[kind] || []).concat(b[kind] || []).forEach(function (o) {
      if (!o || !o.id) return;
      var cur = m[o.id];
      if (!cur || (o.u || 0) >= (cur.u || 0)) m[o.id] = o;
    });
    out[kind] = Object.keys(m).map(function (id) { return m[id]; }).filter(function (o) { return alive(o, pre); });
  });
  var am = {};
  [a.assign || {}, b.assign || {}].forEach(function (src) {
    Object.keys(src).forEach(function (k) {
      var o = src[k]; if (!o) return;
      var cur = am[k];
      if (!cur || (o.u || 0) >= (cur.u || 0)) am[k] = o;
    });
  });
  Object.keys(am).forEach(function (k) {
    if (!((out.tomb['s:' + k] || 0) > (am[k].u || 0))) out.assign[k] = am[k];
  });
  return out;
}

function doPost(e) {
  var room = (e && e.parameter && e.parameter.room) || 'default';
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var incoming = JSON.parse(e.postData.contents);
    var cur = readState_(room);
    var merged = cur ? mergeState_(cur, incoming) : incoming;
    writeState_(room, merged);
    // 回傳合併結果，推送端吃回來就會看到別台剛做的事
    return json_({ ok: true, rev: merged.rev || 0, data: merged });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}
