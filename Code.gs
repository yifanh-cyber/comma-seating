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

function doPost(e) {
  var room = (e && e.parameter && e.parameter.room) || 'default';
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var incoming = JSON.parse(e.postData.contents);
    var cur = readState_(room);
    // 後到者若版本較舊就不覆蓋，避免同步打架
    if (cur && (cur.rev || 0) > (incoming.rev || 0)) {
      return json_({ ok: true, skipped: true, data: cur });
    }
    writeState_(room, incoming);
    return json_({ ok: true, rev: incoming.rev || 0 });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}
