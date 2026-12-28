/**
 * 西寶號修復任務：接收學生總進度，寫進這份試算表的「進度」分頁。
 * 每位學生（例如「五年3號」）只會有一列，之後只會更新那一列。
 * 只保留「最高」進度：同一位學生在別台電腦從頭玩，不會把較高的紀錄蓋掉。
 */
// ★ 老師看板密碼：把引號裡的字改成你自己的密碼（至少 6 個字，不要和遊戲裡的清除密碼相同）。
//   沒改掉這行，看板就讀不到資料。
var TEACHER_KEY = '請改成你自己的密碼';

var SHEET_NAME = '進度';
var HEADERS = ['更新時間', '學生', '已修復關數', '總星數', '下一關', '稱號'];

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var d = JSON.parse(e.postData.contents);
    var who = String(d.who || '');
    if (!/^[三四五六]年\d{1,2}號$/.test(who)) return reply_('bad who');

    var done = clamp_(d.done, 0, 22);
    var stars = clamp_(d.stars, 0, 66);
    var next = clamp_(d.next, 1, 22);
    var rank = String(d.rank || '').slice(0, 12);

    var sh = sheet_();
    var values = sh.getDataRange().getValues();
    var row = -1;
    for (var i = 1; i < values.length; i++) {
      if (values[i][1] === who) { row = i + 1; break; }
    }
    var now = new Date();
    if (row < 0) {
      sh.appendRow([now, who, done, stars, next, rank]);
    } else {
      var oldDone = Number(values[row - 1][2]) || 0;
      var oldStars = Number(values[row - 1][3]) || 0;
      if (done > oldDone || (done === oldDone && stars >= oldStars)) {
        sh.getRange(row, 1, 1, 6).setValues([[now, who, done, stars, next, rank]]);
      } else {
        sh.getRange(row, 1).setValue(now); // 只更新「最後上線」時間
      }
    }
    return reply_('ok');
  } catch (err) {
    return reply_('error');
  } finally {
    lock.release();
  }
}

// 沒帶密碼：只顯示 ok（用來確認部署成功）。帶了正確密碼：回傳全部學生進度給老師看板。
function doGet(e) {
  var p = (e && e.parameter) || {};
  if (!p.key) return reply_('ok');
  var cb = /^[A-Za-z_][A-Za-z0-9_]*$/.test(p.callback || '') ? p.callback : '';
  var out;
  if (TEACHER_KEY === '請改成你自己的密碼' || p.key !== TEACHER_KEY) {
    out = { error: 'denied' };
  } else {
    var values = sheet_().getDataRange().getValues();
    var rows = [];
    for (var i = 1; i < values.length && rows.length < 500; i++) {
      var v = values[i];
      rows.push({
        t: (v[0] instanceof Date) ? v[0].getTime() : 0,
        who: String(v[1]),
        done: Number(v[2]) || 0,
        stars: Number(v[3]) || 0,
        next: Number(v[4]) || 1,
        rank: String(v[5] || '')
      });
    }
    out = { rows: rows, now: new Date().getTime() };
  }
  var text = cb ? cb + '(' + JSON.stringify(out) + ')' : JSON.stringify(out);
  return ContentService.createTextOutput(text)
    .setMimeType(cb ? ContentService.MimeType.JAVASCRIPT : ContentService.MimeType.JSON);
}

function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange('A:A').setNumberFormat('MM/dd HH:mm:ss');
  }
  return sh;
}
function clamp_(v, lo, hi) {
  v = Math.round(Number(v));
  if (isNaN(v)) v = lo;
  return Math.max(lo, Math.min(hi, v));
}
function reply_(t) { return ContentService.createTextOutput(t); }
