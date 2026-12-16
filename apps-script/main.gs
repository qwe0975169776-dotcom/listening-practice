// 課後練習與音檔庫：Apps Script 主程式（由「載入器」自動從 GitHub 讀取，不需要手動貼）
var PW_SHA256 = 'ef797c8118f02dfb649607dd5d3f8c7623048c9c063d532cc95c5ed7a898a64f'; // 老師密碼 12345678 的雜湊
var RESULT_HEAD = ['時間', '姓名', '週次', '題組', '模式', '答對', '題數', '正確率', '用時（秒）', '答錯的題號', '作答編號'];
var DETAIL_HEAD = ['時間', '姓名', '週次', '題組', '模式', '題號', '學生的答案', '對錯', '正確答案（隨機題）', '作答編號', '題目序號', '題目內容（隨機題）', '這題用時（秒）', '這題播放次數'];
var EVENT_HEAD = ['時間', '姓名', '週次', '題組', '動作', '做到第幾題', '已答對', '共幾題', '用了幾秒', '備註'];

function sheet_(name, head) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  var first = sh.getLastRow() ? sh.getRange(1, 1, 1, head.length).getValues()[0] : [];
  if (first.join('|') !== head.join('|')) { sh.getRange(1, 1, 1, head.length).setValues([head]); sh.setFrozenRows(1); }
  return sh;
}
function json_(x) {
  return ContentService.createTextOutput(JSON.stringify(x)).setMimeType(ContentService.MimeType.JSON);
}
function okPw_(pw) {
  var raw = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(pw || ''), Utilities.Charset.UTF_8);
  var hex = raw.map(function (b) { return ('0' + ((b + 256) % 256).toString(16)).slice(-2); }).join('');
  return hex === PW_SHA256;
}
function handlePost(e) {
  if (!e || !e.postData) { Logger.log('這個函式只在網頁送資料時使用，不用在編輯器按「執行」。'); return ContentService.createTextOutput('no data'); }
  var d = JSON.parse(e.postData.contents);
  if (d.type === 'config') {
    if (!okPw_(d.pw)) return json_({ ok: false, error: 'password' });
    PropertiesService.getScriptProperties().setProperty('config', JSON.stringify({ hidden: d.hidden || [], updated: new Date().toISOString() }));
    return json_({ ok: true });
  }
  var now = new Date();
  if (d.type === 'event') {
    sheet_('操作紀錄', EVENT_HEAD).appendRow([now, d.name, '第 ' + d.week + ' 週', d.set, d.action, d.q, d.done, d.total, d.secs, d.note || '']);
    return json_({ ok: true });
  }
  var rate = d.total ? Math.round(d.score / d.total * 100) + '%' : '';
  sheet_('成績', RESULT_HEAD).appendRow([now, d.name, '第 ' + d.week + ' 週', d.set, d.mode, d.score, d.total, rate, d.seconds, d.wrong, d.id || '']);
  var rows = (d.details || []).map(function (x) {
    return [now, d.name, '第 ' + d.week + ' 週', d.set, d.mode, x.n, x.val, x.ok ? '○' : '✕', x.ans || '', d.id || '', x.idx == null ? '' : x.idx, x.qd || '', x.t == null ? '' : x.t, x.p == null ? '' : x.p];
  });
  if (rows.length) {
    var sh = sheet_('作答明細', DETAIL_HEAD);
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, DETAIL_HEAD.length).setValues(rows);
  }
  return json_({ ok: true });
}
function handleGet(e) {
  var p = (e && e.parameter) || {};
  if (p.action === 'config') {
    var c = PropertiesService.getScriptProperties().getProperty('config');
    return json_(c ? JSON.parse(c) : { hidden: [] });
  }
  if (p.action === 'results') {
    if (!okPw_(p.pw)) return json_({ ok: false, error: 'password' });
    var out = { ok: true, results: [], details: [] };
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var r = ss.getSheetByName('成績');
    if (r && r.getLastRow() > 1) {
      var n = Math.min(300, r.getLastRow() - 1);
      out.results = r.getRange(r.getLastRow() - n + 1, 1, n, RESULT_HEAD.length).getValues();
    }
    var dsh = ss.getSheetByName('作答明細');
    if (dsh && dsh.getLastRow() > 1) {
      var m = Math.min(3000, dsh.getLastRow() - 1);
      out.details = dsh.getRange(dsh.getLastRow() - m + 1, 1, m, DETAIL_HEAD.length).getValues();
    }
    return json_(out);
  }
  if (p.action === 'done') {
    // 學生換裝置也看得到哪些題組做過：只回傳這個名字的成績列（時間、週次、題組、模式、答對、題數）和「重設」紀錄
    var name = String(p.name || '').trim();
    if (!name) return json_({ ok: false, error: 'name' });
    var ss2 = SpreadsheetApp.getActiveSpreadsheet(), res = { ok: true, results: [], resets: [] };
    var rs = ss2.getSheetByName('成績');
    if (rs && rs.getLastRow() > 1) {
      rs.getRange(2, 1, rs.getLastRow() - 1, 7).getValues().forEach(function (x) {
        if (String(x[1]).trim() === name) res.results.push([x[0], x[2], x[3], x[4], x[5], x[6]]);
      });
    }
    var ev = ss2.getSheetByName('操作紀錄');
    if (ev && ev.getLastRow() > 1) {
      ev.getRange(2, 1, ev.getLastRow() - 1, 5).getValues().forEach(function (x) {
        if (String(x[1]).trim() === name && String(x[4]) === '重設') res.resets.push([x[0], x[2], x[3]]);
      });
    }
    return json_(res);
  }
  return ContentService.createTextOutput('課後練習成績接收器正常運作中');
}
