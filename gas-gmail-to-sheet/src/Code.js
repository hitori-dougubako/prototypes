/**
 * 試作品A：Gmailの注文メールを、スプレッドシートに1行ずつ書き出す。
 *
 * - 件名に CONFIG.SUBJECT_KEYWORD を含むメールを探す
 * - 受信日時・送り主・件名・本文の最初の100文字・メールIDを「メール一覧」シートに書く
 * - 同じメールは二度書かない（メールIDで判定）
 * - 書き出したメールにラベル CONFIG.LABEL_NAME をつける
 * - createTimeTrigger() で1時間ごとに自動で動き、deleteTimeTriggers() で止める
 */

var CONFIG = {
  SUBJECT_KEYWORD: '[テスト注文]',  // 件名にこの言葉を含むメールが対象
  SHEET_NAME: 'メール一覧',
  LABEL_NAME: '転記済み',
  SEARCH_DAYS: 30,                  // 何日前までのメールを探すか
  MAX_THREADS: 100,                 // 1回に調べるスレッドの上限
  BODY_LENGTH: 100,                 // 本文を何文字まで書くか
  TRIGGER_HOURS: 1                  // 自動実行の間隔（時間）
};

var HEADERS = ['受信日時', '送り主', '件名', '本文（最初の100文字）', 'メールID'];

/**
 * メインの処理。新しく書き出した件数を返す。
 * @param {Object=} options テスト用に CONFIG の一部を差し替えるときに使う
 */
function exportOrderMails(options) {
  var conf = Object.assign({}, CONFIG, options || {});
  var sheet = getOrCreateSheet_(conf.SHEET_NAME);
  var known = getExportedIds_(sheet);
  var label = GmailApp.getUserLabelByName(conf.LABEL_NAME) || GmailApp.createLabel(conf.LABEL_NAME);

  // Gmailの検索は記号を無視するので、ここでは大まかに探し、件名の一致はあとで確かめる
  var query = 'in:inbox subject:"' + conf.SUBJECT_KEYWORD + '" newer_than:' + conf.SEARCH_DAYS + 'd';
  var threads = GmailApp.search(query, 0, conf.MAX_THREADS);

  var rows = [];
  var labeled = [];
  threads.forEach(function (thread) {
    var added = false;
    thread.getMessages().forEach(function (msg) {
      if (msg.getSubject().indexOf(conf.SUBJECT_KEYWORD) === -1) return;  // 件名に言葉が無い
      if (known[msg.getId()]) return;                                      // もう書き出した
      known[msg.getId()] = true;
      rows.push([
        msg.getDate(),
        msg.getFrom(),
        msg.getSubject(),
        oneLine_(msg.getPlainBody()).slice(0, conf.BODY_LENGTH),
        msg.getId()
      ]);
      added = true;
    });
    if (added) labeled.push(thread);
  });

  if (rows.length > 0) {
    // 古い順（同じ時刻なら件名の順）
    rows.sort(function (a, b) { return (a[0] - b[0]) || (a[2] < b[2] ? -1 : a[2] > b[2] ? 1 : 0); });
    var start = sheet.getLastRow() + 1;
    sheet.getRange(start, 1, rows.length, HEADERS.length).setValues(rows);
    sheet.getRange(start, 1, rows.length, 1).setNumberFormat('yyyy/mm/dd hh:mm:ss');
    sheet.getRange(start, 5, rows.length, 1).setNumberFormat('@');
  }
  labeled.forEach(function (t) { t.addLabel(label); });

  console.log('調べたスレッド: ' + threads.length + ' / 新しく書き出したメール: ' + rows.length);
  return rows.length;
}

/** 1時間ごとに exportOrderMails を動かすトリガーを作る（すでにあれば作らない）。 */
function createTimeTrigger() {
  var exists = ScriptApp.getProjectTriggers().some(function (t) {
    return t.getHandlerFunction() === 'exportOrderMails';
  });
  if (exists) {
    console.log('トリガーはすでにあります');
    return 'already';
  }
  ScriptApp.newTrigger('exportOrderMails').timeBased().everyHours(CONFIG.TRIGGER_HOURS).create();
  console.log('トリガーを作りました（' + CONFIG.TRIGGER_HOURS + '時間ごと）');
  return 'created';
}

/** exportOrderMails のトリガーをすべて消す。消した数を返す。 */
function deleteTimeTriggers() {
  var n = 0;
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'exportOrderMails') {
      ScriptApp.deleteTrigger(t);
      n++;
    }
  });
  console.log('トリガーを ' + n + ' 個消しました');
  return n;
}

/** いまあるトリガーの数（確認用） */
function countTimeTriggers() {
  return ScriptApp.getProjectTriggers().filter(function (t) {
    return t.getHandlerFunction() === 'exportOrderMails';
  }).length;
}

// ------------------------------------------------------------ 内部で使う関数

/** スプレッドシートの時間帯を日本時間にする（受信日時の表示がずれないように） */
function ensureTimeZone_(ss) {
  if (ss.getSpreadsheetTimeZone() !== 'Asia/Tokyo') ss.setSpreadsheetTimeZone('Asia/Tokyo');
}

function getOrCreateSheet_(name) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureTimeZone_(ss);
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS])
      .setFontWeight('bold').setBackground('#DDEBF7');
    sheet.setFrozenRows(1);
    sheet.setColumnWidths(1, 1, 150);
    sheet.setColumnWidths(2, 1, 220);
    sheet.setColumnWidths(3, 1, 260);
    sheet.setColumnWidths(4, 1, 420);
    sheet.setColumnWidths(5, 1, 140);
  }
  return sheet;
}

function getExportedIds_(sheet) {
  var known = {};
  var last = sheet.getLastRow();
  if (last < 2) return known;
  sheet.getRange(2, 5, last - 1, 1).getValues().forEach(function (r) {
    if (r[0]) known[String(r[0])] = true;
  });
  return known;
}

function oneLine_(text) {
  return String(text || '').replace(/\s+/g, ' ').trim();
}
