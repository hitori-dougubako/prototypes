/**
 * 見本Aのテスト。テスト用のGoogleアカウントだけで動かすこと。
 *
 *   npx clasp run runTests
 *
 * 見本データを用意し直してから、請求書の作成を2回続けて実行し、結果を確かめる。
 * 2回目は「同じ名前のPDFを上書きする」決まりなので、PDFは3つのまま・ファイルIDも同じになるはず。
 *
 * 正しい金額は、見本データから、スクリプトとは別に（AI＝Claude Code が）計算した数字です。
 *   テスト商店A：30,000 + 5,000 = 35,000 → 消費税 3,500 → 合計 38,500
 *   テスト商店B：50,000 + 3,500×2 + 8,000 + 333×3 = 65,999 → 消費税 6,599（6,599.9の切り捨て）→ 合計 72,598
 *   テスト商店C：12,345 → 消費税 1,234（1,234.5の切り捨て）→ 合計 13,579
 */

var EXPECTED = [
  { customer: 'テスト商店A', subtotal: 35000, tax: 3500, total: 38500, fileName: '請求書_テスト商店A_202612.pdf' },
  { customer: 'テスト商店B', subtotal: 65999, tax: 6599, total: 72598, fileName: '請求書_テスト商店B_202612.pdf' },
  { customer: 'テスト商店C', subtotal: 12345, tax: 1234, total: 13579, fileName: '請求書_テスト商店C_202612.pdf' }
];

function runTests() {
  var results = [];
  function check(name, actual, expected) {
    var ok = actual === expected;
    results.push({ name: name, ok: ok });
    console.log((ok ? 'PASS ' : 'FAIL ') + name + '：結果=' + actual + ' / 正しい答え=' + expected);
  }

  setup();
  var first = createInvoices({ drafts: true });
  check('1回目：請求書の数', first.length, 3);
  EXPECTED.forEach(function (e, i) {
    var r = first[i] || {};
    check(e.customer + '：取引先', r.customer, e.customer);
    check(e.customer + '：小計（ひな形の式）', r.subtotal, e.subtotal);
    check(e.customer + '：消費税（ひな形の式）', r.tax, e.tax);
    check(e.customer + '：合計（ひな形の式）', r.total, e.total);
    check(e.customer + '：ファイル名', r.fileName, e.fileName);
  });

  var second = createInvoices({ drafts: true });
  check('2回目：請求書の数', second.length, 3);
  check('2回目：すべて「上書き」', second.filter(function (r) { return r.status === '上書き'; }).length, 3);
  check('2回目：ファイルIDが1回目と同じ（別名で増えない）',
    second.map(function (r) { return r.fileId; }).join(','), first.map(function (r) { return r.fileId; }).join(','));
  check('2回目：下書きIDが1回目と同じ（下書きが増えない）',
    second.map(function (r) { return r.draftId; }).join(','), first.map(function (r) { return r.draftId; }).join(','));

  var files = Drive.Files.list({ q: "'" + getFolderId_() + "' in parents and trashed = false", fields: 'files(name)' }).files || [];
  check('フォルダの中のPDFの数', files.length, 3);
  check('フォルダの中のファイル名', files.map(function (f) { return f.name; }).sort().join(','),
    EXPECTED.map(function (e) { return e.fileName; }).join(','));

  var log = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEET_LOG);
  check('作成ログの行数（3件×2回）', log.getLastRow() - 1, 6);
  var logTotals = log.getRange(2, 4, 3, 1).getValues().map(function (r) { return r[0]; }).join(',');
  check('作成ログの合計金額', logTotals, '38500,72598,13579');

  var drafts = first.filter(function (r) {
    try { return GmailApp.getDraft(r.draftId).getMessage().getAttachments().length === 1; } catch (e) { return false; }
  }).length;
  check('Gmailの下書き（PDF添付つき）', drafts, 3);

  var passed = results.filter(function (r) { return r.ok; }).length;
  console.log('テスト結果：' + passed + ' / ' + results.length + ' 件合格');
  return { passed: passed, total: results.length, failed: results.filter(function (r) { return !r.ok; }).map(function (r) { return r.name; }) };
}

/** 確認用：できたPDFの中身をBase64で返す（手元で画像にして見た目を確かめる） */
function getInvoicePdf(fileName) {
  var q = "name = '" + fileName + "' and '" + getFolderId_() + "' in parents and trashed = false";
  var f = (Drive.Files.list({ q: q, fields: 'files(id)' }).files || [])[0];
  if (!f) throw new Error('見つかりません: ' + fileName);
  var res = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + f.id + '?alt=media', {
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }
  });
  return Utilities.base64Encode(res.getBlob().getBytes());
}

/** 確認用：作成ログの行数と、最後の行の取引先・状態（URLは返さない） */
function readLogSummary() {
  var log = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEET_LOG);
  var n = log.getLastRow() - 1;
  var last = n > 0 ? log.getRange(log.getLastRow(), 1, 1, 8).getDisplayValues()[0] : [];
  return { rows: n, last: [last[0], last[1], last[3], last[6], last[7]] };
}

/**
 * 件数の試験（1回の実行は6分までなので、手順を分けて clasp run で1つずつ呼ぶ）
 *   npx clasp run prepareScale --params '[30]'   … ダミーの取引先 n 件（品目1〜3行）を入れる
 *   npx clasp run runInvoicesSummary             … メニューの「請求書PDFを作成」と同じ処理（結果の数だけ返す）
 *   npx clasp run checkScale --params '[30]'     … フォルダのPDFの数・重なり・作成ログを数える
 *   npx clasp run cleanupScale                   … 試験のPDFをゴミ箱へ、見本データを3件に戻す
 *
 * ダミーの取引先 i（試験商店01〜）の品目は (i % 3) + 1 行で、k 行目は「数量 k・単価 1000×k + i」。
 * 別に計算した合計の例：試験商店01＝5,503円、試験商店15＝1,116円、試験商店29＝15,591円
 */
function scaleName_(i) { return '試験商店' + ('0' + i).slice(-2); }

function prepareScale(n) {
  n = n || 30;
  trashScalePdfs_();
  clearProgress_();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var data = ss.getSheetByName(CONFIG.SHEET_DATA);
  var rows = [];
  for (var i = 1; i <= n; i++) {
    for (var k = 1; k <= (i % 3) + 1; k++) {
      rows.push([scaleName_(i), new Date(2026, 11, 1), new Date(2026, 11, 31), '作業' + k, k, 1000 * k + i]);
    }
  }
  if (data.getLastRow() > 1) data.getRange(2, 1, data.getLastRow() - 1, DATA_HEADERS.length).clearContent();
  data.getRange(2, 1, rows.length, DATA_HEADERS.length).setValues(rows);
  var log = ss.getSheetByName(CONFIG.SHEET_LOG);
  if (log) ss.deleteSheet(log);
  getLogSheet_();
  return { customers: n, dataRows: rows.length };
}

function runInvoicesSummary(timeLimitSec) {
  var r = createInvoices({ drafts: false, timeLimitSec: timeLimitSec || CONFIG.TIME_LIMIT_SEC });
  return { created: r.length - r.failedCount, failed: r.failedCount, remaining: r.remaining, skipped: r.skipped,
    seconds: r.seconds, overwritten: r.filter(function (x) { return x.status === '上書き'; }).length };
}

function checkScale(n) {
  var files = listScalePdfs_();
  var names = files.map(function (f) { return f.name; });
  var unique = names.filter(function (x, i) { return names.indexOf(x) === i; });
  var expected = [];
  for (var i = 1; i <= n; i++) expected.push('請求書_' + scaleName_(i) + '_202612.pdf');
  var missing = expected.filter(function (x) { return names.indexOf(x) === -1; });
  var log = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEET_LOG);
  var rows = log.getLastRow() > 1 ? log.getRange(2, 1, log.getLastRow() - 1, 8).getValues() : [];
  var status = {};
  rows.forEach(function (r) { status[r[6]] = (status[r[6]] || 0) + 1; });
  var totals = {};
  rows.forEach(function (r) { if (r[6] !== '失敗（429）') totals[r[1]] = r[3]; });
  return { pdfs: files.length, uniqueNames: unique.length, missing: missing.length, logRows: rows.length, status: status,
    total01: totals[scaleName_(1)], total15: totals[scaleName_(15)], total29: totals[scaleName_(29)] };
}

function cleanupScale() {
  var trashed = trashScalePdfs_();
  clearProgress_();
  setup();
  var left = (Drive.Files.list({ q: "'" + getFolderId_() + "' in parents and trashed = false", fields: 'files(name)' }).files || [])
    .map(function (f) { return f.name; }).sort();
  return { trashed: trashed, filesLeft: left };
}

function listScalePdfs_() {
  var out = [], token;
  do {
    var res = Drive.Files.list({ q: "'" + getFolderId_() + "' in parents and trashed = false and name contains '試験商店'",
      fields: 'nextPageToken, files(id,name)', pageSize: 100, pageToken: token });
    out = out.concat(res.files || []);
    token = res.nextPageToken;
  } while (token);
  return out;
}

function trashScalePdfs_() {
  var files = listScalePdfs_();
  files.forEach(function (f) { Drive.Files.update({ trashed: true }, f.id); });
  return files.length;
}

/** 画面に出す文のテスト（メニューを使わずに中身を確かめる） */
function testResultMessage() {
  function fake(nOk, nFail, remaining) {
    var arr = [];
    for (var i = 0; i < nOk; i++) arr.push({ customer: '取引先' + i, total: 1000, status: '新規', failed: false });
    for (var j = 0; j < nFail; j++) arr.push({ customer: '失敗' + j, total: 0, status: '失敗（429）', failed: true });
    arr.remaining = remaining; arr.failedCount = nFail;
    return arr;
  }
  var a = buildResultMessage_(fake(35, 0, 15));
  var b = buildResultMessage_(fake(3, 0, 0));
  var c = buildResultMessage_(fake(28, 2, 0));
  return {
    stopped: a.split('\n').slice(0, 2),
    finished: b.split('\n').slice(0, 2),
    withFailures: c.split('\n').slice(0, 3),
    ok: a.indexOf('請求書PDFを 35 件作りました。') === 0 && a.indexOf('残り 15 件は、もう一度メニューを押すと続きから作ります。') !== -1 &&
        b.indexOf('残り') === -1 && c.indexOf('2 件は作れませんでした') !== -1 && c.indexOf('作れなかった分だけをやり直します') !== -1
  };
}

/**
 * 「続きから作る」のテスト。3社の見本で、わざと途中で止めてから、次の3つを確かめる。
 *   1. 何も変えずにもう一度実行 → 作り終えた取引先を飛ばし、残りだけ作る
 *   2. 請求日・支払期限を変えてからもう一度実行 → 飛ばさずに、全件を作り直す
 *   3. ひな形の発行者名を変えてからもう一度実行 → 飛ばさずに、全件を作り直す
 * 途中で止めるために、区切りの時間を3秒にする（PDFを1つ作るのに3秒より長くかかるので、1件目のあとで止まる）。
 * 最後に setup() で見本に戻す。
 *
 *   npx clasp run testResume
 */
function testResume() {
  var results = [];
  function check(name, actual, expected) {
    var ok = actual === expected;
    results.push({ name: name, ok: ok });
    console.log((ok ? 'PASS ' : 'FAIL ') + name + '：結果=' + actual + ' / 正しい答え=' + expected);
  }
  function stopHalfway(label) {
    var r = createInvoices({ drafts: false, timeLimitSec: 3 });
    var made = r.length - r.failedCount;
    check(label + '：途中で止まった（残りがある）', r.remaining > 0, true);
    check(label + '：作った数＋残り＝3', made + r.remaining, 3);
    return made;
  }
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  clearProgress_();
  setup();

  // 1. 何も変えずに続きから
  var made = stopHalfway('1');
  var r1 = createInvoices({ drafts: false });
  check('1 何も変えない：飛ばした数＝前回作った数', r1.skipped, made);
  check('1 何も変えない：今回作った数＝残り', r1.length, 3 - made);
  check('1 何も変えない：残り0', r1.remaining, 0);

  // 2. 請求日・支払期限を変えてから続きから
  made = stopHalfway('2');
  var data = ss.getSheetByName(CONFIG.SHEET_DATA);
  var n = data.getLastRow() - 1;
  var newIssue = new Date(2026, 11, 5), newDue = new Date(2027, 0, 15);
  data.getRange(2, 2, n, 2).setValues(Array.apply(null, Array(n)).map(function () { return [newIssue, newDue]; }));
  var r2 = createInvoices({ drafts: false });
  check('2 請求日を変えた：飛ばした数', r2.skipped, 0);
  check('2 請求日を変えた：今回作った数（全件）', r2.length, 3);
  check('2 請求日を変えた：すべて「上書き」（ファイルは増えない）', r2.filter(function (x) { return x.status === '上書き'; }).length, 3);
  var tpl = ss.getSheetByName(CONFIG.SHEET_TEMPLATE);
  check('2 請求日を変えた：ひな形の請求日が新しい日付', tpl.getRange(CELL.ISSUE_DATE).getValue().getTime(), newIssue.getTime());
  check('2 請求日を変えた：ひな形の支払期限が新しい日付', tpl.getRange(CELL.DUE_DATE).getValue().getTime(), newDue.getTime());

  // 3. ひな形の発行者名を変えてから続きから
  made = stopHalfway('3');
  tpl.getRange('C7').setValue('発行者名を変えたテスト');
  var r3 = createInvoices({ drafts: false });
  check('3 ひな形を変えた：飛ばした数', r3.skipped, 0);
  check('3 ひな形を変えた：今回作った数（全件）', r3.length, 3);

  // 後かたづけ
  clearProgress_();
  setup();
  var files = Drive.Files.list({ q: "'" + getFolderId_() + "' in parents and trashed = false", fields: 'files(name)' }).files || [];
  check('後かたづけ：フォルダのPDFは3つのまま', files.length, 3);
  check('後かたづけ：続きの記録が残っていない', PropertiesService.getScriptProperties().getProperty('PROGRESS'), null);

  var passed = results.filter(function (r) { return r.ok; }).length;
  console.log('続きから作るテスト：' + passed + ' / ' + results.length + ' 件合格');
  return { passed: passed, total: results.length, failed: results.filter(function (r) { return !r.ok; }).map(function (r) { return r.name; }) };
}
