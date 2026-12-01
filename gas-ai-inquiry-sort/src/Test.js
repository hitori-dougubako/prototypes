/**
 * 見本Bのテスト。テスト用のGoogleアカウントだけで動かすこと（APIキーが必要）。
 *
 *   npx clasp run setupSample   … 「問い合わせ」シートに見本の8件を入れる
 *   npx clasp run runTests      … テスト用シートで分類を3回実行し、結果を確かめる
 *
 * AIの答えは毎回少し変わることがあるので、分類は全問正解でなくてもよい。何件合ったかを記録する。
 * 決まった動き（処理件数の上限・二度処理しない・エラーの行を飛ばす）は、必ず合っていること。
 */

// 見本の問い合わせ（架空。個人名・住所・電話番号は入れない）。answer が正解
var SAMPLES = [
  { body: '昨日注文した商品の色を、ブルーからグレーに変えたいです。まだ間に合いますか？', category: '注文', urgent: false },
  { body: '注文確定のメールが届きません。ちゃんと注文できているか確認してもらえますか。', category: '注文', urgent: false },
  { body: '1週間前に発送済みになったのに、まだ届きません。明日使う予定なので本当に困っています。至急確認してください。', category: '配送', urgent: true },
  { body: '配送日時を土曜日の午前中に指定することはできますか？', category: '配送', urgent: false },
  { body: '届いたカップが割れていました。すぐに交換してほしいです。週末に贈り物として渡す予定でした。', category: '返品', urgent: true },
  { body: 'サイズが合わなかったので返品したいです。手続きの方法を教えてください。', category: '返品', urgent: false },
  { body: 'ギフト用のラッピングはお願いできますか？', category: 'その他', urgent: false },
  { body: '実店舗はありますか？商品を直接見てみたいです。', category: 'その他', urgent: false }
];

function sampleRows_() {
  return SAMPLES.map(function (s, i) {
    return [new Date(2026, 11, 1, 9, i * 7), s.body, '', '', '', '', ''];
  });
}

/** 「問い合わせ」シートを作り直して、見本の8件を入れる（見せる用） */
function setupSample() {
  return resetSheet_(CONFIG.SHEET_NAME, sampleRows_());
}

function resetSheet_(name, rows) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var old = ss.getSheetByName(name);
  if (old) { var tmp = ss.insertSheet('_tmp_' + Date.now()); ss.deleteSheet(old); tmp.setName(name); }
  var sheet = getSheet_(name);
  sheet.getRange(2, 1, rows.length, HEADERS.length).setValues(rows);
  sheet.getRange(2, 1, rows.length, 1).setNumberFormat('yyyy/mm/dd hh:mm');
  ['シート1', 'Sheet1'].forEach(function (n) {
    var s = ss.getSheetByName(n);
    if (s && ss.getSheets().length > 1) ss.deleteSheet(s);
  });
  return rows.length;
}

function runTests() {
  var results = [];
  function check(name, actual, expected) {
    var ok = actual === expected;
    results.push({ name: name, ok: ok });
    console.log((ok ? 'PASS ' : 'FAIL ') + name + '：結果=' + actual + ' / 正しい答え=' + expected);
  }
  var name = 'テスト_問い合わせ';
  // 見本8件 ＋ エラー確認用の1件（本文が長すぎる → AIに送らずエラー）
  var rows = sampleRows_();
  rows.push([new Date(2026, 11, 1, 18, 0), new Array(1102).join('あ'), '', '', '', '', '']);
  resetSheet_(name, rows);
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);

  // 1回目：上限5件
  var r1 = classifyInquiries({ sheetName: name, maxPerRun: 5 });
  check('1回目の処理件数（上限5件）', r1.processed, 5);
  check('1回目の残り', r1.remaining, 4);
  var doneAt1 = sheet.getRange(2, COL.DONE_AT, 5, 1).getValues().map(function (r) { return String(r[0]); }).join('|');

  // 2回目：残りの4件（処理済みの5件は再処理しない）
  var r2 = classifyInquiries({ sheetName: name, maxPerRun: 5 });
  check('2回目の処理件数（残りの4件だけ）', r2.processed, 4);
  check('2回目のエラー（長すぎる本文の1件）', r2.errors, 1);
  var doneAt1b = sheet.getRange(2, COL.DONE_AT, 5, 1).getValues().map(function (r) { return String(r[0]); }).join('|');
  check('1回目に処理した5件は、2回目に再処理されない（処理日時が変わらない）', doneAt1b, doneAt1);

  // 3回目：もう処理する行が無い
  var r3 = classifyInquiries({ sheetName: name, maxPerRun: 5 });
  check('3回目の処理件数', r3.processed, 0);

  var status = sheet.getRange(2, COL.STATUS, 9, 1).getValues().map(function (r) { return String(r[0]); });
  check('見本8件の状態がすべて「完了」', status.slice(0, 8).filter(function (s) { return s === '完了'; }).length, 8);
  check('エラーの行に理由が書かれている', status[8].indexOf('エラー：本文が長すぎます') === 0, true);

  // 分類の正解率（AIなので全問正解でなくてもよい）
  var got = sheet.getRange(2, COL.CATEGORY, 8, 3).getValues();
  var catOk = 0, urgOk = 0, replyOk = 0, detail = [];
  SAMPLES.forEach(function (s, i) {
    var c = got[i][0], u = got[i][1] === '急ぎ', rep = String(got[i][2]);
    if (c === s.category) catOk++;
    if (u === s.urgent) urgOk++;
    if (rep.length >= 20) replyOk++;
    detail.push((i + 1) + ': 種類 ' + c + (c === s.category ? '○' : '×（正解 ' + s.category + '）') +
      ' / 急ぎ ' + (u ? '急ぎ' : '-') + (u === s.urgent ? '○' : '×'));
  });
  detail.forEach(function (d) { console.log(d); });
  console.log('種類の正解：' + catOk + ' / 8　急ぎの正解：' + urgOk + ' / 8　返信の下書きあり：' + replyOk + ' / 8');
  check('返信の下書きが8件とも入っている', replyOk, 8);

  var passed = results.filter(function (r) { return r.ok; }).length;
  console.log('テスト結果（決まった動き）：' + passed + ' / ' + results.length + ' 件合格');
  return { passed: passed, total: results.length,
    failed: results.filter(function (r) { return !r.ok; }).map(function (r) { return r.name; }),
    accuracy: { category: catOk + '/8', urgent: urgOk + '/8' }, detail: detail };
}

// ------------------------------------------------------------ 自動実行と通知のテスト
//   npx clasp run addAutoRunTestRows   … 「問い合わせ」シートに3件足し、1分後に1回だけ動くトリガーを作る
//   2分ほど待つ
//   npx clasp run checkAutoRunTest     … トリガーで処理されたか・通知が1通か を確かめ、もう一度動かして通知しないことを確かめる
//   npx clasp run cleanupAutoRunTest   … 足した3件を消し、トリガーをすべて消す

var AUTO_TEST_ROWS = [
  { body: '注文した商品の数量を、2個から3個に変更できますか？', urgent: false },
  { body: '今日発送予定と聞いていた商品が、まだ発送されていません。明日のイベントで使うので、至急状況を教えてください。', urgent: true },
  { body: '領収書を発行してもらうことはできますか？', urgent: false }
];

function addAutoRunTestRows() {
  var sheet = getSheet_(CONFIG.SHEET_NAME);
  var start = sheet.getLastRow() + 1;
  var rows = AUTO_TEST_ROWS.map(function (s, i) { return [new Date(2026, 11, 1, 15, i * 5), s.body, '', '', '', '', '']; });
  sheet.getRange(start, 1, rows.length, HEADERS.length).setValues(rows);
  sheet.getRange(start, 1, rows.length, 1).setNumberFormat('yyyy/mm/dd hh:mm');
  var props = PropertiesService.getScriptProperties();
  props.setProperty('AUTO_TEST_START_ROW', String(start));
  props.setProperty('AUTO_TEST_SINCE', String(Math.floor(Date.now() / 1000) - 5));

  // 1時間ごとのトリガー：作る → もう一度作っても1個のまま
  disableAutoRun();
  var a = enableAutoRun(), countA = countAutoRunTriggers();
  var b = enableAutoRun(), countB = countAutoRunTriggers();
  // テスト用に、1分後に1回だけ autoClassify を動かすトリガー
  ScriptApp.newTrigger('autoClassify').timeBased().after(60 * 1000).create();
  return { addedRows: [start, start + rows.length - 1], hourlyFirst: a + ':' + countA, hourlySecond: b + ':' + countB,
    triggersNow: countAutoRunTriggers() };
}

function countUrgentMailsSince_(since) {
  var n = 0;
  GmailApp.search('subject:"急ぎの問い合わせ" after:' + since, 0, 20).forEach(function (t) {
    t.getMessages().forEach(function (m) {
      if (m.getDate().getTime() / 1000 >= since && m.getSubject().indexOf('【急ぎの問い合わせ】') === 0) n++;
    });
  });
  return n;
}

function checkAutoRunTest() {
  var props = PropertiesService.getScriptProperties();
  var start = Number(props.getProperty('AUTO_TEST_START_ROW'));
  var since = Number(props.getProperty('AUTO_TEST_SINCE'));
  var sheet = getSheet_(CONFIG.SHEET_NAME);
  var vals = sheet.getRange(start, 1, AUTO_TEST_ROWS.length, HEADERS.length).getValues();
  var rows = vals.map(function (r, i) {
    return { row: start + i, category: r[COL.CATEGORY - 1], urgent: r[COL.URGENT - 1], status: r[COL.STATUS - 1],
      expectedUrgent: AUTO_TEST_ROWS[i].urgent ? '急ぎ' : '-' };
  });
  var urgentJudged = rows.filter(function (r) { return r.urgent === '急ぎ'; }).length;
  var mails1 = 0;
  for (var k = 0; k < 12; k++) { mails1 = countUrgentMailsSince_(since); if (mails1 >= 1 || urgentJudged === 0) break; Utilities.sleep(5000); }
  var mailBody = '';
  GmailApp.search('subject:"急ぎの問い合わせ" after:' + since, 0, 5).forEach(function (t) {
    t.getMessages().forEach(function (m) { if (m.getDate().getTime() / 1000 >= since) mailBody = m.getPlainBody(); });
  });

  // 2回目：もう一度動かしても、処理済みなので分類も通知もしない
  var second = autoClassify();
  Utilities.sleep(20000);
  var mails2 = countUrgentMailsSince_(since);
  return { rows: rows, urgentJudged: urgentJudged, mailsAfterTrigger: mails1, second: second, mailsAfterSecond: mails2,
    mailBodyLines: mailBody.split('\n').filter(function (l) { return l.indexOf('・') === 0; }),
    hasEmailInBody: /@/.test(mailBody), triggers: countAutoRunTriggers() };
}

function cleanupAutoRunTest() {
  var props = PropertiesService.getScriptProperties();
  var start = Number(props.getProperty('AUTO_TEST_START_ROW'));
  var sheet = getSheet_(CONFIG.SHEET_NAME);
  if (start > 1) sheet.deleteRows(start, AUTO_TEST_ROWS.length);
  var removed = disableAutoRun();
  props.deleteProperty('AUTO_TEST_START_ROW');
  props.deleteProperty('AUTO_TEST_SINCE');
  return { deletedRowsFrom: start, triggersRemoved: removed, triggersLeft: countAutoRunTriggers(), lastRow: sheet.getLastRow() };
}
