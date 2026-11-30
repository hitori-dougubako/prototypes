/**
 * 試作品Aのテスト。テスト用のGoogleアカウントだけで動かすこと。
 *
 * 1. npx clasp run prepareTest   … 前回のテストメールを片付け、テスト用メールを4通（自分あて）送る
 * 2. 30秒ほど待つ（Gmailの検索に出てくるまで少しかかる）
 * 3. npx clasp run runTests      … 書き出しを2回実行し、結果を確かめる
 *
 * 正しい答えは数字で直接書いています（書き出しの結果を答えにはしていません）。
 */

var TEST = {
  SHEET_NAME: 'テスト_メール一覧',
  ORDER_SUBJECTS: [
    '[テスト注文] 注文番号 T-0001',
    '[テスト注文] 注文番号 T-0002',
    '[テスト注文] 注文番号 T-0003'
  ],
  OTHER_SUBJECT: '【テスト】関係ないお知らせ',
  EXPECTED_ROWS: 3
};

/** テストの準備：前回のテストメールをゴミ箱へ移し、テスト用シートを消し、4通のテストメールを自分あてに送る。 */
function prepareTest() {
  var me = Session.getEffectiveUser().getEmail();  // 送り先はテスト用アカウント自身だけ

  // 前回のテストメール（このテストが送ったものだけ）をゴミ箱へ
  var old = GmailApp.search('subject:"[テスト注文]" OR subject:"関係ないお知らせ"', 0, 100);
  var trashed = 0;
  old.forEach(function (t) {
    var subj = t.getFirstMessageSubject();
    if (TEST.ORDER_SUBJECTS.indexOf(subj) !== -1 || subj === TEST.OTHER_SUBJECT) {
      t.moveToTrash();
      trashed++;
    }
  });

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(TEST.SHEET_NAME);
  if (sheet) ss.deleteSheet(sheet);

  var items = [['商品A', 2, 2000], ['商品B', 1, 1500], ['商品C', 3, 9000]];
  TEST.ORDER_SUBJECTS.forEach(function (subject, i) {
    var it = items[i];
    GmailApp.sendEmail(me, subject,
      'ご注文ありがとうございます（これはテスト用のメールです）。\n' +
      '注文番号：T-000' + (i + 1) + '\n商品：' + it[0] + '\n数量：' + it[1] + '\n金額：' + it[2] + '円\n' +
      'お届け予定：3日以内に発送します。',
      { name: 'テスト注文システム' });
  });
  GmailApp.sendEmail(me, TEST.OTHER_SUBJECT, 'これは書き出されてはいけないメールです。',
    { name: 'テスト注文システム' });

  console.log('前回のテストメール ' + trashed + ' 件をゴミ箱へ移し、テストメールを4通送りました');
  return { trashed: trashed, sent: 4 };
}

/** テスト本体。結果を console.log に出し、まとめを返す。 */
function runTests() {
  var results = [];
  function check(name, actual, expected) {
    var ok = actual === expected;
    results.push({ name: name, ok: ok, actual: actual, expected: expected });
    console.log((ok ? 'PASS ' : 'FAIL ') + name + '：結果=' + actual + ' / 正しい答え=' + expected);
  }
  var opts = { SHEET_NAME: TEST.SHEET_NAME };

  var first = exportOrderMails(opts);
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TEST.SHEET_NAME);
  check('1回目で3件書き出す', first, 3);
  check('1回目のあと、シートは3行', sheet.getLastRow() - 1, 3);

  var second = exportOrderMails(opts);
  check('2回目は0件（同じメールを二度書かない）', second, 0);
  check('2回目のあとも、シートは3行のまま', sheet.getLastRow() - 1, 3);

  var subjects = sheet.getRange(2, 3, sheet.getLastRow() - 1, 1).getValues().map(function (r) { return r[0]; });
  check('関係ない件名のメールは書き出されない', subjects.indexOf(TEST.OTHER_SUBJECT), -1);
  check('書き出した件名が T-0001〜T-0003', subjects.slice().sort().join('|'), TEST.ORDER_SUBJECTS.join('|'));

  var bodyLen = sheet.getRange(2, 4).getValue().length;
  check('本文は100文字以内', bodyLen <= 100, true);

  var label = GmailApp.getUserLabelByName(CONFIG.LABEL_NAME);
  var labeled = label ? label.getThreads(0, 100).filter(function (t) {
    return TEST.ORDER_SUBJECTS.indexOf(t.getFirstMessageSubject()) !== -1;
  }).length : 0;
  check('書き出した3件にラベルがつく', labeled, 3);
  var otherLabeled = label ? label.getThreads(0, 100).filter(function (t) {
    return t.getFirstMessageSubject() === TEST.OTHER_SUBJECT;
  }).length : 0;
  check('関係ないメールにはラベルがつかない', otherLabeled, 0);

  // トリガーを作る → 1個 → もう一度作っても1個 → 消す → 0個
  deleteTimeTriggers();
  createTimeTrigger();
  check('トリガーを作ると1個', countTimeTriggers(), 1);
  createTimeTrigger();
  check('もう一度作っても1個のまま', countTimeTriggers(), 1);
  deleteTimeTriggers();
  check('消すと0個', countTimeTriggers(), 0);

  var passed = results.filter(function (r) { return r.ok; }).length;
  console.log('テスト結果：' + passed + ' / ' + results.length + ' 件合格');
  return { passed: passed, total: results.length, failed: results.filter(function (r) { return !r.ok; }) };
}
