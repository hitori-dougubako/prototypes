/**
 * 試作品Bのテスト。テスト用のGoogleアカウントだけで動かすこと。
 *
 * テスト1（処理の関数を直接呼ぶ）
 *   npx clasp run runTests
 *   フォームの回答を模したデータ5件で onFormSubmit と同じ処理を動かし、
 *   「集計」の件数と、届いた通知メールの数を確かめる。テスト用のシート（テスト_…）を使う。
 *
 * テスト2（本物のフォームに回答して、トリガーで動くか確かめる）
 *   npx clasp run submitSampleResponses   … 本物のシートを空にして、フォームに5件回答する
 *   1分ほど待つ
 *   npx clasp run checkSampleResponses    … 本物の「集計」と通知メールの数を確かめる
 *
 * 正しい答えは、下の SAMPLES から、スクリプトとは別に（AI＝Claude Code が）数えた数字を直接書いています。
 */

var SAMPLES = [
  { type: '見積もり', body: 'ホームページの更新の見積もりをお願いします。', urgent: '急ぎ' },
  { type: '不具合', body: 'フォームの送信ボタンが反応しません。', urgent: '急ぎではない' },
  { type: '見積もり', body: '月次の集計作業を自動化したいです。', urgent: '急ぎではない' },
  { type: 'その他', body: '打ち合わせの日程を相談したいです。', urgent: '急ぎではない' },
  { type: '不具合', body: '注文の一覧が表示されません。', urgent: '急ぎ' }
];

var EXPECTED = {
  '見積もり': 2,
  '不具合': 2,
  'その他': 1,
  '合計': 5,
  'うち「急ぎ」': 2,
  NOTIFY_MAILS: 2,
  LIST_ROWS: 5
};

/** フォームの回答（FormResponse）を模したデータを作る */
function fakeEvent_(sample, date) {
  function item(title, value) {
    return { getItem: function () { return { getTitle: function () { return title; } }; },
             getResponse: function () { return value; } };
  }
  var response = {
    getTimestamp: function () { return date; },
    getItemResponses: function () {
      return [item(CONFIG.Q_TYPE, sample.type), item(CONFIG.Q_BODY, sample.body), item(CONFIG.Q_URGENT, sample.urgent)];
    }
  };
  return { response: response };
}

function makeChecker_() {
  var results = [];
  return {
    check: function (name, actual, expected) {
      var ok = actual === expected;
      results.push({ name: name, ok: ok, actual: actual, expected: expected });
      console.log((ok ? 'PASS ' : 'FAIL ') + name + '：結果=' + actual + ' / 正しい答え=' + expected);
    },
    done: function () {
      var passed = results.filter(function (r) { return r.ok; }).length;
      console.log('テスト結果：' + passed + ' / ' + results.length + ' 件合格');
      return { passed: passed, total: results.length, failed: results.filter(function (r) { return !r.ok; }) };
    }
  };
}

/**
 * 届いた通知メールの数を数える（Gmailの検索に出るまで最大90秒待つ）。
 * 同じ件名のメールは1つのスレッドにまとまるので、メール1通ずつ match で確かめる。
 */
function countNotifyMails_(query, expected, match) {
  var n = 0;
  for (var i = 0; i < 18; i++) {
    n = GmailApp.search('subject:"急ぎのお問い合わせ" ' + query, 0, 50).reduce(function (sum, t) {
      return sum + t.getMessages().filter(function (m) {
        return m.getSubject().indexOf(CONFIG.NOTIFY_SUBJECT) === 0 && match(m);
      }).length;
    }, 0);
    if (n >= expected) break;
    Utilities.sleep(5000);
  }
  return n;
}

/** テスト1：処理の関数を、フォームの回答を模したデータで直接呼ぶ */
function runTests() {
  var c = makeChecker_();
  var tag = ' [テストID:' + Utilities.getUuid().slice(0, 8) + ']';
  var names = { list: 'テスト_回答一覧', summary: 'テスト_集計' };
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  [names.list, names.summary].forEach(function (n) { var s = ss.getSheetByName(n); if (s) ss.deleteSheet(s); });

  var notified = 0;
  SAMPLES.forEach(function (s, i) {
    var e = fakeEvent_(s, new Date(2026, 11, 1, 10, i));
    var r = processAnswer_(answerFromResponse_(e.response), names, { subjectTag: tag });
    if (r.notified) notified++;
  });
  SpreadsheetApp.flush();

  c.check('「回答一覧」は5行', ss.getSheetByName(names.list).getLastRow() - 1, EXPECTED.LIST_ROWS);
  var sum = readSummary_(names.summary);
  ['見積もり', '不具合', 'その他', '合計', 'うち「急ぎ」'].forEach(function (k) {
    c.check('集計：' + k, sum[k], EXPECTED[k]);
  });
  c.check('通知を送った回数', notified, EXPECTED.NOTIFY_MAILS);
  var tagId = tag.replace(/^ \[テストID:|\]$/g, '');
  var mails = countNotifyMails_('"' + tagId + '"', EXPECTED.NOTIFY_MAILS, function (m) {
    return m.getSubject().indexOf(tagId) !== -1;
  });
  c.check('届いた通知メールの数（Gmailで確認）', mails, EXPECTED.NOTIFY_MAILS);
  return c.done();
}

/** テスト2の準備：本物のシートを空にして、本物のフォームに5件回答する（トリガーで処理される） */
function submitSampleResponses() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  [CONFIG.SHEET_LIST, CONFIG.SHEET_SUMMARY].forEach(function (n) { var s = ss.getSheetByName(n); if (s) ss.deleteSheet(s); });
  updateSummary_(defaultNames_());

  var form = FormApp.openById(PropertiesService.getScriptProperties().getProperty('FORM_ID'));
  form.deleteAllResponses();
  var items = {};
  form.getItems().forEach(function (it) { items[it.getTitle()] = it; });

  PropertiesService.getScriptProperties().setProperty('SAMPLE_START', String(Math.floor(Date.now() / 1000) - 5));
  SAMPLES.forEach(function (s) {
    form.createResponse()
      .withItemResponse(items[CONFIG.Q_TYPE].asMultipleChoiceItem().createResponse(s.type))
      .withItemResponse(items[CONFIG.Q_BODY].asParagraphTextItem().createResponse(s.body))
      .withItemResponse(items[CONFIG.Q_URGENT].asMultipleChoiceItem().createResponse(s.urgent))
      .submit();
    Utilities.sleep(1500);
  });
  console.log('フォームに5件回答しました。1分ほど待ってから checkSampleResponses を動かしてください');
  return { submitted: SAMPLES.length };
}

/** テスト2の確認：トリガーで処理された結果を確かめる */
function checkSampleResponses() {
  var c = makeChecker_();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  // トリガーの処理が終わるまで最大60秒待つ
  for (var i = 0; i < 12 && ss.getSheetByName(CONFIG.SHEET_LIST).getLastRow() - 1 < EXPECTED.LIST_ROWS; i++) {
    Utilities.sleep(5000);
    SpreadsheetApp.flush();
  }
  c.check('「回答一覧」は5行', ss.getSheetByName(CONFIG.SHEET_LIST).getLastRow() - 1, EXPECTED.LIST_ROWS);
  var sum = readSummary_(CONFIG.SHEET_SUMMARY);
  ['見積もり', '不具合', 'その他', '合計', 'うち「急ぎ」'].forEach(function (k) {
    c.check('集計：' + k, sum[k], EXPECTED[k]);
  });
  var start = PropertiesService.getScriptProperties().getProperty('SAMPLE_START');
  var mails = countNotifyMails_('after:' + start, EXPECTED.NOTIFY_MAILS, function (m) {
    return m.getDate().getTime() / 1000 >= Number(start) && m.getSubject().indexOf('テストID') === -1;
  });
  c.check('届いた通知メールの数（Gmailで確認）', mails, EXPECTED.NOTIFY_MAILS);
  return c.done();
}

/** 確認用：届いている通知メールの件名と日時を一覧にする（メールアドレスは出さない） */
function listNotifyMails() {
  var out = [];
  GmailApp.search('in:anywhere subject:"急ぎのお問い合わせ"', 0, 50).forEach(function (t) {
    t.getMessages().forEach(function (m) {
      out.push(Utilities.formatDate(m.getDate(), 'Asia/Tokyo', 'MM/dd HH:mm:ss') + ' ' + m.getSubject() +
        (m.isInTrash() ? ' (ゴミ箱)' : '') + (m.isInInbox() ? '' : ' (受信トレイ以外)') + (t.isInSpam() ? ' (迷惑メール)' : ''));
    });
  });
  return { start: PropertiesService.getScriptProperties().getProperty('SAMPLE_START'), mails: out.sort() };
}

/** 確認用：「回答一覧」の中身を返す */
function readList() {
  return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEET_LIST).getDataRange().getDisplayValues();
}

