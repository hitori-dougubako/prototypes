/**
 * 試作品B：Googleフォームの回答を集計し、「急ぎ」のときだけ担当者にメールで知らせる。
 *
 * - setup() で、フォーム「お問い合わせ（試作品）」・シート・トリガーを作る
 * - 回答が来ると onFormSubmit が動き、
 *     1.「回答一覧」シートに1行追加
 *     2.「集計」シートの、種類ごとの件数と「急ぎ」の件数を更新
 *     3.「急ぎ」のときだけ、担当者（このスクリプトを動かしているアカウント自身）にメール
 * - フォームでは個人名やメールアドレスを聞かない
 */

var CONFIG = {
  FORM_TITLE: 'お問い合わせ（試作品）',
  Q_TYPE: '種類',
  Q_BODY: '内容',
  Q_URGENT: '急ぎかどうか',
  TYPES: ['見積もり', '不具合', 'その他'],
  URGENT_YES: '急ぎ',
  URGENT_NO: '急ぎではない',
  SHEET_LIST: '回答一覧',
  SHEET_SUMMARY: '集計',
  NOTIFY_SUBJECT: '【急ぎのお問い合わせ】'
};

var LIST_HEADERS = ['受付日時', '種類', '内容', '急ぎかどうか', '通知'];

/** 最初に1回だけ動かす：フォーム・シート・トリガーを作る（すでにあれば作り直さない）。 */
function setup() {
  var props = PropertiesService.getScriptProperties();
  var form = null;
  var formId = props.getProperty('FORM_ID');
  if (formId) {
    try { form = FormApp.openById(formId); } catch (err) { form = null; }
  }
  var created = false;
  if (!form) {
    form = FormApp.create(CONFIG.FORM_TITLE);
    form.setDescription('試作品のフォームです。お名前やメールアドレスは入力しないでください。');
    form.setCollectEmail(false);
    form.addMultipleChoiceItem().setTitle(CONFIG.Q_TYPE).setChoiceValues(CONFIG.TYPES).setRequired(true);
    form.addParagraphTextItem().setTitle(CONFIG.Q_BODY).setRequired(true);
    form.addMultipleChoiceItem().setTitle(CONFIG.Q_URGENT)
      .setChoiceValues([CONFIG.URGENT_YES, CONFIG.URGENT_NO]).setRequired(true);
    props.setProperty('FORM_ID', form.getId());
    created = true;
  }

  var names = defaultNames_();
  getListSheet_(names);
  updateSummary_(names);

  var hasTrigger = ScriptApp.getProjectTriggers().some(function (t) {
    return t.getHandlerFunction() === 'onFormSubmit';
  });
  if (!hasTrigger) {
    ScriptApp.newTrigger('onFormSubmit').forForm(form).onFormSubmit().create();
  }
  console.log('フォーム: ' + (created ? '作りました' : 'すでにあります') + ' / トリガー: ' + (hasTrigger ? 'すでにあります' : '作りました'));
  return { formCreated: created, triggerCreated: !hasTrigger };
}

/** フォームに回答が来たときに動く（トリガーから呼ばれる）。 */
function onFormSubmit(e) {
  var answer = answerFromResponse_(e.response);
  return processAnswer_(answer, defaultNames_(), {});
}

/** トリガーを消す（止めたいとき）。 */
function deleteTriggers() {
  var n = 0;
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'onFormSubmit') { ScriptApp.deleteTrigger(t); n++; }
  });
  return n;
}

// ------------------------------------------------------------ 内部で使う関数

function defaultNames_() {
  return { list: CONFIG.SHEET_LIST, summary: CONFIG.SHEET_SUMMARY };
}

/** フォームの回答（FormResponse）を、項目名 → 答え の形にする。 */
function answerFromResponse_(response) {
  var a = { timestamp: response.getTimestamp(), type: '', body: '', urgent: '' };
  response.getItemResponses().forEach(function (ir) {
    var title = ir.getItem().getTitle();
    var value = String(ir.getResponse());
    if (title === CONFIG.Q_TYPE) a.type = value;
    else if (title === CONFIG.Q_BODY) a.body = value;
    else if (title === CONFIG.Q_URGENT) a.urgent = value;
  });
  return a;
}

/**
 * 1件の回答を処理する。
 * @param {Object} answer {timestamp, type, body, urgent}
 * @param {Object} names  {list, summary} 書き込むシートの名前
 * @param {Object} opts   {subjectTag: 通知メールの件名の末尾につける文字（テスト用）}
 * @return {Object} {notified: 通知メールを送ったか}
 */
function processAnswer_(answer, names, opts) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var isUrgent = answer.urgent === CONFIG.URGENT_YES;
    if (isUrgent) {
      var me = Session.getEffectiveUser().getEmail();  // 担当者 = このアカウント自身
      // MailApp だと、自分あてのメールが届かないことがあったため GmailApp で送る
      GmailApp.sendEmail(me,
        CONFIG.NOTIFY_SUBJECT + answer.type + ((opts && opts.subjectTag) || ''),
        '急ぎのお問い合わせが届きました。\n\n' +
          '受付日時：' + Utilities.formatDate(answer.timestamp, 'Asia/Tokyo', 'yyyy/MM/dd HH:mm') + '\n' +
          '種類：' + answer.type + '\n' +
          '内容：\n' + answer.body + '\n',
        { name: 'お問い合わせ通知（試作品）' });
    }
    var sheet = getListSheet_(names);
    sheet.appendRow([answer.timestamp, answer.type, answer.body, answer.urgent, isUrgent ? 'メール送信済み' : '-']);
    sheet.getRange(sheet.getLastRow(), 1).setNumberFormat('yyyy/mm/dd hh:mm');
    updateSummary_(names);
    return { notified: isUrgent };
  } finally {
    lock.releaseLock();
  }
}

/** 「回答一覧」から数え直して、「集計」シートを書きかえる。 */
function updateSummary_(names) {
  var list = getListSheet_(names);
  var counts = {};
  CONFIG.TYPES.forEach(function (t) { counts[t] = 0; });
  var total = 0, urgent = 0;
  if (list.getLastRow() >= 2) {
    list.getRange(2, 1, list.getLastRow() - 1, 4).getValues().forEach(function (r) {
      var type = String(r[1]);
      counts[type] = (counts[type] || 0) + 1;
      total++;
      if (r[3] === CONFIG.URGENT_YES) urgent++;
    });
  }
  var rows = [['項目', '件数']];
  Object.keys(counts).forEach(function (t) { rows.push([t, counts[t]]); });
  rows.push(['合計', total]);
  rows.push(['うち「急ぎ」', urgent]);

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(names.summary) || ss.insertSheet(names.summary);
  sheet.clear();
  sheet.getRange(1, 1, rows.length, 2).setValues(rows);
  sheet.getRange(1, 1, 1, 2).setFontWeight('bold').setBackground('#DDEBF7');
  sheet.getRange(rows.length - 1, 1, 2, 2).setFontWeight('bold');
  sheet.getRange(rows.length + 2, 1).setValue('最終更新：' +
    Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss')).setFontColor('#888888');
  sheet.setColumnWidth(1, 140);
  return { counts: counts, total: total, urgent: urgent };
}

/** スプレッドシートの時間帯を日本時間にする（日時の表示がずれないように） */
function ensureTimeZone_(ss) {
  if (ss.getSpreadsheetTimeZone() !== 'Asia/Tokyo') ss.setSpreadsheetTimeZone('Asia/Tokyo');
}

function getListSheet_(names) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureTimeZone_(ss);
  var sheet = ss.getSheetByName(names.list);
  if (!sheet) sheet = ss.insertSheet(names.list);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, LIST_HEADERS.length).setValues([LIST_HEADERS])
      .setFontWeight('bold').setBackground('#DDEBF7');
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1, 140);
    sheet.setColumnWidth(3, 360);
    sheet.setColumnWidth(5, 120);
  }
  return sheet;
}

/** 「集計」シートを読んで {項目: 件数} にする（テスト・確認用）。 */
function readSummary_(name) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  var map = {};
  sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues().forEach(function (r) {
    if (r[0] !== '' && r[1] !== '') map[r[0]] = r[1];
  });
  return map;
}
