/**
 * 見本B：「問い合わせ」シートの本文を生成AI（Gemini API）で分類し、返信の下書きを横の列に書く。
 *
 * - 種類（注文・配送・返品・その他）と、急ぎかどうかを判定する
 * - 返信の下書きを作る（送信はしない。人が確認してから使う前提）
 * - 処理済みの行（「状態」列が入っている行）は二度処理しない
 * - エラーの行は「状態」列に理由を書いて飛ばす
 * - 1回に処理する件数に上限を設ける（使いすぎ防止）
 *
 * - オプション：1時間ごとに自動で動かす（メニューの「自動実行をオンにする」）。
 *   自動実行で「急ぎ」と判定した行があったら、このスクリプトを動かしているアカウント自身に、
 *   Gmailで1通だけまとめて知らせる（件数と、本文の先頭30字だけ）
 *
 * APIキーは、スクリプトのプロパティ「GEMINI_API_KEY」に入れておく（コードやシートには書かない）。
 */

var CONFIG = {
  SHEET_NAME: '問い合わせ',
  MODEL: 'gemini-3.5-flash-lite',  // スクリプトのプロパティ GEMINI_MODEL があれば、そちらを使う
  MAX_PER_RUN: 5,                  // 1回に処理する件数の上限
  MAX_CHARS: 1000,                 // これより長い本文はAIに送らず、エラーにする
  CATEGORIES: ['注文', '配送', '返品', 'その他'],
  SHOP_NAME: 'サンプルショップ（見本）',
  AUTO_RUN_HOURS: 1,               // 自動実行の間隔（時間）
  NOTIFY_URGENT: true,             // 自動実行で「急ぎ」があったら、自分あてに通知する
  NOTIFY_HEAD_CHARS: 30            // 通知に入れる本文の文字数
};

// 列の場所（1始まり）
var COL = { DATE: 1, BODY: 2, CATEGORY: 3, URGENT: 4, REPLY: 5, STATUS: 6, DONE_AT: 7 };
var HEADERS = ['受付日時', '問い合わせ本文', '種類', '急ぎ', '返信の下書き', '状態', '処理日時'];

function onOpen() {
  SpreadsheetApp.getUi().createMenu('AI分類')
    .addItem('未処理の問い合わせを分類する', 'menuClassify')
    .addSeparator()
    .addItem('自動実行をオンにする（1時間ごと）', 'menuEnableAutoRun')
    .addItem('自動実行をオフにする', 'menuDisableAutoRun')
    .addToUi();
}

function menuClassify() {
  var r = classifyInquiries();
  SpreadsheetApp.getUi().alert('処理：' + r.processed + '件（うちエラー ' + r.errors + '件）／残り：' + r.remaining + '件');
}

function menuEnableAutoRun() {
  var r = enableAutoRun();
  SpreadsheetApp.getUi().alert(r === 'created' ? '自動実行をオンにしました（' + CONFIG.AUTO_RUN_HOURS + '時間ごと）' : '自動実行はすでにオンです');
}

function menuDisableAutoRun() {
  var n = disableAutoRun();
  SpreadsheetApp.getUi().alert(n > 0 ? '自動実行をオフにしました' : '自動実行はオフになっています');
}

/** 1時間ごとに autoClassify を動かすトリガーを作る（すでにあれば作らない） */
function enableAutoRun() {
  if (countAutoRunTriggers() > 0) return 'already';
  ScriptApp.newTrigger('autoClassify').timeBased().everyHours(CONFIG.AUTO_RUN_HOURS).create();
  return 'created';
}

/** 自動実行のトリガーをすべて消す。消した数を返す */
function disableAutoRun() {
  var n = 0;
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'autoClassify') { ScriptApp.deleteTrigger(t); n++; }
  });
  return n;
}

function countAutoRunTriggers() {
  return ScriptApp.getProjectTriggers().filter(function (t) { return t.getHandlerFunction() === 'autoClassify'; }).length;
}

/**
 * 自動実行（トリガーから呼ばれる）。未処理の行を分類し、「急ぎ」があれば自分あてに1通だけ通知する。
 * 処理済みの行は二度処理しないので、同じ問い合わせで二度通知することはない。
 */
function autoClassify() {
  var r = classifyInquiries();
  var notified = false;
  if (CONFIG.NOTIFY_URGENT && r.urgent.length > 0) {
    var me = Session.getEffectiveUser().getEmail();  // 送り先はこのアカウント自身だけ
    var lines = r.urgent.map(function (u) { return '・' + u.row + '行目：' + u.head; });
    GmailApp.sendEmail(me, '【急ぎの問い合わせ】' + r.urgent.length + '件（AI分類）',
      'AIが「急ぎ」と判定した問い合わせが ' + r.urgent.length + ' 件あります。\n\n' + lines.join('\n') +
      '\n\nスプレッドシートの「' + CONFIG.SHEET_NAME + '」シートで、返信の下書きを確認してください。\n' +
      '（AIの判定は外れることがあります。このメールは自動で送っています）',
      { name: 'AI分類（自動実行）' });
    notified = true;
  }
  console.log('自動実行：処理 ' + r.processed + '件／急ぎ ' + r.urgent.length + '件／通知 ' + (notified ? '1通' : 'なし'));
  return { processed: r.processed, errors: r.errors, remaining: r.remaining, urgent: r.urgent.length, notified: notified };
}

/**
 * 未処理の行を、上から最大 CONFIG.MAX_PER_RUN 件処理する。
 * @param {Object=} opts {sheetName, maxPerRun} テスト用に差し替えるとき
 * @return {{processed: number, errors: number, remaining: number, urgent: Array}} urgent は今回「急ぎ」と判定した行 {row, head}
 */
function classifyInquiries(opts) {
  opts = opts || {};
  var sheet = getSheet_(opts.sheetName || CONFIG.SHEET_NAME);
  var max = opts.maxPerRun || CONFIG.MAX_PER_RUN;
  var last = sheet.getLastRow();
  if (last < 2) return { processed: 0, errors: 0, remaining: 0, urgent: [] };

  var values = sheet.getRange(2, 1, last - 1, HEADERS.length).getValues();
  var todo = [];
  values.forEach(function (r, i) {
    if (String(r[COL.BODY - 1]).trim() !== '' && String(r[COL.STATUS - 1]).trim() === '') todo.push(i + 2);
  });

  var processed = 0, errors = 0, urgent = [];
  todo.slice(0, max).forEach(function (row) {
    var body = String(sheet.getRange(row, COL.BODY).getValue()).trim();
    var out;
    try {
      if (body.length > CONFIG.MAX_CHARS) throw new Error('本文が長すぎます（' + body.length + '文字。上限 ' + CONFIG.MAX_CHARS + '文字）');
      out = classifyOne_(body);
      sheet.getRange(row, COL.CATEGORY, 1, 3).setValues([[out.category, out.urgent ? '急ぎ' : '-', out.reply]]);
      sheet.getRange(row, COL.STATUS).setValue('完了');
      if (out.urgent) urgent.push({ row: row, head: body.replace(/\s+/g, ' ').slice(0, CONFIG.NOTIFY_HEAD_CHARS) });
    } catch (err) {
      sheet.getRange(row, COL.STATUS).setValue('エラー：' + safeMessage_(err));
      errors++;
    }
    sheet.getRange(row, COL.DONE_AT).setValue(new Date()).setNumberFormat('yyyy/mm/dd hh:mm:ss');
    processed++;
  });
  var result = { processed: processed, errors: errors, remaining: Math.max(0, todo.length - processed), urgent: urgent };
  console.log('処理 ' + result.processed + '件（エラー ' + result.errors + '件）／残り ' + result.remaining + '件');
  return result;
}

// ------------------------------------------------------------ AI に聞く部分

/** 1件の本文を Gemini API で分類し、返信の下書きを作る */
function classifyOne_(body) {
  var props = PropertiesService.getScriptProperties();
  var key = props.getProperty('GEMINI_API_KEY');
  if (!key) throw new Error('APIキーが設定されていません（スクリプトのプロパティ GEMINI_API_KEY）');
  var model = props.getProperty('GEMINI_MODEL') || CONFIG.MODEL;

  var prompt =
    'あなたはネットショップ「' + CONFIG.SHOP_NAME + '」のお客様窓口の担当です。\n' +
    '次のお問い合わせを読み、JSONで答えてください。\n' +
    '- category：「注文」「配送」「返品」「その他」のどれか1つ。' +
    '注文＝注文の内容・変更・キャンセル・支払い、配送＝届く日・届かない・配送先、返品＝返品・交換・返金・不良品、その他＝それ以外\n' +
    '- urgent：急いで対応すべきなら true（例：今日・明日が期限、商品が壊れている・届かず困っている、強い不満）。それ以外は false\n' +
    '- reply：お客様への返信の下書き（日本語・丁寧語・200文字以内）。お客様の名前は「お客様」とし、' +
    '確認できない事実（在庫・日付・金額など）は約束せず「確認してご連絡します」と書く\n\n' +
    'お問い合わせ：\n"""\n' + body + '\n"""';

  var payload = {
    contents: [{ role: 'user', parts: [{ text: prompt }] }],
    generationConfig: {
      temperature: 0.2,
      responseMimeType: 'application/json',
      responseSchema: {
        type: 'OBJECT',
        properties: {
          category: { type: 'STRING', enum: CONFIG.CATEGORIES },
          urgent: { type: 'BOOLEAN' },
          reply: { type: 'STRING' }
        },
        required: ['category', 'urgent', 'reply']
      }
    }
  };
  // APIキーはURLではなくヘッダーで送る（URLやログに残さないため）
  var res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent', {
    method: 'post',
    contentType: 'application/json',
    headers: { 'x-goog-api-key': key },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });
  var code = res.getResponseCode();
  if (code !== 200) {
    var msg = '';
    try { msg = JSON.parse(res.getContentText()).error.message; } catch (e) { /* 無視 */ }
    throw new Error('AIのAPIがエラーを返しました（HTTP ' + code + '）' + (msg ? '：' + msg.slice(0, 120) : ''));
  }
  var data = JSON.parse(res.getContentText());
  var text = data.candidates && data.candidates[0] && data.candidates[0].content &&
    data.candidates[0].content.parts.map(function (p) { return p.text || ''; }).join('');
  if (!text) throw new Error('AIの答えが空でした');
  var out = JSON.parse(text);
  if (CONFIG.CATEGORIES.indexOf(out.category) === -1) throw new Error('種類が想定外です：' + out.category);
  return { category: out.category, urgent: out.urgent === true, reply: String(out.reply || '').slice(0, 400) };
}

/** エラーの文からAPIキーらしい文字を消す（念のため） */
function safeMessage_(err) {
  var key = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY') || '';
  var m = String(err && err.message || err);
  if (key) m = m.split(key).join('(キー)');
  return m.replace(/AIza[0-9A-Za-z_-]{20,}/g, '(キー)').slice(0, 200);
}

function getSheet_(name) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss.getSpreadsheetTimeZone() !== 'Asia/Tokyo') ss.setSpreadsheetTimeZone('Asia/Tokyo');
  var sheet = ss.getSheetByName(name) || ss.insertSheet(name);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold').setBackground('#DDEBF7');
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(COL.DATE, 130);
    sheet.setColumnWidth(COL.BODY, 320);
    sheet.setColumnWidth(COL.CATEGORY, 60);
    sheet.setColumnWidth(COL.URGENT, 50);
    sheet.setColumnWidth(COL.REPLY, 380);
    sheet.setColumnWidth(COL.STATUS, 140);
    sheet.setColumnWidth(COL.DONE_AT, 140);
    sheet.getRange('B:B').setWrap(true);
    sheet.getRange('E:E').setWrap(true);
  }
  return sheet;
}

/** 確認用：APIキーが入っているか（キーそのものは返さない） */
function checkApiKey() {
  var key = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  return { hasKey: !!key, length: key ? key.length : 0 };
}

/** 確認用：使えるモデルの名前を一覧にする（flash を含むものだけ） */
function listModels() {
  var key = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!key) throw new Error('APIキーが設定されていません');
  var res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models?pageSize=100', {
    headers: { 'x-goog-api-key': key }, muteHttpExceptions: true
  });
  if (res.getResponseCode() !== 200) return 'HTTP ' + res.getResponseCode();
  return (JSON.parse(res.getContentText()).models || []).map(function (m) { return m.name; })
    .filter(function (n) { return n.indexOf('flash') !== -1; });
}
