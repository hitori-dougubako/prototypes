/**
 * 見本A：スプレッドシートの「請求データ」から、取引先ごとに請求書PDFを一括で作る。
 *
 * - 「ひな形」シート（請求書の見た目）に、取引先ごとに値を差し込んでPDFにする（A4縦）
 * - 小計・消費税・合計は、ひな形シートの「式」で計算する（GASは値を差し込むだけ）
 * - PDFはGoogleドライブのフォルダ CONFIG.FOLDER_NAME に「請求書_取引先名_YYYYMM.pdf」で保存
 *   同じ名前のPDFがすでにあれば、上書きする（同じファイルの中身を新しくする）
 * - 「作成ログ」シートに、作成日時・取引先・合計金額・ファイルのURLなどを書く
 * - オプション：取引先ごとにGmailの「下書き」を作る（送信はしない。送り先は自分自身）
 * - スプレッドシートの上の「請求書」メニューから実行できる
 * - たくさん作るとき：PDFを1つ書き出すごとに1秒待つ。Googleに「頼みすぎ（429）」と言われたら、
 *   2→4→8→16→32秒と待ってやり直し、それでもだめならその取引先は「失敗（429）」として次へ進む
 * - 実行時間が5分を超えそうになったら、新しい取引先に取りかからずに止める。
 *   もう一度実行すると、まだ作っていない取引先（と失敗した取引先）だけを続きから作る。
 *   ただし、請求データ（請求日・支払期限を含む）や「ひな形」シートが前回から変わっていたら、最初から作り直す
 *
 * 税率・端数処理・インボイス制度の記載事項は、お客様の運用に合わせて「ひな形」シートで設定します。
 */

var CONFIG = {
  FOLDER_NAME: '請求書PDF（見本）',
  SHEET_DATA: '請求データ',
  SHEET_TEMPLATE: 'ひな形',
  SHEET_LOG: '作成ログ',
  MAX_ITEMS: 10,           // 1枚の請求書に入る品目の数（ひな形の行数）
  ISSUER: 'サンプル事務所（見本）',
  ISSUER_NO: '登録番号 T0000000000000（見本）',
  WAIT_MS: 1000,           // PDFを1つ書き出すごとに待つ時間
  RETRY_WAITS_SEC: [2, 4, 8, 16, 32],  // 429のときに待つ時間（やり直しの回数ぶん）
  TIME_LIMIT_SEC: 300      // これを超えたら、新しい取引先に取りかからない（Apps Scriptの上限は1回6分）
};

// ひな形シートのセルの場所
var CELL = {
  CUSTOMER: 'A3',
  ISSUE_DATE: 'D3',
  DUE_DATE: 'D4',
  INVOICE_NO: 'D5',
  ITEMS_TOP: 12,           // 品目の1行目（A〜C列に 品目・数量・単価）
  SUBTOTAL: 'D23',
  TAX: 'D24',
  TOTAL: 'D25',
  PRINT_LAST_ROW: 30,      // PDFにする範囲（A1:D30）
  PRINT_LAST_COL: 4
};

var DATA_HEADERS = ['取引先名', '請求日', '支払期限', '品目', '数量', '単価'];
var LOG_HEADERS = ['作成日時', '取引先', '対象月', '合計金額', 'ファイル名', 'ファイルのURL', '状態', 'Gmailの下書き'];

/** スプレッドシートを開いたときに「請求書」メニューを出す */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('請求書')
    .addItem('請求書PDFを作成', 'menuCreateInvoices')
    .addItem('請求書PDFとGmailの下書きを作成', 'menuCreateInvoicesWithDrafts')
    .addSeparator()
    .addItem('ひな形と見本データを用意する', 'setup')
    .addToUi();
}

function menuCreateInvoices() { showResult_(createInvoices({ drafts: false })); }
function menuCreateInvoicesWithDrafts() { showResult_(createInvoices({ drafts: true })); }

function showResult_(results) {
  SpreadsheetApp.getUi().alert(buildResultMessage_(results));
}

/** 実行が終わったときに画面に出す文を作る */
function buildResultMessage_(results) {
  var ok = results.filter(function (r) { return !r.failed; });
  var lines = results.slice(0, 15).map(function (r) {
    return r.customer + '：' + (r.failed ? r.status : r.total.toLocaleString() + '円（' + r.status + '）');
  });
  if (results.length > 15) lines.push('…ほか ' + (results.length - 15) + ' 件（「作成ログ」シートを見てください）');
  var msg = '請求書PDFを ' + ok.length + ' 件作りました。';
  if (results.failedCount) msg += '\n' + results.failedCount + ' 件は作れませんでした（作成ログに「失敗」と書きました）。';
  if (results.remaining) {
    msg += '\n残り ' + results.remaining + ' 件は、もう一度メニューを押すと続きから作ります。';
  } else if (results.failedCount) {
    msg += '\nもう一度メニューを押すと、作れなかった分だけをやり直します。';
  }
  return msg + '\n\n' + lines.join('\n');
}

/**
 * 請求書PDFを一括で作る。
 * @param {{drafts: boolean}} opts drafts=true のとき、Gmailの下書きも作る
 * @return {Array} 取引先ごとの結果 {customer, month, total, subtotal, tax, fileName, fileId, url, status, draftId, failed}
 *   配列には次の値もつけて返す：remaining（時間切れで今回作らなかった件数）、failedCount（失敗した件数）、
 *   skipped（前回までに作り終えていて今回は飛ばした件数）、seconds（かかった秒数）
 */
function createInvoices(opts) {
  opts = opts || {};
  var started = Date.now();
  var limitMs = (opts.timeLimitSec || CONFIG.TIME_LIMIT_SEC) * 1000;
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureTimeZone_(ss);
  var template = ss.getSheetByName(CONFIG.SHEET_TEMPLATE);
  if (!template) throw new Error('「' + CONFIG.SHEET_TEMPLATE + '」シートがありません。メニューの「ひな形と見本データを用意する」を実行してください');
  var groups = readInvoiceData_(ss.getSheetByName(CONFIG.SHEET_DATA));
  groups.forEach(function (g) {
    if (g.items.length > CONFIG.MAX_ITEMS) {
      throw new Error(g.customer + ' の品目が ' + g.items.length + ' 行あります（上限 ' + CONFIG.MAX_ITEMS + ' 行）');
    }
  });
  var folderId = getFolderId_();
  var log = getLogSheet_();
  var me = opts.drafts ? Session.getEffectiveUser().getEmail() : null;  // 下書きの送り先は自分自身だけ

  // 続きから作る：前回が途中で止まっていて、請求データ・ひな形などが変わっていなければ、作り終えた取引先は飛ばす（dataSignature_）
  var progress = loadProgress_(groups, opts.drafts, template);
  var results = [];
  var remaining = 0, skipped = 0, failedCount = 0;

  for (var i = 0; i < groups.length; i++) {
    var g = groups[i];
    var key = g.customer + '|' + g.month;
    if (progress.done[key]) { skipped++; continue; }
    if (Date.now() - started > limitMs) {
      // 時間切れ：まだ作っていない取引先を数えて止める
      for (var j = i; j < groups.length; j++) {
        if (!progress.done[groups[j].customer + '|' + groups[j].month]) remaining++;
      }
      break;
    }

    // 1. ひな形に値を差し込む（金額の計算はシートの式で行う）
    template.getRange(CELL.CUSTOMER).setValue(g.customer + '　御中');
    template.getRange(CELL.ISSUE_DATE).setValue(g.issueDate);
    template.getRange(CELL.DUE_DATE).setValue(g.dueDate);
    template.getRange(CELL.INVOICE_NO).setValue('INV-' + g.month + '-' + ('0' + (i + 1)).slice(-Math.max(2, String(i + 1).length)));
    var rows = [];
    for (var k = 0; k < CONFIG.MAX_ITEMS; k++) {
      var it = g.items[k];
      rows.push(it ? [it.name, it.qty, it.price] : ['', '', '']);
    }
    template.getRange(CELL.ITEMS_TOP, 1, CONFIG.MAX_ITEMS, 3).setValues(rows);
    SpreadsheetApp.flush();

    var subtotal = template.getRange(CELL.SUBTOTAL).getValue();
    var tax = template.getRange(CELL.TAX).getValue();
    var total = template.getRange(CELL.TOTAL).getValue();
    var fileName = '請求書_' + g.customer + '_' + g.month + '.pdf';

    // 2. PDFにする（1秒待ってから。429なら待ってやり直す）
    var blob;
    try {
      blob = exportWithRetry_(ss, template, started).setName(fileName);
    } catch (err) {
      if (!err.rateLimited) throw err;
      failedCount++;
      appendLog_(log, [new Date(), g.customer, g.month, total, fileName, '', '失敗（429）', '-']);
      results.push({ customer: g.customer, month: g.month, subtotal: subtotal, tax: tax, total: total,
        fileName: fileName, fileId: '', url: '', status: '失敗（429）', draftId: '', failed: true });
      continue;
    }

    // 3. ドライブに保存（同じ名前があれば上書き）
    var saved = savePdf_(folderId, fileName, blob);

    // 4. Gmailの下書き（オプション）
    var draftId = '';
    if (opts.drafts) draftId = upsertDraft_(me, g, total, blob);

    // 5. 作成ログ
    appendLog_(log, [new Date(), g.customer, g.month, total, fileName, saved.url, saved.status, draftId ? '作成済み' : '-']);
    progress.done[key] = true;
    results.push({ customer: g.customer, month: g.month, subtotal: subtotal, tax: tax, total: total,
      fileName: fileName, fileId: saved.id, url: saved.url, status: saved.status, draftId: draftId, failed: false });
  }

  // 途中で止まった・失敗があったときは、続きのために記録しておく。全部終わったら記録を消す
  if (remaining > 0 || failedCount > 0) saveProgress_(progress); else clearProgress_();

  results.remaining = remaining;
  results.failedCount = failedCount;
  results.skipped = skipped;
  results.seconds = Math.round((Date.now() - started) / 100) / 10;
  console.log('請求書PDF：作成 ' + (results.length - failedCount) + ' 件／失敗 ' + failedCount + ' 件／残り ' + remaining +
    ' 件／前回までに作成済みで飛ばした ' + skipped + ' 件／' + results.seconds + ' 秒');
  return results;
}

/** PDFの書き出し。毎回1秒待ち、429なら 2→4→8→16→32秒 待ってやり直す。だめなら rateLimited つきのエラーを投げる */
function exportWithRetry_(ss, template, started) {
  Utilities.sleep(CONFIG.WAIT_MS);
  var waits = CONFIG.RETRY_WAITS_SEC;
  for (var n = 0; ; n++) {
    try {
      return exportRangePdf_(ss, template, CELL.PRINT_LAST_ROW, CELL.PRINT_LAST_COL);
    } catch (err) {
      var is429 = String(err && err.message).indexOf('（429）') !== -1;
      if (!is429) throw err;
      // やり直しの回数を使い切った、または待つと6分の上限に近づきすぎるときはあきらめる
      if (n >= waits.length || Date.now() - started + waits[n] * 1000 > 330 * 1000) {  // 330秒＝5分30秒
        var e = new Error('PDFにできませんでした（429）');
        e.rateLimited = true;
        throw e;
      }
      Utilities.sleep(waits[n] * 1000);
    }
  }
}

function appendLog_(log, row) {
  log.appendRow(row);
  log.getRange(log.getLastRow(), 1).setNumberFormat('yyyy/mm/dd hh:mm:ss');
  log.getRange(log.getLastRow(), 4).setNumberFormat('#,##0');
}

/**
 * 続きから作るための記録。次のものが前回と同じときだけ使う（どれかが変わっていたら最初から作る）
 * - 請求データ：取引先・請求日・支払期限・品目（品名・数量・単価）と、その並び順（請求番号に使う）
 * - 「ひな形」シートのPDFにする範囲のうち、スクリプトが書きかえないセルの文字・式（発行者名・登録番号・振込先・税の式など）
 * - 「ひな形」シートの表示形式（日付や金額の見せ方）
 * - 下書きを作るかどうかと、下書きの署名（CONFIG.ISSUER）
 */
function dataSignature_(groups, drafts, template) {
  var text = JSON.stringify({
    data: groups.map(function (g) {
      return [g.customer, g.month, g.issueDate.getTime(), g.dueDate.getTime(),
        g.items.map(function (it) { return [it.name, it.qty, it.price]; })];
    }),
    template: template ? templateSignatureCells_(template) : null,
    drafts: drafts ? 'drafts' : 'pdf',
    issuer: CONFIG.ISSUER
  });
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8));
}

/** ひな形のPDFにする範囲から、取引先ごとに書きかえるセル（取引先名・日付・請求番号・品目）を除いた中身を取り出す */
function templateSignatureCells_(template) {
  var range = template.getRange(1, 1, CELL.PRINT_LAST_ROW, CELL.PRINT_LAST_COL);
  var formulas = range.getFormulas();
  var values = range.getValues();
  var formats = range.getNumberFormats();
  var skip = {};
  [CELL.CUSTOMER, CELL.ISSUE_DATE, CELL.DUE_DATE, CELL.INVOICE_NO].forEach(function (a1) {
    var r = template.getRange(a1);
    skip[r.getRow() + ',' + r.getColumn()] = true;
  });
  for (var row = CELL.ITEMS_TOP; row < CELL.ITEMS_TOP + CONFIG.MAX_ITEMS; row++) {
    for (var col = 1; col <= 3; col++) skip[row + ',' + col] = true;
  }
  var cells = [];
  for (var r = 0; r < values.length; r++) {
    for (var c = 0; c < values[r].length; c++) {
      if (skip[(r + 1) + ',' + (c + 1)]) {
        cells.push(['', formats[r][c]]);
        continue;
      }
      var v = formulas[r][c] || values[r][c];   // 式のセルは、計算の結果ではなく式そのものを見る
      if (v instanceof Date) v = v.getTime();
      cells.push([String(v), formats[r][c]]);
    }
  }
  return cells;
}

function loadProgress_(groups, drafts, template) {
  var sig = dataSignature_(groups, drafts, template);
  var raw = PropertiesService.getScriptProperties().getProperty('PROGRESS');
  if (raw) {
    try {
      var p = JSON.parse(raw);
      if (p.sig === sig) return { sig: sig, done: p.done || {} };
    } catch (err) { /* 読めなければ最初から */ }
  }
  return { sig: sig, done: {} };
}

function saveProgress_(progress) {
  PropertiesService.getScriptProperties().setProperty('PROGRESS', JSON.stringify(progress));
}

function clearProgress_() {
  PropertiesService.getScriptProperties().deleteProperty('PROGRESS');
}

// ------------------------------------------------------------ 内部で使う関数

/** 「請求データ」を、取引先×請求月ごとにまとめる（シートの上からの順番を保つ） */
function readInvoiceData_(sheet) {
  if (!sheet || sheet.getLastRow() < 2) throw new Error('「' + CONFIG.SHEET_DATA + '」シートにデータがありません');
  var values = sheet.getRange(2, 1, sheet.getLastRow() - 1, DATA_HEADERS.length).getValues();
  var groups = [];
  var index = {};
  values.forEach(function (r, i) {
    if (r[0] === '') return;
    var customer = String(r[0]).trim();
    var issue = r[1], due = r[2];
    if (!(issue instanceof Date) || !(due instanceof Date)) {
      throw new Error((i + 2) + '行目：請求日か支払期限が日付になっていません');
    }
    var month = Utilities.formatDate(issue, 'Asia/Tokyo', 'yyyyMM');
    var key = customer + '|' + month;
    if (!(key in index)) {
      index[key] = groups.length;
      groups.push({ customer: customer, month: month, issueDate: issue, dueDate: due, items: [] });
    }
    groups[index[key]].items.push({ name: r[3], qty: r[4], price: r[5] });
  });
  return groups;
}

/** 保存先のフォルダのIDを返す（無ければ作る） */
function getFolderId_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('FOLDER_ID');
  if (id) {
    try {
      var f = Drive.Files.get(id, { fields: 'id,trashed' });
      if (!f.trashed) return id;
    } catch (err) { /* 消えていたら作り直す */ }
  }
  var folder = Drive.Files.create({ name: CONFIG.FOLDER_NAME, mimeType: 'application/vnd.google-apps.folder' });
  props.setProperty('FOLDER_ID', folder.id);
  return folder.id;
}

/** PDFを保存する。同じ名前のファイルがフォルダにあれば中身を上書きする */
function savePdf_(folderId, fileName, blob) {
  var q = "name = '" + fileName.replace(/'/g, "\\'") + "' and '" + folderId + "' in parents and trashed = false";
  var found = Drive.Files.list({ q: q, fields: 'files(id)', pageSize: 10 }).files || [];
  var file, status;
  if (found.length > 0) {
    file = Drive.Files.update({}, found[0].id, blob, { fields: 'id,webViewLink' });
    status = '上書き';
  } else {
    file = Drive.Files.create({ name: fileName, parents: [folderId], mimeType: 'application/pdf' }, blob,
      { fields: 'id,webViewLink' });
    status = '新規';
  }
  return { id: file.id, url: file.webViewLink, status: status };
}

/** シートの指定範囲をA4縦のPDFにする */
function exportRangePdf_(ss, sheet, lastRow, lastCol) {
  var url = 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=pdf' +
    '&gid=' + sheet.getSheetId() +
    '&r1=0&c1=0&r2=' + lastRow + '&c2=' + lastCol +
    '&size=A4&portrait=true&fitw=true&gridlines=false&printtitle=false&sheetnames=false' +
    '&pagenum=UNDEFINED&horizontal_alignment=CENTER' +
    '&top_margin=0.6&bottom_margin=0.6&left_margin=0.6&right_margin=0.6';
  var res = UrlFetchApp.fetch(url, {
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
    muteHttpExceptions: true
  });
  if (res.getResponseCode() !== 200) throw new Error('PDFにできませんでした（' + res.getResponseCode() + '）');
  return res.getBlob();
}

/** 取引先ごとのGmailの下書きを作る。前に作った下書きがあれば、作り直さずに中身を新しくする */
function upsertDraft_(me, g, total, blob) {
  var props = PropertiesService.getScriptProperties();
  var key = 'DRAFT_' + g.customer + '_' + g.month;
  var subject = '【請求書】' + g.month.slice(0, 4) + '年' + Number(g.month.slice(4)) + '月分のご請求（' + g.customer + ' 様）';
  var body = g.customer + ' 御中\n\nいつもお世話になっております。\n' +
    g.month.slice(0, 4) + '年' + Number(g.month.slice(4)) + '月分の請求書をお送りします。\n' +
    'ご請求金額：' + total.toLocaleString() + '円（税込）\n' +
    'お支払期限：' + Utilities.formatDate(g.dueDate, 'Asia/Tokyo', 'yyyy年M月d日') + '\n\n' +
    'ご確認のほど、よろしくお願いいたします。\n\n' + CONFIG.ISSUER + '\n（これは見本の下書きです）';
  var options = { attachments: [blob.copyBlob()] };
  var id = props.getProperty(key);
  if (id) {
    try {
      GmailApp.getDraft(id).update(me, subject, body, options);
      return id;
    } catch (err) { /* 下書きが消えていたら作り直す */ }
  }
  var draft = GmailApp.createDraft(me, subject, body, options);
  props.setProperty(key, draft.getId());
  return draft.getId();
}

function getLogSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(CONFIG.SHEET_LOG) || ss.insertSheet(CONFIG.SHEET_LOG);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, LOG_HEADERS.length).setValues([LOG_HEADERS]).setFontWeight('bold').setBackground('#DDEBF7');
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1, 150);
    sheet.setColumnWidth(5, 220);
    sheet.setColumnWidth(6, 300);
  }
  return sheet;
}

function ensureTimeZone_(ss) {
  if (ss.getSpreadsheetTimeZone() !== 'Asia/Tokyo') ss.setSpreadsheetTimeZone('Asia/Tokyo');
}
