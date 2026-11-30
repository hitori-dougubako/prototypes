/**
 * 動作の見せ方：シートをPDFにする（メールアドレスは隠す）。
 *
 *   npx clasp run exportSheetPdf --params '["メール一覧"]'
 *
 * シートの中身を一時的なシートに写し、メールアドレスを「(メールアドレスは非表示)」に置きかえてから
 * PDFにします。PDFの中身はBase64の文字列で返すので、手元でファイルに戻して保存します。
 */
function exportSheetPdf(sheetName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var src = ss.getSheetByName(sheetName || CONFIG.SHEET_NAME);
  if (!src) throw new Error('シートがありません: ' + sheetName);

  var tmpName = '_公開用_' + src.getName();
  var old = ss.getSheetByName(tmpName);
  if (old) ss.deleteSheet(old);
  var tmp = src.copyTo(ss).setName(tmpName);
  var range = tmp.getDataRange();
  var values = range.getDisplayValues().map(function (row) {
    return row.map(function (v) { return maskEmail_(v); });
  });
  range.setNumberFormat('@').setValues(values).setWrap(true).setVerticalAlignment('top');
  SpreadsheetApp.flush();

  try {
    var url = 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=pdf' +
      '&gid=' + tmp.getSheetId() +
      '&portrait=false&size=A4&fitw=true&gridlines=true&printtitle=false&sheetnames=false' +
      '&pagenum=UNDEFINED&fzr=true&top_margin=0.5&bottom_margin=0.5&left_margin=0.5&right_margin=0.5';
    var res = UrlFetchApp.fetch(url, {
      headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
      muteHttpExceptions: true
    });
    if (res.getResponseCode() !== 200) throw new Error('PDFにできませんでした（' + res.getResponseCode() + '）');
    return Utilities.base64Encode(res.getBlob().getBytes());
  } finally {
    ss.deleteSheet(tmp);
  }
}

/** 見せる用に、シートを消して作り直す（次の exportOrderMails で、もう一度書き出される） */
function resetSheet(sheetName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(sheetName || CONFIG.SHEET_NAME);
  if (sheet) ss.deleteSheet(sheet);
  return 'deleted';
}

function maskEmail_(text) {
  return String(text).replace(/[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/g, '(メールアドレスは非表示)');
}
