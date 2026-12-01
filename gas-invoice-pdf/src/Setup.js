/**
 * 「ひな形」「請求データ（見本）」「作成ログ」シートを用意する。
 * すでにあるシートは作り直します（見本・テスト用）。
 */

// 見本データ（架空の取引先）
var SAMPLE_DATA = [
  ['テスト商店A', '2026/12/01', '2026/12/31', '月次集計シートの作成', 1, 30000],
  ['テスト商店A', '2026/12/01', '2026/12/31', '保守サポート（12月分）', 1, 5000],
  ['テスト商店B', '2026/12/01', '2026/12/31', 'GASによる自動化の設定', 1, 50000],
  ['テスト商店B', '2026/12/01', '2026/12/31', '動作確認', 2, 3500],
  ['テスト商店B', '2026/12/01', '2026/12/31', '操作説明資料の作成', 1, 8000],
  ['テスト商店B', '2026/12/01', '2026/12/31', '消耗品', 3, 333],
  ['テスト商店C', '2026/12/01', '2026/12/31', 'CSVデータの整理', 1, 12345]
];

function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureTimeZone_(ss);

  // 請求データ
  var data = recreateSheet_(ss, CONFIG.SHEET_DATA);
  data.getRange(1, 1, 1, DATA_HEADERS.length).setValues([DATA_HEADERS]).setFontWeight('bold').setBackground('#DDEBF7');
  data.getRange(2, 1, SAMPLE_DATA.length, DATA_HEADERS.length).setValues(SAMPLE_DATA.map(function (r) {
    return [r[0], new Date(r[1]), new Date(r[2]), r[3], r[4], r[5]];
  }));
  data.getRange(2, 2, SAMPLE_DATA.length, 2).setNumberFormat('yyyy/mm/dd');
  data.getRange(2, 6, SAMPLE_DATA.length, 1).setNumberFormat('#,##0');
  data.setFrozenRows(1);
  data.setColumnWidth(1, 120);
  data.setColumnWidth(4, 220);

  buildTemplate_(recreateSheet_(ss, CONFIG.SHEET_TEMPLATE));

  var log = ss.getSheetByName(CONFIG.SHEET_LOG);
  if (log) ss.deleteSheet(log);
  getLogSheet_();

  // 最初からある「シート1」は消す
  ['シート1', 'Sheet1'].forEach(function (n) {
    var s = ss.getSheetByName(n);
    if (s && ss.getSheets().length > 1) ss.deleteSheet(s);
  });
  ss.setActiveSheet(data);
  console.log('ひな形・請求データ・作成ログを用意しました');
  return 'ok';
}

function recreateSheet_(ss, name) {
  var old = ss.getSheetByName(name);
  if (old) {
    var tmp = ss.insertSheet('_tmp_' + Date.now());
    ss.deleteSheet(old);
    var sheet = tmp.setName(name);
    return sheet;
  }
  return ss.insertSheet(name);
}

/** 請求書の見た目（A1:D30）を作る。金額は式で計算する */
function buildTemplate_(t) {
  t.setHiddenGridlines(true);
  t.setColumnWidth(1, 300);
  t.setColumnWidth(2, 70);
  t.setColumnWidth(3, 110);
  t.setColumnWidth(4, 130);
  t.getRange('A1:D30').setFontFamily('Noto Sans JP').setFontSize(10).setVerticalAlignment('middle');

  t.getRange('A1:D1').merge().setValue('請　求　書').setFontSize(20).setFontWeight('bold').setHorizontalAlignment('center');
  t.setRowHeight(1, 48);

  t.getRange('A3').setValue('（取引先名）　御中').setFontSize(14).setFontWeight('bold');
  t.getRange('A3').setBorder(false, false, true, false, false, false);
  t.getRange('C3:C5').setValues([['請求日'], ['お支払期限'], ['請求番号']]).setHorizontalAlignment('right');
  t.getRange('D3:D4').setNumberFormat('yyyy年m月d日');
  t.getRange('D3:D5').setHorizontalAlignment('right');

  t.getRange('A6').setValue('下記のとおりご請求申し上げます。');
  t.getRange('C7:D7').merge().setValue(CONFIG.ISSUER).setHorizontalAlignment('right').setFontWeight('bold');
  t.getRange('C8:D8').merge().setValue(CONFIG.ISSUER_NO).setHorizontalAlignment('right').setFontSize(9);

  t.getRange('A9').setValue('ご請求金額（税込）').setFontSize(12).setFontWeight('bold').setBackground('#F2F2F2');
  t.getRange('B9:D9').merge().setFormula('=' + CELL.TOTAL).setNumberFormat('"¥"#,##0').setFontSize(16)
    .setFontWeight('bold').setHorizontalAlignment('right').setBackground('#F2F2F2');
  t.getRange('A9:D9').setBorder(true, true, true, true, false, false);
  t.setRowHeight(9, 36);

  t.getRange('A11:D11').setValues([['品目', '数量', '単価', '金額']]).setFontWeight('bold')
    .setBackground('#DDEBF7').setHorizontalAlignment('center');
  var top = CELL.ITEMS_TOP, last = CELL.ITEMS_TOP + CONFIG.MAX_ITEMS - 1;
  for (var r = top; r <= last; r++) {
    t.getRange('D' + r).setFormula('=IF(B' + r + '="","",B' + r + '*C' + r + ')');
  }
  t.getRange('B' + top + ':D' + last).setNumberFormat('#,##0').setHorizontalAlignment('right');
  t.getRange('A11:D' + last).setBorder(true, true, true, true, true, true, '#999999', SpreadsheetApp.BorderStyle.SOLID);

  // 小計・消費税・合計（見本：10%の品目のみ、消費税は合計に対して1円未満切り捨て）
  t.getRange('C23:C25').setValues([['小計'], ['消費税（10%）'], ['合計']]).setHorizontalAlignment('right');
  t.getRange(CELL.SUBTOTAL).setFormula('=SUM(D' + top + ':D' + last + ')');
  t.getRange(CELL.TAX).setFormula('=ROUNDDOWN(' + CELL.SUBTOTAL + '*0.1,0)');
  t.getRange(CELL.TOTAL).setFormula('=' + CELL.SUBTOTAL + '+' + CELL.TAX);
  t.getRange('D23:D25').setNumberFormat('#,##0').setHorizontalAlignment('right');
  t.getRange('C25:D25').setFontWeight('bold');
  t.getRange('C23:D25').setBorder(true, true, true, true, true, true, '#999999', SpreadsheetApp.BorderStyle.SOLID);

  t.getRange('A27').setValue('お振込先：○○銀行 ○○支店 普通 0000000 サンプルジムショ（見本）');
  t.getRange('A28').setValue('恐れ入りますが、振込手数料はご負担くださいますようお願いいたします。');
  t.getRange('A30').setValue('※ この請求書は見本です。').setFontColor('#888888').setFontSize(9);
}
