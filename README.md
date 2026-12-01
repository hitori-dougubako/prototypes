# prototypes

小さな会社・ネットショップ向けの、業務自動化の試作品（Python・Google Apps Script）です。
どれも実際に動かしてテストし、結果を各フォルダの README に書いています。

| 試作品 | 内容 | 使っているもの |
|---|---|---|
| [order-csv-summary](order-csv-summary/) | ネットショップの注文CSV（Shopify・BASE・楽天ふう）を、月別・商品別に集計してExcelにまとめる | Python, openpyxl |
| [gas-gmail-to-sheet](gas-gmail-to-sheet/) | 決まった件名のメールを探して、スプレッドシートに1行ずつ書き出す（二重書き出し防止・ラベル付け・自動実行） | Google Apps Script, Gmail |
| [gas-form-notify](gas-form-notify/) | Googleフォームの回答を記録・集計し、「急ぎ」のときだけ担当者にメールで知らせる | Google Apps Script, Googleフォーム |
| [gas-invoice-pdf](gas-invoice-pdf/) | スプレッドシートの請求データから、取引先ごとの請求書PDFを一括作成してドライブに保存（1回30件まで、それ以上は続きから） | Google Apps Script, Googleドライブ |
| [gas-ai-inquiry-sort](gas-ai-inquiry-sort/) | 問い合わせを生成AIで種類・急ぎかどうかに分け、返信の下書きを作る（下書きは人が確認してから使う前提） | Google Apps Script, Gemini API |

## データについて

使っているデータは、すべて架空のダミーデータです。実在するお店・人・注文のデータは入っていません。

## 作り方について

作業にはAI（ClaudeとClaude Code）を使っています。

## ライセンス

[MIT](LICENSE)
