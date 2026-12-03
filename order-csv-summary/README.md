# 注文CSV集計ツール（order_summary）

ネットショップの注文CSVを読み込み、**月別・商品別の集計**と**確認が必要な行の一覧**を、Excelファイル1つにまとめるツールです。
Shopify・BASE・楽天ふうの3つの形式に、設定ファイル（JSON）を差し替えるだけで対応します。

## できること

出力するExcelのシート：

| シート | 内容 |
|---|---|
| 月別 | 月、商品代、送料、注文数、行数（最後の行に合計。SUM式なのでExcelで再計算されます） |
| 商品別 | 商品番号、商品名、数量、商品代 |
| 確認が必要な行 | 日付が読めない行・金額や数量が数字でない行などを、CSVの行番号と理由つきで一覧にします（集計には入れません） |

集計の決まり：

- **文字コードを自動で判別**します（UTF-8・BOM付きUTF-8・Shift_JIS／cp932）
- **注文数は注文IDの種類で数えます**。1つの注文が複数行に分かれていても1件です
- **送料など注文ごとの金額は、注文ごとに1回だけ**足します。2行目以降に同じ額が繰り返されていても、空欄でも同じ結果です
- **キャンセルの注文は除きます**。キャンセルを表す言葉は設定ファイルで指定します
- **月の区切りは日時で判定**します（11/30 23:59 は11月、12/1 0:00 は12月）。タイムゾーン付きの日時（例：`2026-11-30 23:59:00 +0900`）は、書かれている時刻のまま使います
- **商品番号などは文字列のまま**扱います（`00123` の先頭の0は消えません）
- **列は列名で探します**（列の位置では探しません）。列の並び順が違っても動きます
- 「1,000」「¥500」「1000円」のような金額も数字として読みます

## 使い方

Python 3.9 以上と openpyxl が必要です。

```bash
python3 -m venv .venv
.venv/bin/pip install openpyxl
```

```bash
.venv/bin/python order_summary.py samples/base_orders_sjis.csv -c config_base.json -o 集計_base.xlsx
```

実行すると、次のように結果の要約も表示されます。

```
文字コード: cp932
読んだ行: 9 行 / 注文: 7 件（うちキャンセル 1 件）
  2026-11  商品代    12,500  送料   1,800  注文 3 件  行 5 行
  2026-12  商品代     1,000  送料     500  注文 1 件  行 1 行
確認が必要な行: 2 行
出力: 集計_base.xlsx
```

## 設定ファイルの書き方

`columns` に「ツールの項目名」と「CSVの列名」の対応を書きます。

```json
{
  "columns": {
    "order_id": "注文ID",
    "order_datetime": "注文日時",
    "product_name": "商品名",
    "product_code": "商品コード",
    "unit_price": "価格",
    "quantity": "数量",
    "line_amount": "合計金額",
    "shipping": "送料",
    "status": "発送状況"
  },
  "cancel_values": ["キャンセル"]
}
```

| 項目 | 必須 | 意味 |
|---|---|---|
| order_id | ○ | 注文ID |
| order_datetime | ○ | 注文日時 |
| product_name | ○ | 商品名 |
| quantity | ○ | 数量 |
| unit_price | △ | 単価（`line_amount` が無いときは必須。商品代＝単価×数量） |
| line_amount |  | 1行の金額（価格×数量）。あればこちらを商品代に使う |
| product_code |  | 商品番号・SKU |
| shipping |  | 送料（注文ごとの金額） |
| status |  | 注文の状態。`cancel_values` のどれかと同じならキャンセル |
| cancelled_at |  | キャンセル日時など。空欄でなければキャンセル |
| `date_formats`（columnsの外） |  | 日時の書き方を追加したいとき（Pythonの strptime の形式） |

注文ごとの項目（注文日時・送料・状態）が2行目以降で空欄の場合は、同じ注文の最初の値を使います。

### 用意している設定ファイル

| ファイル | 対象 | 列名の出どころ |
|---|---|---|
| `config_shopify.json` | Shopify の注文エクスポートCSV | Shopify公式ヘルプの項目一覧（Name、Created at、Lineitem name、Lineitem quantity、Lineitem price、Lineitem SKU、Shipping、Financial Status、Canceled at）。`Financial Status` が `voided` か、`Canceled at` が入っている注文をキャンセルとして除きます |
| `config_base.json` | BASE（注文データダウンロード App）のCSV | BASE公式ヘルプの項目一覧（注文ID、注文日時、商品名、価格、数量、合計金額、送料、発送状況）。`商品コード` は「商品コード App」を使っているときだけ出る列なので、無い場合は `product_code` の行を消してください |
| `config_rakuten_like.json` | 楽天市場ふうのCSV | **楽天の列名は例です。** 公式マニュアルを確認できていないため、実際のファイルの1行目に合わせて書き換えてください |

## テスト

```bash
.venv/bin/python -m unittest -v test_order_summary.py
```

テストの正しい答えは、ダミーデータから、スクリプトとは別に（AI＝Claude Code が）計算した数字を、テストの中に直接書いています。次のことを確かめます：月別の商品代・送料・注文数、商品別の数量、キャンセルの除外、月の境目、先頭の0、文字コードの判別、「確認が必要な行」の件数、送料の繰り返し／空欄、出力したExcelの中身。

## ダミーデータ（`samples/`）

中身はすべて架空です（名前・住所・メールアドレスの列はありません）。3つの形式とも同じ注文を、それぞれの形式で書いています。

| ファイル | 形式 | 文字コード |
|---|---|---|
| `base_orders_sjis.csv` | BASE | Shift_JIS（cp932） |
| `shopify_orders_utf8.csv` | Shopify | UTF-8 |
| `rakuten_like_orders_utf8bom.csv` | 楽天ふう | BOM付きUTF-8 |

含めているケース：1注文が2行（送料が2行とも入っている注文と、2行目が空欄の注文）、キャンセル、月の境目（11/30 23:59 と 12/1 0:00）、先頭が0の商品番号、日付が読めない行、金額が数字でない行。
作り直すときは `python3 samples/make_samples.py` を実行します。

## 確認した環境

- macOS 13.0（Apple Silicon）
- Python 3.9.6、openpyxl 3.1.5
- Microsoft Excel for Mac 16.101：出力したファイルをExcelで開いて再計算・保存し、Pythonで読み直して、テストの正しい答えと一致することを確認しました

## ファイル構成

```
order_summary.py          ツール本体
test_order_summary.py     テスト
config_*.json             設定ファイルの例（3つ）
samples/                  ダミーデータと、その作成スクリプト
demo/                     動作の録画（demo.mp4 / demo.gif）と、その作成スクリプト
```

## 動作の様子

![動作の様子](demo/demo.gif)

ツールを実行し、できたExcelファイルを開いて「月別」シートを表示するまでの約29秒です（`demo/demo.mp4`）。
録画は `demo/record_demo.sh`、上下の切り落としとMP4化は `demo/crop_to_mp4.swift`、GIF化は `demo/make_gif.swift` で行いました（どれもmacOSにもとからある機能だけを使っています）。

---

作業にはAI（ClaudeとClaude Code）を使っています。
