"""ダミーの注文CSVを3つの形式で作るスクリプト（中身はすべて架空のデータです）。

    python samples/make_samples.py

3つのファイルは、形式は違っても中身は同じ注文です（テストの正しい答えが共通になります）。
"""
import csv
import io
import os

HERE = os.path.dirname(os.path.abspath(__file__))

# (注文の番号, 日時, 商品番号, 商品名, 単価, 数量, 送料, 状態)
# 送料が None の行は「空欄」、状態 "cancel" はキャンセル、"unshipped" は未発送
ORDERS = [
    (1001, "2026-11-02 09:00:00", "00123", "商品A", "1000", 2, 500, "shipped"),
    (1001, "2026-11-02 09:00:00", "00456", "商品B", "1500", 1, 500, "shipped"),   # 2行目にも送料が入っている
    (1002, "2026-11-05 12:00:00", "00123", "商品A", "1000", 1, 500, "cancel"),    # キャンセル
    (1003, "2026-11-30 23:59:00", "00789", "商品C", "3000", 1, 800, "shipped"),   # 月の境目（11月）
    (1004, "2026-12-01 00:00:00", "00123", "商品A", "1000", 1, 500, "shipped"),   # 月の境目（12月）
    (1005, "2026-11-15 08:00:00", "00456", "商品B", "1500", 2, 500, "unshipped"),
    (1005, "2026-11-15 08:00:00", "00789", "商品C", "3000", 1, None, "unshipped"),  # 2行目の送料は空欄
    (1006, "日付不明", "00123", "商品A", "1000", 1, 500, "shipped"),              # 日付が読めない
    (1007, "2026-12-03 10:00:00", "00456", "商品B", "abc", 1, 500, "shipped"),    # 金額が数字でない
]


def write(path, header, rows, encoding):
    buf = io.StringIO(newline="")
    w = csv.writer(buf, lineterminator="\r\n")
    w.writerow(header)
    w.writerows(rows)
    with open(path, "w", encoding=encoding, newline="") as f:
        f.write(buf.getvalue())


def amount(price, qty):
    try:
        return str(int(price) * qty)
    except ValueError:
        return price


def base():
    status = {"shipped": "発送済み", "unshipped": "未発送", "cancel": "キャンセル"}
    header = ["注文ID", "注文日時", "商品名", "商品コード", "価格", "数量", "合計金額", "送料", "発送状況"]
    rows = []
    for oid, dt, code, name, price, qty, ship, st in ORDERS:
        dt = dt.replace("-", "/") if dt[0].isdigit() else dt
        rows.append([str(oid), dt, name, code, price, qty, amount(price, qty),
                     "" if ship is None else ship, status[st]])
    write(os.path.join(HERE, "base_orders_sjis.csv"), header, rows, "cp932")


def shopify():
    status = {"shipped": "paid", "unshipped": "paid", "cancel": "voided"}
    header = ["Name", "Financial Status", "Fulfillment Status", "Currency", "Subtotal", "Shipping",
              "Total", "Created at", "Lineitem quantity", "Lineitem name", "Lineitem price",
              "Lineitem SKU", "Canceled at"]
    rows = []
    seen = set()
    for oid, dt, code, name, price, qty, ship, st in ORDERS:
        first = oid not in seen
        seen.add(oid)
        created = dt + " +0900" if dt[0].isdigit() else dt
        canceled = "2026-11-05 15:00:00 +0900" if st == "cancel" else ""
        rows.append(["#" + str(oid),
                     status[st] if first else "",            # 2行目以降は空欄（Shopifyの形式）
                     ("fulfilled" if st == "shipped" else "") if first else "",
                     "JPY" if first else "",
                     "", "" if ship is None else ship, "",
                     created, qty, name, price, code, canceled if first else ""])
    write(os.path.join(HERE, "shopify_orders_utf8.csv"), header, rows, "utf-8")


def rakuten_like():
    status = {"shipped": "発送済み", "unshipped": "発送待ち", "cancel": "キャンセル確定"}
    header = ["注文番号", "注文ステータス", "注文日時", "商品名", "商品番号", "単価", "個数", "送料合計"]
    rows = []
    for oid, dt, code, name, price, qty, ship, st in ORDERS:
        dt = dt.replace("-", "/") if dt[0].isdigit() else dt
        rows.append(["999999-20261101-{:010d}".format(oid), status[st], dt, name, code, price, qty,
                     "" if ship is None else ship])
    write(os.path.join(HERE, "rakuten_like_orders_utf8bom.csv"), header, rows, "utf-8-sig")


if __name__ == "__main__":
    base()
    shopify()
    rakuten_like()
    print("samples/ に3つのCSVを作りました")
