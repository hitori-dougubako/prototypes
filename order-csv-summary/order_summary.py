"""注文CSVを月別・商品別に集計して、Excelファイルにまとめるツール。

使い方:
    python order_summary.py 注文.csv --config config_base.json -o 集計.xlsx

- 列は設定ファイル（JSON）に書いた「列名」で探します（列の位置では探しません）。
- 文字コード（UTF-8 / BOM付きUTF-8 / Shift_JIS(cp932)）は自動で判別します。
- Python 3.9 で動きます。必要な部品は openpyxl だけです。
"""

import argparse
import csv
import io
import json
import re
import sys
from collections import OrderedDict
from datetime import datetime
from decimal import Decimal, InvalidOperation

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

DEFAULT_DATE_FORMATS = [
    "%Y-%m-%d %H:%M:%S %z",
    "%Y-%m-%d %H:%M:%S",
    "%Y-%m-%d %H:%M",
    "%Y/%m/%d %H:%M:%S",
    "%Y/%m/%d %H:%M",
    "%Y-%m-%d",
    "%Y/%m/%d",
]

# 設定ファイルの columns に書ける項目。True は必須。
COLUMN_KEYS = OrderedDict([
    ("order_id", True),        # 注文ID
    ("order_datetime", True),  # 注文日時
    ("product_name", True),    # 商品名
    ("quantity", True),        # 数量
    ("unit_price", False),     # 価格（単価）
    ("line_amount", False),    # 1行の金額（価格×数量）。無ければ 価格×数量 で計算
    ("product_code", False),   # 商品番号・SKU（文字列のまま扱う）
    ("shipping", False),       # 送料（注文ごとの金額）
    ("status", False),         # 注文の状態（キャンセルの判定に使う）
    ("cancelled_at", False),   # キャンセル日時など。空欄でなければキャンセル扱い
])


class ConfigError(Exception):
    pass


# ---------------------------------------------------------------- 読み込み

def detect_encoding(raw):
    """バイト列から文字コードを判別する。"""
    if raw.startswith(b"\xef\xbb\xbf"):
        return "utf-8-sig"
    try:
        raw.decode("utf-8")
        return "utf-8"
    except UnicodeDecodeError:
        pass
    try:
        raw.decode("cp932")
        return "cp932"
    except UnicodeDecodeError:
        raise ValueError("文字コードを判別できませんでした（UTF-8 でも Shift_JIS でもありません）")


def read_csv(path):
    """CSVを読み、(文字コード, 列名のリスト, 行のリスト) を返す。値はすべて文字列のまま。"""
    with open(path, "rb") as f:
        raw = f.read()
    encoding = detect_encoding(raw)
    text = raw.decode(encoding)
    reader = csv.DictReader(io.StringIO(text, newline=""))
    headers = [h.strip() for h in (reader.fieldnames or [])]
    reader.fieldnames = headers
    rows = []
    for row in reader:
        rows.append({k: (v if v is not None else "") for k, v in row.items() if k is not None})
    return encoding, headers, rows


def load_config(path):
    with open(path, encoding="utf-8") as f:
        config = json.load(f)
    validate_config(config)
    return config


def validate_config(config):
    cols = config.get("columns")
    if not isinstance(cols, dict):
        raise ConfigError("設定ファイルに columns がありません")
    for key, required in COLUMN_KEYS.items():
        if required and not cols.get(key):
            raise ConfigError("設定ファイルの columns に {} がありません".format(key))
    if not cols.get("unit_price") and not cols.get("line_amount"):
        raise ConfigError("columns に unit_price か line_amount のどちらかが必要です")


def check_headers(config, headers):
    missing = [name for name in config["columns"].values() if name and name not in headers]
    if missing:
        raise ConfigError("CSVに次の列が見つかりません: {}（CSVの1行目: {}）".format(
            "、".join(missing), "、".join(headers)))


# ---------------------------------------------------------------- 値の変換

def parse_number(text):
    """「1,000」「¥1000」「1000円」などを Decimal にする。空欄は None。数字でなければ ValueError。"""
    s = (text or "").strip()
    if s == "":
        return None
    s = re.sub(r"[,\s¥￥円]", "", s)
    try:
        return Decimal(s)
    except InvalidOperation:
        raise ValueError(text)


def parse_datetime(text, formats):
    s = (text or "").strip()
    for fmt in formats:
        try:
            dt = datetime.strptime(s, fmt)
        except ValueError:
            continue
        # タイムゾーン付きの日時は、書かれている時刻（お店の現地時刻）のまま使う
        return dt.replace(tzinfo=None)
    raise ValueError(text)


def to_number(d):
    """Decimal を Excel に書ける int / float にする。"""
    if d is None:
        return 0
    if d == d.to_integral_value():
        return int(d)
    return float(d)


# ---------------------------------------------------------------- 集計

def summarize(rows, config):
    """行のリストを集計する。

    戻り値: {"monthly": [...], "products": [...], "review": [...], "stats": {...}}
    """
    cols = config["columns"]
    get = lambda row, key: (row.get(cols[key], "") if cols.get(key) else "").strip()
    cancel_values = set(v.strip() for v in config.get("cancel_values", []))
    formats = config.get("date_formats") or DEFAULT_DATE_FORMATS

    # 1. 注文IDごとにまとめる（CSVの順番を保つ）。注文ごとの項目は、空欄なら同じ注文の最初の値を使う
    orders = OrderedDict()
    review = []
    for i, row in enumerate(rows):
        line_no = i + 2  # 1行目は列名
        oid = get(row, "order_id")
        if oid == "":
            review.append(review_item(line_no, row, cols, "注文IDが空欄"))
            continue
        orders.setdefault(oid, []).append((line_no, row))

    monthly = OrderedDict()
    products = OrderedDict()
    cancelled_orders = []

    for oid, lines in orders.items():
        def first_value(key):
            for _, r in lines:
                v = get(r, key)
                if v != "":
                    return v
            return ""

        # キャンセルの判定（注文ごと）
        status = first_value("status")
        is_cancel = (status in cancel_values) or (cols.get("cancelled_at") and first_value("cancelled_at") != "")
        if is_cancel:
            cancelled_orders.append(oid)
            continue

        order_dt_text = first_value("order_datetime")
        valid_lines = []
        order_month = None
        for line_no, r in lines:
            dt_text = get(r, "order_datetime") or order_dt_text
            try:
                dt = parse_datetime(dt_text, formats)
            except ValueError:
                review.append(review_item(line_no, r, cols, "日付が読めない: 「{}」".format(dt_text)))
                continue
            try:
                qty = parse_number(get(r, "quantity"))
                if qty is None:
                    raise ValueError("")
            except ValueError:
                review.append(review_item(line_no, r, cols, "数量が数字でない: 「{}」".format(get(r, "quantity"))))
                continue
            try:
                if cols.get("line_amount"):
                    amount = parse_number(get(r, "line_amount"))
                    if amount is None:
                        raise ValueError("")
                else:
                    price = parse_number(get(r, "unit_price"))
                    if price is None:
                        raise ValueError("")
                    amount = price * qty
            except ValueError:
                key = "line_amount" if cols.get("line_amount") else "unit_price"
                review.append(review_item(line_no, r, cols, "金額が数字でない: 「{}」".format(get(r, key))))
                continue
            month = dt.strftime("%Y-%m")
            if order_month is None:
                order_month = month
            valid_lines.append((r, month, qty, amount))

        if not valid_lines:
            continue

        # 送料は注文ごとに1回だけ（2行目以降に同じ額が入っていても、空欄でも同じ結果）
        shipping = Decimal(0)
        if cols.get("shipping"):
            ship_text = first_value("shipping")
            try:
                shipping = parse_number(ship_text) or Decimal(0)
            except ValueError:
                review.append(review_item(lines[0][0], lines[0][1], cols,
                                          "送料が数字でない: 「{}」（送料は0として集計）".format(ship_text)))

        m = monthly.setdefault(order_month, {"amount": Decimal(0), "shipping": Decimal(0),
                                             "orders": 0, "lines": 0})
        m["shipping"] += shipping
        m["orders"] += 1
        for r, month, qty, amount in valid_lines:
            mm = monthly.setdefault(month, {"amount": Decimal(0), "shipping": Decimal(0),
                                            "orders": 0, "lines": 0})
            mm["amount"] += amount
            mm["lines"] += 1
            pkey = (get(r, "product_code"), get(r, "product_name"))
            p = products.setdefault(pkey, {"quantity": Decimal(0), "amount": Decimal(0)})
            p["quantity"] += qty
            p["amount"] += amount

    monthly_list = [
        {"month": k, "amount": to_number(v["amount"]), "shipping": to_number(v["shipping"]),
         "orders": v["orders"], "lines": v["lines"]}
        for k, v in sorted(monthly.items())
    ]
    product_list = [
        {"code": k[0], "name": k[1], "quantity": to_number(v["quantity"]), "amount": to_number(v["amount"])}
        for k, v in products.items()
    ]
    review.sort(key=lambda x: x["line"])
    return {
        "monthly": monthly_list,
        "products": product_list,
        "review": review,
        "stats": {"rows": len(rows), "orders": len(orders), "cancelled_orders": cancelled_orders},
    }


def review_item(line_no, row, cols, reason):
    g = lambda key: (row.get(cols[key], "") if cols.get(key) else "")
    return {"line": line_no, "order_id": g("order_id"), "order_datetime": g("order_datetime"),
            "product_name": g("product_name"), "reason": reason}


# ---------------------------------------------------------------- Excel出力

HEADER_FONT = Font(bold=True)
HEADER_FILL = PatternFill("solid", fgColor="DDEBF7")
TOTAL_FILL = PatternFill("solid", fgColor="F2F2F2")


def write_header(ws, headers):
    ws.append(headers)
    for c in ws[1]:
        c.font = HEADER_FONT
        c.fill = HEADER_FILL
    ws.freeze_panes = "A2"


def set_widths(ws, widths):
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def write_excel(result, path, has_code=True):
    wb = Workbook()

    ws = wb.active
    ws.title = "月別"
    write_header(ws, ["月", "商品代", "送料", "注文数", "行数"])
    for m in result["monthly"]:
        ws.append([m["month"], m["amount"], m["shipping"], m["orders"], m["lines"]])
        ws.cell(row=ws.max_row, column=1).number_format = "@"
    last = ws.max_row
    total_row = last + 1
    ws.cell(row=total_row, column=1, value="合計")
    for col in "BCDE":
        ws["{}{}".format(col, total_row)] = "=SUM({0}2:{0}{1})".format(col, last) if last >= 2 else 0
    for c in ws[total_row]:
        c.font = HEADER_FONT
        c.fill = TOTAL_FILL
    for row in ws.iter_rows(min_row=2, min_col=2, max_col=3):
        for c in row:
            c.number_format = "#,##0"
    set_widths(ws, [10, 12, 10, 8, 8])

    ws = wb.create_sheet("商品別")
    if has_code:
        write_header(ws, ["商品番号", "商品名", "数量", "商品代"])
        for p in result["products"]:
            ws.append([p["code"], p["name"], p["quantity"], p["amount"]])
            ws.cell(row=ws.max_row, column=1).number_format = "@"  # 先頭の0を消さない
            ws.cell(row=ws.max_row, column=4).number_format = "#,##0"
        set_widths(ws, [12, 24, 8, 12])
    else:
        write_header(ws, ["商品名", "数量", "商品代"])
        for p in result["products"]:
            ws.append([p["name"], p["quantity"], p["amount"]])
            ws.cell(row=ws.max_row, column=3).number_format = "#,##0"
        set_widths(ws, [24, 8, 12])

    ws = wb.create_sheet("確認が必要な行")
    write_header(ws, ["CSVの行", "注文ID", "注文日時", "商品名", "理由"])
    for r in result["review"]:
        ws.append([r["line"], r["order_id"], r["order_datetime"], r["product_name"], r["reason"]])
        ws.cell(row=ws.max_row, column=2).number_format = "@"
    set_widths(ws, [8, 12, 22, 20, 40])

    wb.save(path)


# ---------------------------------------------------------------- 実行

def run(csv_path, config_path, out_path):
    config = load_config(config_path)
    encoding, headers, rows = read_csv(csv_path)
    check_headers(config, headers)
    result = summarize(rows, config)
    result["encoding"] = encoding
    write_excel(result, out_path, has_code=bool(config["columns"].get("product_code")))
    return result


def main(argv=None):
    ap = argparse.ArgumentParser(description="注文CSVを月別・商品別に集計してExcelにまとめます")
    ap.add_argument("csv", help="注文CSVファイル")
    ap.add_argument("--config", "-c", required=True, help="列の対応を書いた設定ファイル（JSON）")
    ap.add_argument("--output", "-o", default="集計結果.xlsx", help="出力するExcelファイル")
    args = ap.parse_args(argv)
    try:
        result = run(args.csv, args.config, args.output)
    except (ConfigError, ValueError, OSError) as e:
        print("エラー: {}".format(e), file=sys.stderr)
        return 1
    s = result["stats"]
    print("文字コード: {}".format(result["encoding"]))
    print("読んだ行: {} 行 / 注文: {} 件（うちキャンセル {} 件）".format(
        s["rows"], s["orders"], len(s["cancelled_orders"])))
    for m in result["monthly"]:
        print("  {}  商品代 {:>9,}  送料 {:>7,}  注文 {} 件  行 {} 行".format(
            m["month"], m["amount"], m["shipping"], m["orders"], m["lines"]))
    print("確認が必要な行: {} 行".format(len(result["review"])))
    print("出力: {}".format(args.output))
    return 0


if __name__ == "__main__":
    sys.exit(main())
