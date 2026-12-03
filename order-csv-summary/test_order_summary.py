"""order_summary.py のテスト。

    python -m unittest -v test_order_summary.py

正しい答えは、samples/ のダミーデータから、スクリプトとは別に（AI＝Claude Code が）計算した数字を直接書いています
（ツールの計算結果を答えにはしていません）。

別に計算したときのメモ（キャンセルの1002、日付が読めない1006、金額が数字でない1007は除く）
- 2026-11：1001（A 1000×2 + B 1500×1、送料500）、1003（C 3000×1、送料800）、
           1005（B 1500×2 + C 3000×1、送料500）
           商品代 2000+1500+3000+3000+3000 = 12500 / 送料 500+800+500 = 1800 / 注文 3件 / 行 5行
- 2026-12：1004（A 1000×1、送料500）→ 商品代 1000 / 送料 500 / 注文 1件 / 行 1行
- 商品別：A(00123) 2+1=3個 3000円、B(00456) 1+2=3個 4500円、C(00789) 1+1=2個 6000円
"""

import os
import tempfile
import unittest

from openpyxl import load_workbook

import order_summary as osm

HERE = os.path.dirname(os.path.abspath(__file__))
SAMPLES = os.path.join(HERE, "samples")

CASES = [
    # (CSVファイル, 設定ファイル, 判別されるべき文字コード)
    ("base_orders_sjis.csv", "config_base.json", "cp932"),
    ("shopify_orders_utf8.csv", "config_shopify.json", "utf-8"),
    ("rakuten_like_orders_utf8bom.csv", "config_rakuten_like.json", "utf-8-sig"),
]

EXPECTED_MONTHLY = [
    {"month": "2026-11", "amount": 12500, "shipping": 1800, "orders": 3, "lines": 5},
    {"month": "2026-12", "amount": 1000, "shipping": 500, "orders": 1, "lines": 1},
]
EXPECTED_PRODUCTS = {
    "00123": ("商品A", 3, 3000),
    "00456": ("商品B", 3, 4500),
    "00789": ("商品C", 2, 6000),
}


class SampleFilesTest(unittest.TestCase):
    """3つの形式のダミーデータで、同じ答えになることを確かめる。"""

    def run_case(self, csv_name, config_name):
        tmp = tempfile.mkdtemp()
        out = os.path.join(tmp, "out.xlsx")
        result = osm.run(os.path.join(SAMPLES, csv_name), os.path.join(HERE, config_name), out)
        return result, out

    def test_encoding_detection(self):
        for csv_name, config_name, enc in CASES:
            with self.subTest(csv=csv_name):
                with open(os.path.join(SAMPLES, csv_name), "rb") as f:
                    self.assertEqual(osm.detect_encoding(f.read()), enc)

    def test_monthly(self):
        for csv_name, config_name, _ in CASES:
            with self.subTest(csv=csv_name):
                result, _ = self.run_case(csv_name, config_name)
                self.assertEqual(result["monthly"], EXPECTED_MONTHLY)

    def test_products(self):
        for csv_name, config_name, _ in CASES:
            with self.subTest(csv=csv_name):
                result, _ = self.run_case(csv_name, config_name)
                got = {p["code"]: (p["name"], p["quantity"], p["amount"]) for p in result["products"]}
                self.assertEqual(got, EXPECTED_PRODUCTS)

    def test_cancel_excluded(self):
        for csv_name, config_name, _ in CASES:
            with self.subTest(csv=csv_name):
                result, _ = self.run_case(csv_name, config_name)
                self.assertEqual(len(result["stats"]["cancelled_orders"]), 1)
                self.assertIn("1002", result["stats"]["cancelled_orders"][0])

    def test_review_rows(self):
        for csv_name, config_name, _ in CASES:
            with self.subTest(csv=csv_name):
                result, _ = self.run_case(csv_name, config_name)
                self.assertEqual(len(result["review"]), 2)
                self.assertEqual([r["line"] for r in result["review"]], [9, 10])
                self.assertIn("日付が読めない", result["review"][0]["reason"])
                self.assertIn("金額が数字でない", result["review"][1]["reason"])

    def test_excel_output(self):
        """できたExcelを読み直して、シート名・値・先頭の0を確かめる。"""
        for csv_name, config_name, _ in CASES:
            with self.subTest(csv=csv_name):
                _, out = self.run_case(csv_name, config_name)
                wb = load_workbook(out)
                self.assertEqual(wb.sheetnames, ["月別", "商品別", "確認が必要な行"])
                ws = wb["月別"]
                self.assertEqual([c.value for c in ws[1]], ["月", "商品代", "送料", "注文数", "行数"])
                self.assertEqual([c.value for c in ws[2]], ["2026-11", 12500, 1800, 3, 5])
                self.assertEqual([c.value for c in ws[3]], ["2026-12", 1000, 500, 1, 1])
                self.assertEqual(ws["B4"].value, "=SUM(B2:B3)")
                ws = wb["商品別"]
                self.assertEqual(ws["A2"].value, "00123")  # 先頭の0が残っている
                self.assertIsInstance(ws["A2"].value, str)
                self.assertEqual(wb["確認が必要な行"].max_row, 3)  # 見出し + 2行


class RulesTest(unittest.TestCase):
    """1つ1つの決まりを、小さなデータで確かめる。"""

    CONFIG = {
        "columns": {"order_id": "id", "order_datetime": "dt", "product_name": "name",
                    "product_code": "code", "unit_price": "price", "quantity": "qty",
                    "shipping": "ship", "status": "st"},
        "cancel_values": ["キャンセル"],
    }

    def row(self, id, dt, price="1000", qty="1", ship="", st="", code="A", name="x"):
        return {"id": id, "dt": dt, "price": price, "qty": qty, "ship": ship, "st": st,
                "code": code, "name": name}

    def test_shipping_repeated_or_blank(self):
        repeated = [self.row("1", "2026/11/01 10:00", ship="500"), self.row("1", "2026/11/01 10:00", ship="500")]
        blank = [self.row("1", "2026/11/01 10:00", ship="500"), self.row("1", "2026/11/01 10:00", ship="")]
        for rows in (repeated, blank):
            m = osm.summarize(rows, self.CONFIG)["monthly"]
            self.assertEqual(m[0]["shipping"], 500)
            self.assertEqual(m[0]["orders"], 1)
            self.assertEqual(m[0]["lines"], 2)

    def test_month_boundary(self):
        rows = [self.row("1", "2026/11/30 23:59"), self.row("2", "2026/12/01 00:00")]
        m = osm.summarize(rows, self.CONFIG)["monthly"]
        self.assertEqual([(x["month"], x["orders"]) for x in m], [("2026-11", 1), ("2026-12", 1)])

    def test_order_count_by_id(self):
        rows = [self.row("1", "2026/11/01 10:00"), self.row("1", "2026/11/01 10:00"),
                self.row("2", "2026/11/02 10:00")]
        m = osm.summarize(rows, self.CONFIG)["monthly"]
        self.assertEqual(m[0]["orders"], 2)
        self.assertEqual(m[0]["lines"], 3)

    def test_number_formats(self):
        rows = [self.row("1", "2026/11/01 10:00", price="1,200", qty="2", ship="¥500")]
        m = osm.summarize(rows, self.CONFIG)["monthly"]
        self.assertEqual((m[0]["amount"], m[0]["shipping"]), (2400, 500))

    def test_leading_zero_kept(self):
        rows = [self.row("1", "2026/11/01 10:00", code="00123")]
        p = osm.summarize(rows, self.CONFIG)["products"]
        self.assertEqual(p[0]["code"], "00123")

    def test_missing_column_error(self):
        with self.assertRaises(osm.ConfigError):
            osm.check_headers(self.CONFIG, ["id", "dt"])

    def test_encoding_from_bytes(self):
        text = "注文ID,商品名\n1,商品A\n"
        self.assertEqual(osm.detect_encoding(text.encode("utf-8")), "utf-8")
        self.assertEqual(osm.detect_encoding(b"\xef\xbb\xbf" + text.encode("utf-8")), "utf-8-sig")
        self.assertEqual(osm.detect_encoding(text.encode("cp932")), "cp932")


if __name__ == "__main__":
    unittest.main()
