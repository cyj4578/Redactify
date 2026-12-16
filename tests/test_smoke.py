# -*- coding: utf-8 -*-
"""基础冒烟测试：使用仓库内假数据验证按 Sheet 勾选、掩码和同源。"""
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from openpyxl import load_workbook  # noqa: E402

import desensitize_generic as core  # noqa: E402


SAMPLE = ROOT / "sample_data" / "示例多Sheet.xlsx"


class DesensitizeFileModeTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.info = core.inspect_file(SAMPLE)
        cls.columns = {
            sheet["name"]: {c["header"]: c for c in sheet["columns"]}
            for sheet in cls.info["sheets"]
        }

    def default_selections(self):
        return {
            sheet["name"]: [
                c["index"] for c in sheet["columns"] if c["default_selected"]
            ]
            for sheet in self.info["sheets"]
        }

    def test_inspect_multisheet_defaults(self):
        self.assertEqual([s["name"] for s in self.info["sheets"]], ["订单", "优惠券"])
        order = self.columns["订单"]
        coupon = self.columns["优惠券"]

        self.assertTrue(order["手机号"]["default_selected"])
        self.assertTrue(order["身份证号"]["default_selected"])
        self.assertTrue(order["邮箱"]["default_selected"])
        self.assertTrue(order["用户姓名"]["default_selected"])
        self.assertFalse(order["订单邀请人"]["default_selected"])
        self.assertTrue(order["订单邀请人"]["employee"])
        self.assertTrue(coupon["客户姓名"]["default_selected"])
        self.assertTrue(coupon["客户卡号"]["default_selected"])

    def test_default_run_and_same_source(self):
        with tempfile.TemporaryDirectory() as td:
            result = core.run_file(SAMPLE, td, self.default_selections())
            wb = load_workbook(result["output"], data_only=True)

            ws = wb["订单"]
            rows = list(ws.iter_rows(values_only=True))
            header = list(rows[0])
            row = rows[1]

            def value(name):
                return row[header.index(name)]

            self.assertEqual(value("手机号"), "138****8001")
            self.assertEqual(value("身份证号"), "1101011990********")
            self.assertEqual(value("邮箱"), "zhan****@example.com")
            self.assertEqual(value("用户ID"), "[ID_1]")
            self.assertEqual(value("用户姓名"), "[姓名_1]")
            self.assertEqual(value("诊疗卡号"), "[就诊卡号_1]")
            self.assertEqual(value("订单邀请人"), "员工甲")

            coupon = wb["优惠券"]
            c_rows = list(coupon.iter_rows(values_only=True))
            c_header = list(c_rows[0])
            c_row = c_rows[1]
            self.assertEqual(c_row[c_header.index("客户姓名")], "[姓名_1]")
            self.assertEqual(c_row[c_header.index("客户卡号")], "[就诊卡号_1]")
            self.assertTrue((Path(td) / "示例多Sheet_脱敏_报告.json").exists())

    def test_manual_selection_respects_checkboxes(self):
        order = self.columns["订单"]
        coupon = self.columns["优惠券"]
        selections = {
            "订单": [order["手机号"]["index"]],
            "优惠券": [],
        }
        with tempfile.TemporaryDirectory() as td:
            result = core.run_file(SAMPLE, td, selections)
            wb = load_workbook(result["output"], data_only=True)

            ws = wb["订单"]
            rows = list(ws.iter_rows(values_only=True))
            header = list(rows[0])
            row = rows[1]

            def value(name):
                return row[header.index(name)]

            self.assertEqual(value("手机号"), "138****8001")
            self.assertEqual(value("用户姓名"), "张三")
            self.assertEqual(value("邮箱"), "zhangsan@example.com")
            self.assertEqual(value("订单邀请人"), "员工甲")

            coupon_ws = wb["优惠券"]
            c_row = next(coupon_ws.iter_rows(min_row=2, values_only=True))
            self.assertEqual(c_row[0], "张三")
            self.assertEqual(c_row[1], "900000001")

    def test_dry_run_writes_nothing(self):
        with tempfile.TemporaryDirectory() as td:
            out_dir = Path(td) / "not_created"
            core.run_file(SAMPLE, out_dir, self.default_selections(), dry_run=True)
            self.assertFalse(out_dir.exists())


if __name__ == "__main__":
    unittest.main()
