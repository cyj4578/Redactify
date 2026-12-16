# -*- coding: utf-8 -*-
"""V4 测试：银行卡、金融账号、物流字段、xls/xlsm/tsv。"""
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from openpyxl import Workbook, load_workbook  # noqa: E402

import desensitize_generic as core  # noqa: E402


SAMPLE_XLSX = ROOT / "sample_data" / "示例金融物流.xlsx"
SAMPLE_XLS = ROOT / "sample_data" / "示例金融物流.xls"


def default_selections(info):
    return {
        sheet["name"]: [
            column["index"] for column in sheet["columns"] if column["default_selected"]
        ]
        for sheet in info["sheets"]
    }


class DesensitizeV4Tests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.info = core.inspect_file(SAMPLE_XLSX)
        cls.columns = {
            sheet["name"]: {c["header"]: c for c in sheet["columns"]}
            for sheet in cls.info["sheets"]
        }

    def test_bank_card_luhn(self):
        self.assertTrue(core.is_bank_card_text("4111111111111111"))
        self.assertTrue(core.is_bank_card_text("4111 1111 1111 1111"))
        self.assertTrue(core.is_bank_card_text("5555555555554444"))
        self.assertTrue(core.is_bank_card_text("6200000000000005"))
        self.assertFalse(core.is_bank_card_text("110101199001011237"))
        self.assertFalse(core.is_bank_card_text("13800138001"))

    def test_financial_and_logistics_headers(self):
        logistics = self.columns["物流"]
        finance = self.columns["金融"]
        self.assertEqual(logistics["运单号"]["kind"], "物流单号")
        self.assertEqual(logistics["收件人"]["kind"], "姓名")
        self.assertEqual(logistics["收件电话"]["kind"], "手机号")
        self.assertEqual(logistics["车牌号"]["kind"], "车牌号")
        self.assertEqual(logistics["银行卡号"]["kind"], "银行卡")
        self.assertEqual(logistics["证券账号"]["kind"], "金融账号")
        self.assertEqual(logistics["司机电话"]["kind"], "手机号")
        self.assertEqual(logistics["开户名"]["kind"], "姓名")
        self.assertFalse(logistics["备注"]["default_selected"])

        for header in ("银行账号", "证券资金账号", "基金账号", "期货账号",
                       "支付宝账号", "微信支付账号", "支付账号", "账号"):
            self.assertEqual(finance[header]["kind"], "金融账号", header)
            self.assertTrue(finance[header]["default_selected"], header)

    def test_default_run_financial_logistics(self):
        with tempfile.TemporaryDirectory() as td:
            result = core.run_file(SAMPLE_XLSX, td, default_selections(self.info))
            wb = load_workbook(result["output"], data_only=True)
            logistics = list(wb["物流"].iter_rows(values_only=True))
            order_header = list(logistics[0])
            row = logistics[1]

            def value(name):
                return row[order_header.index(name)]

            self.assertEqual(value("运单号"), "[物流单号_1]")
            self.assertEqual(value("收件人"), "[姓名_1]")
            self.assertEqual(value("收件电话"), "138****8001")
            self.assertEqual(value("收件地址"), "[地址_1]")
            self.assertEqual(value("车牌号"), "[车牌号_1]")
            self.assertEqual(value("司机电话"), "137****7003")
            self.assertEqual(value("银行卡号"), "[银行卡_1]")
            self.assertEqual(value("证券账号"), "[金融账号_1]")
            self.assertEqual(value("开户名"), "[姓名_1]")
            self.assertEqual(value("备注"), "测试数据")

            finance = list(wb["金融"].iter_rows(values_only=True))
            finance_header = list(finance[0])
            first = finance[1]
            second = finance[2]

            def fvalue(row_, name):
                return row_[finance_header.index(name)]

            self.assertEqual(fvalue(first, "银行卡号"), "[银行卡_4]")
            # 4111... 在物流首行和金融第二行应拿到同一个 token
            self.assertEqual(fvalue(second, "银行卡号"), "[银行卡_1]")
            # alipay_demo@example.com 在物流的支付账号和金融的支付宝账号是同一个原值
            self.assertEqual(fvalue(first, "支付宝账号"), value("支付账号"))
            wb.close()

    def test_value_detected_bank_card_uses_same_token_with_or_without_separators(self):
        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / "bank.xlsx"
            wb = Workbook()
            ws = wb.active
            ws.title = "数据"
            ws.append(["原始值", "备注"])
            ws.append(["4111 1111 1111 1111", "a"])
            ws.append(["4111111111111111", "b"])
            wb.save(path)

            info = core.inspect_file(path)
            column = info["sheets"][0]["columns"][0]
            self.assertEqual(column["kind"], "银行卡")
            result = core.run_file(path, Path(td) / "out", {"数据": [1]})
            out = load_workbook(result["output"], data_only=True)
            rows = list(out.active.iter_rows(values_only=True))
            self.assertEqual(rows[1][0], "[银行卡_1]")
            self.assertEqual(rows[2][0], "[银行卡_1]")
            out.close()

    def test_xls_read_and_convert_to_xlsx(self):
        info = core.inspect_file(SAMPLE_XLS)
        self.assertEqual(info["format"], "xls")
        self.assertEqual([s["name"] for s in info["sheets"]], ["物流", "金融"])
        self.assertEqual(info["sheets"][0]["columns"][0]["kind"], "物流单号")

        with tempfile.TemporaryDirectory() as td:
            result = core.run_file(SAMPLE_XLS, td, default_selections(info))
            output = Path(result["output"])
            self.assertEqual(output.suffix, ".xlsx")
            self.assertTrue(output.exists())
            self.assertEqual(result["report"]["输入格式"], "xls")
            self.assertEqual(result["report"]["输出格式"], "xlsx")
            wb = load_workbook(output, data_only=True)
            rows = list(wb["物流"].iter_rows(values_only=True))
            header = list(rows[0])
            self.assertEqual(rows[1][header.index("银行卡号")], "[银行卡_1]")
            self.assertEqual(rows[1][header.index("收件电话")], "138****8001")
            self.assertEqual(rows[1][header.index("备注")], "测试数据")
            wb.close()

    def test_xlsm_kept_as_xlsm(self):
        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / "source.xlsm"
            wb = Workbook()
            ws = wb.active
            ws.title = "数据"
            ws.append(["银行卡号", "运单号"])
            ws.append(["4111111111111111", "SF0000000000001"])
            wb.save(path)

            info = core.inspect_file(path)
            self.assertEqual(info["format"], "xlsm")
            result = core.run_file(path, Path(td) / "out", {"数据": [1, 2]})
            self.assertEqual(Path(result["output"]).suffix, ".xlsm")
            out = load_workbook(result["output"], data_only=True)
            self.assertEqual(
                list(out["数据"].iter_rows(values_only=True))[1],
                ("[银行卡_1]", "[物流单号_1]"),
            )
            out.close()

    def test_tsv_roundtrip(self):
        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / "source.tsv"
            path.write_text(
                "银行卡号\t运单号\n4111111111111111\tSF0000000000001\n",
                encoding="utf-8",
            )
            info = core.inspect_file(path)
            self.assertEqual(info["format"], "tsv")
            self.assertEqual(info["sheets"][0]["name"], "TSV")
            result = core.run_file(path, Path(td) / "out", {"TSV": [1, 2]})
            output = Path(result["output"])
            self.assertEqual(output.suffix, ".tsv")
            self.assertEqual(
                output.read_text(encoding="utf-8-sig").splitlines(),
                ["银行卡号\t运单号", "[银行卡_1]\t[物流单号_1]"],
            )


if __name__ == "__main__":
    unittest.main()
