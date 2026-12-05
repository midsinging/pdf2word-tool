# -*- coding: utf-8 -*-
"""xlsx 写出层测试：类型识别、表名合法性、样式与列宽。"""

from __future__ import annotations

import os
import tempfile
import unittest

import openpyxl

from pdf2word.core.xlsx_writer import (
    MAX_COL_WIDTH,
    MIN_COL_WIDTH,
    append_rows,
    coerce_value,
    display_width,
    finalize,
    new_workbook,
    sanitize_sheet_title,
    save,
    write_sheet,
)


class CoerceValueTest(unittest.TestCase):
    def test_plain_integer_becomes_number(self):
        self.assertEqual(coerce_value("42"), 42)
        self.assertIsInstance(coerce_value("42"), int)

    def test_leading_zero_kept_as_text(self):
        """"01" / "00123" 必须留在文本里，否则台账序号与区划代码会当场坏掉。"""
        for raw in ("01", "00123", "-01"):
            with self.subTest(raw=raw):
                self.assertEqual(coerce_value(raw), raw)

    def test_decimal_becomes_float(self):
        self.assertEqual(coerce_value("0.5"), 0.5)
        self.assertEqual(coerce_value("-12.75"), -12.75)

    def test_long_digits_stay_text(self):
        """18 位身份证号：Excel 只有 15 位有效数字，转数字会丢尾数。"""
        id_card = "130102199001011234"
        self.assertEqual(coerce_value(id_card), id_card)

    def test_dates_and_grouped_numbers_stay_text(self):
        for raw in ("2026-12-05", "1,234", "12 户", "A-01", "3.5万"):
            with self.subTest(raw=raw):
                self.assertEqual(coerce_value(raw), raw)

    def test_empty_and_newlines(self):
        self.assertIsNone(coerce_value(""))
        self.assertIsNone(coerce_value("   "))
        self.assertIsNone(coerce_value(None))
        self.assertEqual(coerce_value("第一行\n第二行"), "第一行 第二行")


class SheetTitleTest(unittest.TestCase):
    def test_illegal_chars_replaced(self):
        self.assertEqual(sanitize_sheet_title("第1页:表/1", set()), "第1页-表-1")

    def test_length_capped(self):
        title = sanitize_sheet_title("表" * 40, set())
        self.assertLessEqual(len(title), 31)

    def test_duplicate_gets_suffix(self):
        used = set()
        first = sanitize_sheet_title("表格", used)
        used.add(first.lower())
        second = sanitize_sheet_title("表格", used)
        used.add(second.lower())
        third = sanitize_sheet_title("表格", used)
        self.assertEqual((first, second, third), ("表格", "表格(2)", "表格(3)"))

    def test_duplicate_suffix_respects_length(self):
        used = set()
        used.add(("表" * 31).lower())
        title = sanitize_sheet_title("表" * 31, used)
        self.assertTrue(title.endswith("(2)"))
        self.assertLessEqual(len(title), 31)

    def test_empty_becomes_default(self):
        self.assertEqual(sanitize_sheet_title("   ", set()), "表格")


class DisplayWidthTest(unittest.TestCase):
    def test_cjk_counts_double(self):
        self.assertEqual(display_width("abc"), 3)
        self.assertEqual(display_width("表格"), 4)
        self.assertEqual(display_width("表1"), 3)


class WriteSheetTest(unittest.TestCase):
    ROWS = [
        ["序号", "单位名称", "备注"],
        ["01", "示例单位一", "已核"],
        ["02", "示例单位二", ""],
    ]

    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="pdf2word_xlsx_")
        self.wb = new_workbook()
        self.used = set()
        self.ws = write_sheet(self.wb, "第01页-表1", self.ROWS, used_titles=self.used)

    def tearDown(self):
        import shutil

        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_header_styled_and_frozen(self):
        self.assertTrue(self.ws["A1"].font.bold)
        self.assertFalse(self.ws["A2"].font.bold)
        self.assertEqual(self.ws.freeze_panes, "A2")

    def test_autofilter_covers_table(self):
        self.assertEqual(self.ws.auto_filter.ref, "A1:C3")

    def test_leading_zero_survives(self):
        self.assertEqual(self.ws["A2"].value, "01")
        self.assertEqual(self.ws["A2"].data_type, "s")

    def test_empty_cell_is_none(self):
        self.assertIsNone(self.ws["C3"].value)

    def test_column_width_within_bounds(self):
        ws = self.ws
        for letter in ("A", "B", "C"):
            width = ws.column_dimensions[letter].width
            self.assertGreaterEqual(width, MIN_COL_WIDTH)
            self.assertLessEqual(width, MAX_COL_WIDTH)

    def test_ragged_rows_padded(self):
        wb = new_workbook()
        ws = write_sheet(wb, "参差行", [["a", "b", "c"], ["d"], ["e", "f"]])
        self.assertEqual(ws.max_column, 3)

    def test_title_registered_as_used(self):
        self.assertIn("第01页-表1", self.used)

    def test_duplicate_title_gets_new_sheet(self):
        ws2 = write_sheet(self.wb, "第01页-表1", self.ROWS, used_titles=self.used)
        self.assertNotEqual(ws2.title, self.ws.title)

    def test_append_rows_extends_sheet(self):
        added = append_rows(self.ws, [["03", "示例单位三", "已核"]])
        self.assertEqual(added, 1)
        self.assertEqual(self.ws["A4"].value, "03")
        self.assertEqual(self.ws.max_row, 4)
        # 追加的行不能带表头样式
        self.assertFalse(self.ws["A4"].font.bold)

    def test_finalize_drops_default_sheet(self):
        finalize(self.wb)
        self.assertEqual(len(self.wb.worksheets), 1)
        self.assertEqual(self.wb.worksheets[0].title, "第01页-表1")

    def test_save_is_readable(self):
        finalize(self.wb)
        path = os.path.join(self.tmp, "out.xlsx")
        save(self.wb, path)
        loaded = openpyxl.load_workbook(path)
        self.assertEqual(loaded.worksheets[0]["B2"].value, "示例单位一")

    def test_equals_prefixed_text_stays_text(self):
        """以 = 开头的内容必须当文本存：否则 Excel 会把它当公式（#NAME? + 注入口子）。"""
        wb = new_workbook()
        ws = write_sheet(wb, "等号", [["公式", "说明"], ["=SUM(A1:A2)", "正常文本"]])
        finalize(wb)
        path = os.path.join(self.tmp, "eq.xlsx")
        save(wb, path)
        loaded = openpyxl.load_workbook(path).worksheets[0]
        self.assertEqual(loaded["A2"].value, "=SUM(A1:A2)")
        self.assertEqual(loaded["A2"].data_type, "s")


if __name__ == "__main__":
    unittest.main()
