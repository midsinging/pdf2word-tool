# -*- coding: utf-8 -*-
"""
文本清洗层测试。

这层是为一个实测到的真 bug 加的：PDF 文本里的 C0 控制字符（\x00、\x0b、\x0c…）
会让 python-docx 与 openpyxl 双双抛异常，整份文件转不出来，而用户看到的是
"文件可能已损坏"。测试必须钉住三件事：
  1. 清洗函数本身按字符集清，不依赖 strip（strip 只清首尾）；
  2. 两条写盘路径都真的写得出来；
  3. 清洗后内容不丢字（换成分隔用的空格，不是删掉）。
"""

import os
import tempfile
import unittest

import openpyxl
from docx import Document

from pdf2word.core.docx_writer import new_document, write_paragraph, write_table, write_table_title
from pdf2word.core.xlsx_writer import finalize, new_workbook, save, write_sheet
from pdf2word.infra.textsafe import clean_text, has_illegal

ILLEGAL_CHARS = ["\x00", "\x01", "\x08", "\x0b", "\x0c", "\x0e", "\x1f", "\x7f"]


class TestCleanText(unittest.TestCase):
    def test_middle_position_is_cleaned(self):
        """关键回归点：字符在中间时 strip 清不到，必须靠字符集清洗。"""
        for ch in ILLEGAL_CHARS:
            with self.subTest(ch=hex(ord(ch))):
                got = clean_text("中" + ch + "间")
                self.assertEqual(got, "中 间")
                self.assertFalse(has_illegal(got))

    def test_leading_and_trailing_cleaned(self):
        for ch in ILLEGAL_CHARS:
            with self.subTest(ch=hex(ord(ch))):
                self.assertFalse(has_illegal(clean_text(ch + "正文" + ch)))

    def test_none_passthrough(self):
        self.assertIsNone(clean_text(None))

    def test_normal_text_untouched(self):
        for text in ["正常文本", "带、标点。", "ABC-123", "制表\t符", "换行\n符"]:
            with self.subTest(text=text):
                self.assertEqual(clean_text(text), text)

    def test_replaced_with_space_not_deleted(self):
        """\x0b 原本是软换行，删掉会把"甲""乙"粘成一个词，所以换空格。"""
        self.assertEqual(clean_text("甲\x0b乙"), "甲 乙")
        self.assertEqual(len(clean_text("甲\x0b乙")), 3)

    def test_has_illegal(self):
        self.assertTrue(has_illegal("中\x00间"))
        self.assertFalse(has_illegal("正常"))
        self.assertFalse(has_illegal(""))
        self.assertFalse(has_illegal(None))


class TestXlsxAcceptsCleaned(unittest.TestCase):
    def test_write_sheet_with_illegal_chars(self):
        """原先这里会抛 IllegalCharacterError，整份 xlsx 写不出来。"""
        wb = new_workbook()
        rows = [["表头", "内容"]]
        for i, ch in enumerate(ILLEGAL_CHARS):
            rows.append([f"行{i}", f"中{ch}间"])
        write_sheet(wb, "t", rows)
        finalize(wb)

        path = os.path.join(tempfile.mkdtemp(), "ctrl.xlsx")
        save(wb, path)  # 不抛异常即通过

        ws = openpyxl.load_workbook(path).active
        self.assertEqual(ws.max_row, len(rows))
        for i in range(1, len(rows)):
            cell = ws.cell(row=i + 1, column=2).value
            self.assertEqual(cell, "中 间", f"第 {i} 行清洗结果不对")


class TestDocxAcceptsCleaned(unittest.TestCase):
    def _stats(self):
        return {
            "paragraphs": 0,
            "chars": 0,
            "merged_lines": 0,
            "tables": 0,
            "table_cells": 0,
            "table_titles_recovered": 0,
        }

    def test_paragraph_table_title_with_illegal_chars(self):
        """原先这里会抛 ValueError: All strings must be XML compatible。"""
        doc = new_document()
        st = self._stats()
        for ch in ILLEGAL_CHARS:
            para = {
                "text": f"正文{ch}内容",
                "size": 10.5,
                "align": "left",
                "x0": 0,
                "line_count": 1,
            }
            write_paragraph(doc, para, st, 595)
            write_table(doc, [["表头", "值"], [f"甲{ch}乙", "1"]], st)
            write_table_title(doc, f"标题{ch}文字", st)

        path = os.path.join(tempfile.mkdtemp(), "ctrl.docx")
        doc.save(path)  # 不抛异常即通过

        loaded = Document(path)
        all_text = "\n".join(p.text for p in loaded.paragraphs)
        for ch in ILLEGAL_CHARS:
            self.assertNotIn(ch, all_text)
        self.assertIn("正文 内容", all_text)


class TestRequirementsHasOpenpyxl(unittest.TestCase):
    """requirements.txt 漏了 openpyxl 会让整个界面起不来（导入链全是顶层导入）。"""

    def test_requirements_lists_openpyxl(self):
        root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        path = os.path.join(root, "requirements.txt")
        with open(path, encoding="utf-8") as fh:
            content = fh.read()
        self.assertIn("openpyxl", content)


if __name__ == "__main__":
    unittest.main()
