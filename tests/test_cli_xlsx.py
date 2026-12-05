# -*- coding: utf-8 -*-
"""命令行（xlsx）行为测试：退出码、跳过语义、--no-merge、绝不覆盖、报告。"""

from __future__ import annotations

import io
import json
import os
import shutil
import tempfile
import unittest

import openpyxl

from pdf2word.cli.xlsx import build_parser, main
from pdf2word.infra.naming import reset_reservations

HEADER = ["序号", "单位名称", "负责人", "备注"]


def _register_font():
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.cidfonts import UnicodeCIDFont

    try:
        pdfmetrics.getFont("STSong-Light")
    except KeyError:
        pdfmetrics.registerFont(UnicodeCIDFont("STSong-Light"))


def _draw_table(c, x, top, data, col_w=110, row_h=26):
    rows, cols = len(data), max(len(r) for r in data)
    width = col_w * cols
    bottom = top - row_h * rows
    for i in range(rows + 1):
        y = top - i * row_h
        c.line(x, y, x + width, y)
    for j in range(cols + 1):
        c.line(x + j * col_w, top, x + j * col_w, bottom)
    c.setFont("STSong-Light", 9)
    for i, row in enumerate(data):
        for j, val in enumerate(row):
            if val:
                c.drawString(x + j * col_w + 4, top - (i + 1) * row_h + 7, str(val))
    return bottom


def _make_pdf(path, page_tables=None, text_only=False):
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfgen import canvas

    _register_font()
    _w, page_h = A4
    c = canvas.Canvas(path, pagesize=A4)
    if text_only:
        c.setFont("STSong-Light", 11)
        c.drawString(60, page_h - 80, "只有正文，没有表格。")
        c.showPage()
    else:
        for tables in page_tables or []:
            top = page_h - 60
            for data in tables:
                top = _draw_table(c, 45, top, data) - 24
            c.showPage()
    c.save()
    return path


def _rows(start, count):
    return [[f"{n:02d}", f"单位{n:02d}", "张三", ""] for n in range(start, start + count)]


class XlsxCliTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="pdf2word_cli_xlsx_")
        self.out = os.path.join(self.tmp, "out")
        os.makedirs(self.out)
        reset_reservations()

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def _pdf(self, name, page_tables=None, text_only=False):
        return _make_pdf(os.path.join(self.tmp, name), page_tables, text_only)

    def _run(self, argv):
        """跑 main()，把 stdout 抓回来。"""
        import sys

        buf = io.StringIO()
        old = sys.stdout
        sys.stdout = buf
        try:
            code = main(argv)
        finally:
            sys.stdout = old
        return code, buf.getvalue()

    def test_parser_has_no_merge(self):
        args = build_parser().parse_args(["a.pdf"])
        self.assertFalse(args.no_merge)
        args = build_parser().parse_args(["a.pdf", "--no-merge"])
        self.assertTrue(args.no_merge)

    def test_basic_export(self):
        pdf = self._pdf("one.pdf", [[[HEADER] + _rows(1, 3)]])
        code, out = self._run([pdf, "-o", self.out])
        self.assertEqual(code, 0)
        name = os.path.splitext(os.path.basename(pdf))[0] + ".xlsx"
        path = os.path.join(self.out, name)
        self.assertTrue(os.path.exists(path), out)
        self.assertIn("成功", out)
        self.assertEqual(len(openpyxl.load_workbook(path).sheetnames), 1)

    def test_no_table_returns_partial_and_says_skip(self):
        pdf = self._pdf("plain.pdf", text_only=True)
        code, out = self._run([pdf, "-o", self.out])
        self.assertEqual(code, 1)  # 有跳过 -> EXIT_PARTIAL
        self.assertIn("跳过", out)
        self.assertIn("没有识别到表格", out)
        self.assertEqual(
            [n for n in os.listdir(self.out) if n.endswith(".xlsx")], []
        )

    def test_no_merge_keeps_two_tables(self):
        """--no-merge 不并续表：两张表在工作表里各占一段（全文一张 Sheet）。"""
        pdf = self._pdf(
            "cross.pdf", [[[HEADER] + _rows(1, 3)], [[HEADER] + _rows(4, 2)]]
        )
        code, _ = self._run([pdf, "-o", self.out, "--no-merge"])
        self.assertEqual(code, 0)
        path = os.path.join(self.out, os.path.splitext(os.path.basename(pdf))[0] + ".xlsx")
        wb = openpyxl.load_workbook(path)
        self.assertEqual(len(wb.sheetnames), 1)
        ws = wb.worksheets[0]
        headers = sum(
            1 for r in range(1, ws.max_row + 1) if ws.cell(row=r, column=1).value == "序号"
        )
        self.assertEqual(headers, 2, "两张表的表头都该在（未合并）")

    def test_merge_is_default(self):
        pdf = self._pdf(
            "cross2.pdf", [[[HEADER] + _rows(1, 3)], [[HEADER] + _rows(4, 2)]]
        )
        code, out = self._run([pdf, "-o", self.out])
        self.assertEqual(code, 0)
        self.assertIn("合并 1 处续表", out)
        path = os.path.join(self.out, os.path.splitext(os.path.basename(pdf))[0] + ".xlsx")
        self.assertEqual(len(openpyxl.load_workbook(path).sheetnames), 1)

    def test_never_overwrites(self):
        pdf = self._pdf("dup.pdf", [[[HEADER] + _rows(1, 2)]])
        self._run([pdf, "-o", self.out])
        reset_reservations()
        code, _ = self._run([pdf, "-o", self.out])
        self.assertEqual(code, 0)
        names = sorted(n for n in os.listdir(self.out) if n.endswith(".xlsx"))
        self.assertEqual(names, ["dup(1).xlsx", "dup.xlsx"])

    def test_missing_input_returns_usage_error(self):
        code, out = self._run([os.path.join(self.tmp, "没有这个.pdf"), "-o", self.out])
        self.assertEqual(code, 2)
        self.assertIn("找不到路径", out)

    def test_report_json_written(self):
        pdf = self._pdf("rep.pdf", [[[HEADER] + _rows(1, 2)]])
        report = os.path.join(self.tmp, "r.json")
        code, _ = self._run([pdf, "-o", self.out, "--report", report])
        self.assertEqual(code, 0)
        with open(report, encoding="utf-8") as f:
            data = json.load(f)
        self.assertEqual(data["total"], 1)
        self.assertEqual(data["results"][0]["stats"]["tables"], 1)

    def test_batch_isolates_failure(self):
        """一个文件没表，不能影响同批其他文件。"""
        good = self._pdf("good.pdf", [[[HEADER] + _rows(1, 2)]])
        bad = self._pdf("bad.pdf", text_only=True)
        code, out = self._run([good, bad, "-o", self.out])
        self.assertEqual(code, 1)
        self.assertIn("成功", out)
        self.assertIn("跳过", out)
        self.assertTrue(os.path.exists(os.path.join(self.out, "good.xlsx")))


if __name__ == "__main__":
    unittest.main()
