# -*- coding: utf-8 -*-
"""
「PDF 转 Excel」界面测试：真起 QThread 跑导出，验页签、列表状态、输出文件、失败隔离。

离屏运行（QT_QPA_PLATFORM=offscreen），不需要显示器。
"""

from __future__ import annotations

import os

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import shutil
import tempfile
import unittest
from unittest import mock

import openpyxl
from PySide6.QtCore import QEventLoop, QThread, QTimer
from PySide6.QtWidgets import QApplication, QMessageBox

from pdf2word.gui.models import (
    STATUS_OK,
    STATUS_SKIPPED,
    TaskTableModel,
)
from pdf2word.gui.xlsx_worker import XlsxWorker
from pdf2word.infra.report import STATUS_OK as R_OK

HEADER = ["序号", "单位名称", "负责人", "备注"]

_app = None


def setUpModule():
    global _app
    _app = QApplication.instance() or QApplication([])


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
        c.line(x, top - i * row_h, x + width, top - i * row_h)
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
    _w, h = A4
    c = canvas.Canvas(path, pagesize=A4)
    if text_only:
        c.setFont("STSong-Light", 11)
        c.drawString(60, h - 80, "只有正文，没有表格。")
        c.showPage()
    else:
        for tables in page_tables or []:
            top = h - 60
            for data in tables:
                top = _draw_table(c, 45, top, data) - 24
            c.showPage()
    c.save()
    return path


def _rows(start, count):
    return [[f"{n:02d}", f"单位{n:02d}", "张三", ""] for n in range(start, start + count)]


class XlsxWorkerTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="pdf2word_gui_xlsx_")
        self.out = os.path.join(self.tmp, "out")
        os.makedirs(self.out, exist_ok=True)

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def run_worker(self, paths, merge=True, timeout_ms=120000):
        rows = list(range(len(paths)))
        worker = XlsxWorker(rows=rows, paths=paths, out_dir=self.out, merge=merge)
        thread = QThread()
        worker.moveToThread(thread)

        holder = {}
        loop = QEventLoop()

        def on_finished(report):
            holder["report"] = report
            loop.quit()

        worker.batchFinished.connect(on_finished)
        thread.started.connect(worker.run)
        thread.start()

        guard = QTimer()
        guard.setSingleShot(True)
        guard.timeout.connect(loop.quit)
        guard.start(timeout_ms)
        loop.exec()

        worker.cancel()
        worker.abort_password_prompt()
        thread.quit()
        thread.wait(10000)
        self.assertIn("report", holder, msg="批处理超时未完成")
        return holder["report"]

    def test_worker_writes_xlsx(self):
        p = _make_pdf(os.path.join(self.tmp, "t.pdf"), [[[HEADER] + _rows(1, 3)]])
        report = self.run_worker([p])
        self.assertEqual(report.ok_count, 1, msg=report.results[0].message)
        out = report.results[0].output
        self.assertTrue(out.endswith(".xlsx"))
        self.assertTrue(os.path.exists(out))
        self.assertEqual(len(openpyxl.load_workbook(out).sheetnames), 1)
        self.assertEqual(report.results[0].stats["tables"], 1)

    def test_merge_switch_passed_through(self):
        p = _make_pdf(
            os.path.join(self.tmp, "c.pdf"),
            [[[HEADER] + _rows(1, 3)], [[HEADER] + _rows(4, 2)]],
        )
        merged = self.run_worker([p], merge=True)
        self.assertEqual(merged.results[0].stats["tables"], 1)
        split = self.run_worker([p], merge=False)
        self.assertEqual(split.results[0].stats["tables"], 2)

    def test_no_table_is_skipped_not_failed(self):
        p = _make_pdf(os.path.join(self.tmp, "plain.pdf"), text_only=True)
        report = self.run_worker([p])
        self.assertEqual(report.skipped_count, 1)
        self.assertEqual(report.failed_count, 0)
        self.assertEqual(report.results[0].error_code, "no_table")

    def test_batch_isolates_failure(self):
        good = _make_pdf(os.path.join(self.tmp, "g.pdf"), [[[HEADER] + _rows(1, 2)]])
        bad = _make_pdf(os.path.join(self.tmp, "b.pdf"), text_only=True)
        report = self.run_worker([bad, good])
        self.assertEqual(report.total, 2)
        self.assertEqual(report.ok_count, 1)
        self.assertEqual(report.skipped_count, 1)

    def test_verb_in_messages(self):
        """文案用"导出"，不能串成"转换" —— 用户看到的是自己在干什么。"""
        p = _make_pdf(os.path.join(self.tmp, "v.pdf"), [[[HEADER] + _rows(1, 2)]])
        report = self.run_worker([p])
        self.assertIn("导出", report.results[0].message)


class XlsxPageTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="pdf2word_gui_page_")
        self.out = os.path.join(self.tmp, "out")
        os.makedirs(self.out, exist_ok=True)
        from pdf2word.gui.xlsx_page import XlsxPage

        self.page = XlsxPage()

    def tearDown(self):
        self.page.shutdown()
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_default_merge_checked(self):
        self.assertTrue(self.page.chk_merge.isChecked())

    def test_add_and_export(self):
        p = _make_pdf(os.path.join(self.tmp, "t.pdf"), [[[HEADER] + _rows(1, 2)]])
        self.page.chk_same_dir.setChecked(False)
        self.page.edit_out.setText(self.out)
        self.page._on_dropped([p])
        self.assertEqual(self.page.model.rowCount(), 1)
        self.assertTrue(self.page.btn_start.isEnabled())

        # 完成时会弹"导出完成"汇总框，离屏环境下 exec() 会永久阻塞。
        # 这里把 exec 换成直接返回，只验状态与产物，不验弹窗。
        with mock.patch.object(QMessageBox, "exec", lambda self: 0):
            self.page._on_start()
            loop = QEventLoop()
            guard = QTimer()
            guard.setSingleShot(True)
            guard.timeout.connect(loop.quit)
            guard.start(120000)

            poll = QTimer()
            poll.setInterval(50)
            poll.timeout.connect(lambda: None if self.page._running else loop.quit())
            poll.start()
            loop.exec()
            poll.stop()

        self.assertFalse(self.page._running, msg="批处理超时未完成")
        self.assertEqual(self.page.model.item_at(0).status, STATUS_OK)
        self.assertTrue(os.path.exists(os.path.join(self.out, "t.xlsx")))

    def test_model_note_shows_table_count(self):
        from pdf2word.infra.report import TaskResult

        m = TaskTableModel(None, verb="导出")
        m.add_paths([os.path.join(self.tmp, "x.pdf")])
        m.mark_result(
            0,
            TaskResult(
                source=os.path.join(self.tmp, "x.pdf"),
                status=R_OK,
                message="导出 2 张表",
                stats={"pages": 3, "tables": 2},
                hints={"level": "none"},
            ),
        )
        self.assertIn("2 张表", m.item_at(0).note)


if __name__ == "__main__":
    unittest.main()
