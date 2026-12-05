# -*- coding: utf-8 -*-
"""
界面绘制测试：直接调用委托的 paint()，确保不会抛异常。

为什么单独测：Qt 在 C++ 绘制循环里调用 Python 覆写方法时，异常不会向外抛，
只打印到 stderr。也就是说委托写错了，界面看起来"能跑"，但进度条根本不显示。
直接用 Python 调用 paint() 才能让异常浮出来。
"""

from __future__ import annotations

import os

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import unittest

from PySide6.QtCore import QRect, Qt
from PySide6.QtGui import QPainter, QPixmap
from PySide6.QtWidgets import QApplication, QStyleOptionViewItem

from pdf2word.gui.main_window import MainWindow, ProgressBarDelegate
from pdf2word.gui.models import (
    COL_PROGRESS,
    STATUS_CANCELLED,
    STATUS_FAILED,
    STATUS_OK,
    STATUS_PENDING,
    STATUS_RUNNING,
    STATUS_SKIPPED,
)
from pdf2word.infra.report import TaskResult

_app = None


def setUpModule():
    global _app
    _app = QApplication.instance() or QApplication([])


class DelegatePaintTest(unittest.TestCase):
    def setUp(self):
        self.window = MainWindow()
        self.model = self.window.model
        self.delegate = ProgressBarDelegate(self.window.table)
        self.model.add_paths([r"C:\a.pdf", r"C:\b.pdf", r"C:\c.pdf", r"C:\d.pdf"])

    def _paint_row(self, row: int) -> None:
        index = self.model.index(row, COL_PROGRESS)
        option = QStyleOptionViewItem()
        option.rect = QRect(0, 0, 150, 26)
        pixmap = QPixmap(150, 26)
        painter = QPainter(pixmap)
        try:
            # 任何参数或类型错误都会在这里抛出
            self.delegate.paint(painter, option, index)
        finally:
            painter.end()

    def test_paint_all_statuses(self):
        cases = [
            (0, STATUS_PENDING, None),
            (1, STATUS_RUNNING, None),
            (2, STATUS_OK, {"level": "ok"}),
            (3, STATUS_FAILED, None),
        ]
        for row, status, hints in cases:
            item = self.model.item_at(row)
            item.status = status
            if status == STATUS_RUNNING:
                item.progress_cur, item.progress_total = 3, 10
            if hints:
                item.hints = hints
            with self.subTest(status=status):
                self._paint_row(row)

    def test_paint_skipped_and_cancelled(self):
        self.model.item_at(0).status = STATUS_SKIPPED
        self.model.item_at(1).status = STATUS_CANCELLED
        self._paint_row(0)
        self._paint_row(1)

    def test_paint_zero_progress(self):
        item = self.model.item_at(0)
        item.status = STATUS_RUNNING
        item.progress_cur, item.progress_total = 0, 0
        self._paint_row(0)

    def test_paint_full_progress(self):
        item = self.model.item_at(0)
        item.status = STATUS_RUNNING
        item.progress_cur, item.progress_total = 10, 10
        self._paint_row(0)

    def test_table_view_renders_without_error(self):
        """让真实的 QTableView 走一遍完整绘制路径。"""
        self.window.show()
        for _ in range(20):
            _app.processEvents()
        # 逐行设置不同状态后强制重绘
        self.model.mark_running(0)
        self.model.mark_progress(0, 5, 10)
        self.model.mark_result(1, TaskResult(source=r"C:\b.pdf", status=STATUS_OK))
        self.model.mark_result(2, TaskResult(source=r"C:\c.pdf", status=STATUS_FAILED, message="x"))
        self.model.mark_result(3, TaskResult(source=r"C:\d.pdf", status=STATUS_SKIPPED, message="y"))
        for _ in range(20):
            _app.processEvents()
        self.window.close()


class RedMarkingTest(unittest.TestCase):
    def test_failed_and_skipped_are_red(self):
        # 必须持有窗口引用：MainWindow() 是临时对象时会被回收，
        # 它的子模型（model）随之被 C++ 侧销毁，后续调用会报
        # "Internal C++ object already deleted"。
        window = MainWindow()
        self.addCleanup(window.deleteLater)
        m = window.model
        m.add_paths([r"C:\a.pdf", r"C:\b.pdf", r"C:\c.pdf"])
        m.mark_result(0, TaskResult(source=r"C:\a.pdf", status=STATUS_FAILED, message="坏了"))
        m.mark_result(1, TaskResult(source=r"C:\b.pdf", status=STATUS_SKIPPED, message="超限"))
        m.mark_result(2, TaskResult(source=r"C:\c.pdf", status=STATUS_OK))

        def color(row):
            brush = m.data(m.index(row, 1), Qt.ForegroundRole)
            return brush.color().name() if brush else None

        self.assertEqual(color(0), "#c62828")
        self.assertEqual(color(1), "#c62828")
        self.assertEqual(color(2), "#2e7d32")


if __name__ == "__main__":
    unittest.main()
