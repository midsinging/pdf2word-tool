# -*- coding: utf-8 -*-
"""
拖放落点回归测试：松手的文件必须落进「当前页签」的列表。

背景 bug：拆分/转 Excel 页签上没精确落在虚线框的松手会冒泡到主窗口，
被当成转 Word 的文件加进隐藏页签的列表。
修法两层：页签整体 setAcceptDrops（页内哪里松手都算本页签的）+
主窗口兜底按当前页签路由（落在页签栏等窗口区域的也算本页签的）。

离屏运行（QT_QPA_PLATFORM=offscreen），不需要显示器。
"""

from __future__ import annotations

import os

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import unittest

from PySide6.QtCore import QMimeData, QPointF, Qt, QUrl
from PySide6.QtGui import QDropEvent
from PySide6.QtWidgets import QApplication

from pdf2word.gui.main_window import MainWindow

_app = None


def setUpModule():
    global _app
    _app = QApplication.instance() or QApplication([])


def _deliver(widget, path: str) -> None:
    """把一次松手投给指定控件。

    注意：PySide6 的 QApplication.sendEvent 不派发合成的 QDropEvent，
    这里直接走 widget.event()，与 Qt 原生拖放落到该控件时的分发路径一致。
    """
    mime = QMimeData()
    mime.setUrls([QUrl.fromLocalFile(path)])
    event = QDropEvent(
        QPointF(20, 20), Qt.DropAction.CopyAction, mime,
        Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier,
    )
    widget.event(event)


class DropRoutingTest(unittest.TestCase):
    def setUp(self):
        self.window = MainWindow()
        self.addCleanup(self.window.deleteLater)
        self.word = self.window.model
        self.split = self.window.split_page.model
        self.xlsx = self.window.xlsx_page.model

    def _assert_only(self, expect_model):
        for name, model in (("word", self.word), ("split", self.split), ("xlsx", self.xlsx)):
            want = 1 if model is expect_model else 0
            self.assertEqual(model.rowCount(), want, f"{name} 列表行数不对")

    def test_pages_accept_drops_anywhere(self):
        """根因回归：拆分/转 Excel 页签整体可拖入（以前只有虚线框和主窗口接文件）。"""
        self.assertTrue(self.window.drop_area.acceptDrops())
        self.assertTrue(self.window.split_page.acceptDrops())
        self.assertTrue(self.window.xlsx_page.acceptDrops())

    def test_drop_on_split_page_goes_to_split_list(self):
        _deliver(self.window.split_page, r"C:\drop\a.pdf")
        self._assert_only(self.split)

    def test_drop_on_xlsx_page_goes_to_xlsx_list(self):
        _deliver(self.window.xlsx_page, r"C:\drop\b.pdf")
        self._assert_only(self.xlsx)

    def test_drop_on_word_page_goes_to_word_list(self):
        _deliver(self.window, r"C:\drop\c.pdf")
        self._assert_only(self.word)

    def test_window_fallback_follows_current_tab(self):
        """冒泡到主窗口的松手（如落在页签栏）按当前页签路由，不再一律给转 Word。"""
        self.window.tabs.setCurrentIndex(1)
        _deliver(self.window, r"C:\drop\d.pdf")
        self._assert_only(self.split)

    def test_window_fallback_xlsx_tab(self):
        self.window.tabs.setCurrentIndex(2)
        _deliver(self.window, r"C:\drop\e.pdf")
        self._assert_only(self.xlsx)


if __name__ == "__main__":
    unittest.main()
