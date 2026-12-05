# -*- coding: utf-8 -*-
"""
拆分页签测试：页签结构、状态文案、真实拆分、取消清理、密码路径。

离屏运行（QT_QPA_PLATFORM=offscreen），不需要显示器。
所有会弹模态框的地方都打掉 —— 离屏下 exec() 会一直等下去。
"""

from __future__ import annotations

import os

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import shutil
import tempfile
import unittest

from PySide6.QtCore import QEventLoop, QThread, QTimer
from PySide6.QtWidgets import QApplication

from pdf2word.gui.models import STATUS_CANCELLED, STATUS_OK, STATUS_PENDING, TaskTableModel
from pdf2word.gui.main_window import MainWindow
from pdf2word.gui.split_page import SplitPage
from pdf2word.gui.split_worker import SplitWorker
from pdf2word.infra.naming import reset_reservations

PASSWORD = "secret123"

_app = None


def setUpModule():
    global _app
    _app = QApplication.instance() or QApplication([])


def _make_pdf(path, pages=11, encrypt=None):
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfgen import canvas

    c = canvas.Canvas(path, pagesize=A4)
    if encrypt:
        c.setEncrypt(encrypt)
    for n in range(1, pages + 1):
        c.drawString(72, 750, f"page {n}")
        c.showPage()
    c.save()
    return path


class PageStructureTest(unittest.TestCase):
    def setUp(self):
        self.window = MainWindow()
        self.addCleanup(self.window.deleteLater)
        self.page = self.window.split_page

    def test_three_tabs(self):
        """三个功能各占一个页签：转 Word / 拆分 / 转 Excel。"""
        self.assertEqual(self.window.tabs.count(), 3)
        self.assertEqual(self.window.tabs.tabText(0), "PDF 转 Word")
        self.assertEqual(self.window.tabs.tabText(1), "PDF 拆分")
        self.assertEqual(self.window.tabs.tabText(2), "PDF 转 Excel")

    def test_tabs_have_independent_models(self):
        self.assertIsNot(self.window.model, self.page.model)
        self.window.model.add_paths([r"C:\a.pdf"])
        self.assertEqual(self.page.model.rowCount(), 0)
        self.assertEqual(self.window.xlsx_page.model.rowCount(), 0)

    def test_mode_switch_changes_stack(self):
        self.assertEqual(self.page.stack.currentIndex(), 0)
        self.page.cmb_mode.setCurrentIndex(1)
        self.assertEqual(self.page.stack.currentIndex(), 1)
        self.assertIn("固定页数", self.page.lbl_rule_hint.text())
        self.page.cmb_mode.setCurrentIndex(2)
        self.assertIn("余数", self.page.lbl_rule_hint.text())

    def test_status_labels_are_split_specific(self):
        self.page.model.add_paths([r"C:\a.pdf"])
        self.assertEqual(
            self.page.model.data(self.page.model.index(0, 1)), "待拆分"
        )
        self.page.model.mark_running(0)
        self.assertEqual(self.page.model.data(self.page.model.index(0, 1)), "拆分中")
        self.assertIn("正在拆分", self.page.model.data(self.page.model.index(0, 3)))

    def test_buttons_follow_pending_state(self):
        self.assertFalse(self.page.btn_start.isEnabled())
        self.page.model.add_paths([r"C:\a.pdf"])
        self.page._update_buttons()
        self.assertTrue(self.page.btn_start.isEnabled())
        self.assertFalse(self.page.btn_cancel.isEnabled())


class RuleValidationTest(unittest.TestCase):
    def setUp(self):
        self.page = SplitPage()
        self.addCleanup(self.page.deleteLater)
        self.warned = []
        # 模态框在离屏下会卡住测试，直接替换掉
        from pdf2word.gui import split_page as module

        self._orig_warning = module.QMessageBox.warning
        module.QMessageBox.warning = staticmethod(
            lambda parent, title, text: self.warned.append(text)
        )
        self.addCleanup(setattr, module.QMessageBox, "warning", self._orig_warning)

    def test_good_spec_passes(self):
        self.page.edit_ranges.setText("1-3,5")
        self.assertTrue(self.page._validate_rule())

    def test_bad_spec_is_blocked(self):
        self.page.edit_ranges.setText("abc")
        self.assertFalse(self.page._validate_rule())
        self.assertIn("看不懂", self.warned[0])

    def test_empty_spec_is_blocked(self):
        self.page.edit_ranges.setText("")
        self.assertFalse(self.page._validate_rule())

    def test_non_range_mode_skips_text_validation(self):
        self.page.cmb_mode.setCurrentIndex(1)
        self.assertTrue(self.page._validate_rule())


class SplitWorkerTest(unittest.TestCase):
    def setUp(self):
        reset_reservations()
        self.tmp = tempfile.mkdtemp(prefix="pdf2word_gui_split_")
        self.out = os.path.join(self.tmp, "out")
        self.pdfs = []

    def tearDown(self):
        reset_reservations()
        shutil.rmtree(self.tmp, ignore_errors=True)

    def run_worker(self, worker, password_answer=None, on_progress=None, timeout_ms=60000):
        thread = QThread()
        worker.moveToThread(thread)
        holder = {}
        loop = QEventLoop()

        worker.batchFinished.connect(
            lambda r: (holder.__setitem__("report", r), loop.quit())
        )
        if password_answer is not None:
            worker.needPassword.connect(
                lambda row, path, attempt: worker.provide_password(password_answer)
            )
        if on_progress:
            worker.taskProgress.connect(on_progress)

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

    def test_split_by_ranges(self):
        p = _make_pdf(os.path.join(self.tmp, "样本.pdf"), pages=11)
        worker = SplitWorker(
            rows=[0], paths=[p], out_dir=self.out, mode="ranges", spec="1-3,5"
        )
        report = self.run_worker(worker)
        self.assertEqual(report.ok_count, 1, msg=report.results[0].message)
        self.assertEqual(report.results[0].stats["parts"], 2)
        self.assertEqual(
            sorted(os.listdir(self.out)), ["样本_第01-03页.pdf", "样本_第05页.pdf"]
        )

    def test_progress_counts_parts(self):
        p = _make_pdf(os.path.join(self.tmp, "样本.pdf"), pages=6)
        seen = []
        worker = SplitWorker(
            rows=[0], paths=[p], out_dir=self.out, mode="every", every=2
        )
        self.run_worker(worker, on_progress=lambda row, cur, total: seen.append((cur, total)))
        self.assertEqual([c for c, _t in seen], [1, 2, 3])
        self.assertEqual({t for _c, t in seen}, {3})

    def test_same_rule_for_multiple_files_uses_own_page_count(self):
        a = _make_pdf(os.path.join(self.tmp, "a.pdf"), pages=4)
        b = _make_pdf(os.path.join(self.tmp, "b.pdf"), pages=9)
        worker = SplitWorker(
            rows=[0, 1], paths=[a, b], out_dir=self.out, mode="parts", parts=2
        )
        report = self.run_worker(worker)
        self.assertEqual(report.ok_count, 2)
        self.assertEqual([r.stats["parts"] for r in report.results], [2, 2])
        self.assertEqual(len(os.listdir(self.out)), 4)

    def test_bad_rule_per_file_is_reported_not_crashing(self):
        p = _make_pdf(os.path.join(self.tmp, "样本.pdf"), pages=3)
        worker = SplitWorker(
            rows=[0], paths=[p], out_dir=self.out, mode="ranges", spec="5-8"
        )
        report = self.run_worker(worker)
        self.assertEqual(report.failed_count, 1)
        self.assertEqual(report.results[0].error_code, "bad_page_spec")
        self.assertFalse(os.path.exists(self.out))

    def test_encrypted_with_password(self):
        p = _make_pdf(os.path.join(self.tmp, "enc.pdf"), pages=4, encrypt=PASSWORD)
        worker = SplitWorker(
            rows=[0], paths=[p], out_dir=self.out, mode="ranges", spec="1-2"
        )
        report = self.run_worker(worker, password_answer=PASSWORD)
        self.assertEqual(report.ok_count, 1, msg=report.results[0].message)
        self.assertTrue(os.path.exists(os.path.join(self.out, "enc_第01-02页.pdf")))

    def test_cancel_leaves_no_partial_output(self):
        p = _make_pdf(os.path.join(self.tmp, "样本.pdf"), pages=8)

        worker = SplitWorker(
            rows=[0], paths=[p], out_dir=self.out, mode="every", every=1
        )
        state = {"cancelled": False}

        def on_progress(row, cur, total):
            if not state["cancelled"]:
                state["cancelled"] = True
                worker.cancel()

        report = self.run_worker(worker, on_progress=on_progress)
        self.assertEqual(report.results[0].status, STATUS_CANCELLED)
        leftovers = [f for f in os.listdir(self.out)] if os.path.isdir(self.out) else []
        self.assertEqual(leftovers, [], msg=f"取消后留下了文件：{leftovers}")


class PageFlowTest(unittest.TestCase):
    """从页签点"开始拆分"到汇总，走完整路径（模态框打掉）。"""

    def setUp(self):
        reset_reservations()
        self.tmp = tempfile.mkdtemp(prefix="pdf2word_page_flow_")
        self.out = os.path.join(self.tmp, "out")
        os.makedirs(self.out)
        self.page = SplitPage()
        self.addCleanup(self.page.deleteLater)
        self.page._show_summary = lambda report: None
        self.page._notify = lambda text: None
        self.page.chk_same_dir.setChecked(False)
        self.page.edit_out.setText(self.out)

    def tearDown(self):
        self.page.shutdown()
        reset_reservations()
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_start_to_finish(self):
        p = _make_pdf(os.path.join(self.tmp, "报告.pdf"), pages=11)
        self.page.model.add_paths([p])
        self.page.edit_ranges.setText("1-3,4-6,7-11")
        self.page._update_buttons()
        self.assertTrue(self.page.btn_start.isEnabled())

        busy = []
        self.page.busyChanged.connect(busy.append)

        loop = QEventLoop()
        self.page.busyChanged.connect(lambda b: loop.quit() if not b else None)

        self.page._on_start()
        self.assertTrue(self.page._running)
        self.assertFalse(self.page.cmb_mode.isEnabled())

        guard = QTimer()
        guard.setSingleShot(True)
        guard.timeout.connect(loop.quit)
        guard.start(60000)
        loop.exec()

        self.assertEqual(busy, [True, False])
        self.assertFalse(self.page._running)
        self.assertTrue(self.page.cmb_mode.isEnabled())
        self.assertEqual(sorted(os.listdir(self.out)), [
            "报告_第01-03页.pdf",
            "报告_第04-06页.pdf",
            "报告_第07-11页.pdf",
        ])
        item = self.page.model.item_at(0)
        self.assertEqual(item.status, STATUS_OK)
        self.assertEqual(item.parts, 3)
        self.assertIn("拆出 3 份", item.note)

    def test_empty_list_does_not_start(self):
        self.page._on_start()
        self.assertFalse(self.page._running)


class ModelVerbTest(unittest.TestCase):
    def test_default_verb_is_conversion(self):
        m = TaskTableModel()
        m.add_paths([r"C:\a.pdf"])
        m.mark_running(0)
        self.assertIn("正在转换", m.data(m.index(0, 3)))

    def test_split_verb_does_not_leak_into_convert_model(self):
        m = TaskTableModel(verb="拆分", status_labels={STATUS_PENDING: "待拆分"})
        m.add_paths([r"C:\a.pdf"])
        self.assertEqual(m.data(m.index(0, 1)), "待拆分")
        self.assertEqual(m.item_at(0).verb, "拆分")


if __name__ == "__main__":
    unittest.main()
