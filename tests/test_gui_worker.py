# -*- coding: utf-8 -*-
"""
界面工作线程测试：真起 QThread、真跑转换，验证暂停、取消、密码、失败隔离。

离屏运行（QT_QPA_PLATFORM=offscreen），不需要显示器。
"""

from __future__ import annotations

import os

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import shutil
import tempfile
import unittest

from PySide6.QtCore import QEventLoop, QThread, QTimer
from PySide6.QtWidgets import QApplication

from pdf2word.gui.models import (
    STATUS_CANCELLED,
    STATUS_FAILED,
    STATUS_OK,
    STATUS_SKIPPED,
    TaskTableModel,
)
from pdf2word.gui.worker import ConversionWorker
from pdf2word.infra.report import STATUS_OK as R_OK

PASSWORD = "secret123"

_app = None


def setUpModule():
    global _app
    _app = QApplication.instance() or QApplication([])


def _make_pdf(path, pages=2, text="测试正文内容", encrypt=None, as_image=False):
    """造一个测试 PDF。as_image=True 时每页只放图片，模拟扫描件。"""
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.utils import ImageReader
    from reportlab.pdfgen import canvas

    c = canvas.Canvas(path, pagesize=A4)
    if encrypt:
        c.setEncrypt(encrypt)

    img_reader = None
    if as_image:
        from PIL import Image, ImageDraw

        img = Image.new("RGB", (900, 1200), "white")
        d = ImageDraw.Draw(img)
        for i in range(24):
            d.text((60, 60 + i * 44), f"扫描件测试文字第 {i + 1} 行内容示例", fill="black")
        tmp_png = path + ".png"
        img.save(tmp_png)
        img_reader = ImageReader(tmp_png)

    for i in range(pages):
        if as_image:
            c.drawImage(img_reader, 40, 100, width=515, height=690)
        else:
            c.drawString(72, 750, f"{text} 第 {i + 1} 页")
        c.showPage()
    c.save()

    if as_image and os.path.exists(path + ".png"):
        os.remove(path + ".png")
    return path


class WorkerTestBase(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="pdf2word_gui_")
        self.out = os.path.join(self.tmp, "out")
        os.makedirs(self.out, exist_ok=True)

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def run_worker(self, paths, password_answer=None, on_progress=None, timeout_ms=120000):
        """起线程跑一批，返回 BatchReport。"""
        rows = list(range(len(paths)))
        worker = ConversionWorker(rows=rows, paths=paths, out_dir=self.out)
        thread = QThread()
        worker.moveToThread(thread)

        holder = {}
        loop = QEventLoop()

        def on_finished(report):
            holder["report"] = report
            loop.quit()

        worker.batchFinished.connect(on_finished)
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

        # 防御性收尾：无论是否正常结束，都先让工作线程停下再销毁，
        # 否则 QThread 在运行中被析构会让解释器直接崩掉。
        worker.cancel()
        worker.abort_password_prompt()
        thread.quit()
        thread.wait(10000)
        self.assertIn("report", holder, msg="批处理超时未完成")
        return holder["report"], worker


class WorkerBatchTest(WorkerTestBase):
    def test_text_pdf_converts(self):
        p = _make_pdf(os.path.join(self.tmp, "plain.pdf"), pages=2)
        report, _ = self.run_worker([p])
        self.assertEqual(report.total, 1)
        self.assertEqual(report.ok_count, 1)
        self.assertTrue(os.path.exists(report.results[0].output))

    def test_encrypted_pdf_with_password(self):
        p = _make_pdf(os.path.join(self.tmp, "enc.pdf"), pages=1, encrypt=PASSWORD)
        report, _ = self.run_worker([p], password_answer=PASSWORD)
        self.assertEqual(report.ok_count, 1, msg=report.results[0].message)

    def test_encrypted_pdf_wrong_password_fails_without_stopping_batch(self):
        good = _make_pdf(os.path.join(self.tmp, "good.pdf"), pages=1)
        bad = _make_pdf(os.path.join(self.tmp, "bad.pdf"), pages=1, encrypt=PASSWORD)
        report, _ = self.run_worker([bad, good], password_answer="错误密码")
        # 加密文件失败，但后面的正常文件必须照常完成
        self.assertEqual(report.total, 2)
        self.assertEqual(report.ok_count, 1)
        self.assertEqual(report.failed_count, 1)
        self.assertEqual(report.results[0].error_code, "wrong_password")

    def test_corrupted_pdf_is_skipped_and_batch_continues(self):
        good = _make_pdf(os.path.join(self.tmp, "good.pdf"), pages=1)
        broken = os.path.join(self.tmp, "broken.pdf")
        with open(good, "rb") as f:
            data = f.read()
        with open(broken, "wb") as f:
            f.write(data[: len(data) // 2])

        report, _ = self.run_worker([broken, good])
        self.assertEqual(report.skipped_count, 1)
        self.assertEqual(report.ok_count, 1)
        self.assertEqual(report.results[0].error_code, "corrupted")

    def test_output_never_overwrites(self):
        p = _make_pdf(os.path.join(self.tmp, "same.pdf"), pages=1)
        first, _ = self.run_worker([p])
        second, _ = self.run_worker([p])
        self.assertNotEqual(
            os.path.basename(first.results[0].output),
            os.path.basename(second.results[0].output),
        )
        self.assertTrue(os.path.exists(first.results[0].output))


class WorkerCancelPauseTest(WorkerTestBase):
    def test_cancel_mid_conversion_leaves_no_partial_file(self):
        """扫描件转换中途取消：不能留下半成品 docx。"""
        p = _make_pdf(os.path.join(self.tmp, "scan.pdf"), pages=4, as_image=True)

        worker = ConversionWorker(rows=[0], paths=[p], out_dir=self.out)
        thread = QThread()
        worker.moveToThread(thread)
        holder = {}
        loop = QEventLoop()
        state = {"cancelled": False}

        def on_progress(row, cur, total):
            if not state["cancelled"] and cur >= 1:
                state["cancelled"] = True
                worker.cancel()

        worker.batchFinished.connect(lambda r: (holder.__setitem__("report", r), loop.quit()))
        worker.taskProgress.connect(on_progress)
        thread.started.connect(worker.run)
        thread.start()
        guard = QTimer()
        guard.setSingleShot(True)
        guard.timeout.connect(loop.quit)
        guard.start(120000)
        loop.exec()

        worker.cancel()
        worker.abort_password_prompt()
        thread.quit()
        thread.wait(10000)

        report = holder["report"]
        self.assertEqual(report.results[0].status, STATUS_CANCELLED)
        # 输出目录里不应留下该文件的 docx
        leftovers = [f for f in os.listdir(self.out) if f.endswith(".docx")]
        self.assertEqual(leftovers, [], msg=f"取消后留下了文件：{leftovers}")

    def test_pause_blocks_worker_until_resume(self):
        """
        暂停必须真的把工作线程卡住，而不是只改一个标志位。

        用一页文字版 PDF（不暂停时约 0.2 秒就能转完）做确定性验证：
        启动前就置为暂停，1.5 秒后检查批处理仍未完成 —— 若暂停失效，
        这时早就跑完了。然后放行，确认能正常完成。

        注意：放行必须用主线程自己的 QTimer + 普通函数。
        不能写 QTimer.singleShot(ms, worker.resume)——那是 QObject 的绑定方法，
        会被投递到工作线程，而工作线程正阻塞在 run() 里没有事件循环，永远不会执行。
        """
        p = _make_pdf(os.path.join(self.tmp, "quick.pdf"), pages=1)

        worker = ConversionWorker(rows=[0], paths=[p], out_dir=self.out)
        thread = QThread()
        worker.moveToThread(thread)
        holder = {}
        loop = QEventLoop()
        state = {"finished_while_paused": None}

        def check_still_blocked():
            state["finished_while_paused"] = "report" in holder
            worker.resume()

        worker.batchFinished.connect(lambda r: (holder.__setitem__("report", r), loop.quit()))
        thread.started.connect(worker.run)

        worker.pause()  # 启动前就暂停
        self.assertTrue(worker.paused)

        thread.start()

        timer = QTimer()
        timer.setSingleShot(True)
        timer.timeout.connect(check_still_blocked)
        timer.start(1500)

        guard = QTimer()
        guard.setSingleShot(True)
        guard.timeout.connect(loop.quit)
        guard.start(60000)
        loop.exec()

        worker.cancel()
        worker.abort_password_prompt()
        thread.quit()
        thread.wait(10000)

        self.assertIs(
            state["finished_while_paused"],
            False,
            msg="暂停期间批处理跑完了，说明暂停没有真正阻塞工作线程",
        )
        self.assertIn("report", holder, msg="放行后批处理仍未完成")
        self.assertEqual(holder["report"].results[0].status, STATUS_OK)


class WorkerRobustnessTest(WorkerTestBase):
    """
    回归测试：2026-12-04 交付前排查出的三个 bug。

    共同点：都落在真实交互才会触发的分支上，离屏自检覆盖不到。
    """

    def test_output_dir_unavailable_does_not_kill_batch(self):
        """
        bug 1：输出目录不可用时，reserve_output_path 抛的 OSError
        曾写在 try 之外，会击穿 run()，batchFinished 永不发出，
        界面永久卡在"正在转换 N/M"。

        这里用"一个已存在的普通文件"冒充输出目录，让 makedirs 必然失败。
        要求：三个任务都产出结果、batchFinished 正常发出、后续任务不被跳过。
        """
        good = _make_pdf(os.path.join(self.tmp, "good.pdf"), pages=1)
        blocker = os.path.join(self.tmp, "blocker")
        with open(blocker, "w", encoding="utf-8") as f:
            f.write("x")

        worker = ConversionWorker(rows=[0, 1, 2], paths=[good] * 3, out_dir=blocker)
        holder = {}
        loop = QEventLoop()
        worker.batchFinished.connect(
            lambda r: (holder.__setitem__("report", r), loop.quit())
        )

        thread = QThread()
        worker.moveToThread(thread)
        thread.started.connect(worker.run)
        thread.start()

        guard = QTimer()
        guard.setSingleShot(True)
        guard.timeout.connect(loop.quit)
        guard.start(60000)
        loop.exec()

        worker.cancel()
        worker.abort_password_prompt()
        thread.quit()
        thread.wait(10000)

        self.assertIn("report", holder, msg="batchFinished 未发出 —— 界面会永久卡死")
        report = holder["report"]
        self.assertEqual(report.total, 3, msg="后续任务被跳过，整批没有跑完")
        for r in report.results:
            self.assertEqual(r.status, STATUS_FAILED)
            self.assertEqual(r.error_code, "output_unavailable")

    def test_cancel_while_waiting_for_password_unblocks_worker(self):
        """
        bug 2：密码弹窗期间点"取消"，cancel() 曾只置位 _cancel，
        不放行 _answer 队列，工作线程永久卡在 _answer.get()。

        要求：cancel() 之后线程必须退出，且该任务状态是"已取消"而不是"失败"。
        """
        enc = _make_pdf(os.path.join(self.tmp, "enc.pdf"), pages=1, encrypt=PASSWORD)

        worker = ConversionWorker(rows=[0], paths=[enc], out_dir=self.out)
        holder = {}
        loop = QEventLoop()
        state = {"asked": False}

        def on_need_password(row, path, attempt):
            state["asked"] = True
            # 界面线程：用户此时点了"取消"
            worker.cancel()

        worker.needPassword.connect(on_need_password)
        worker.batchFinished.connect(
            lambda r: (holder.__setitem__("report", r), loop.quit())
        )

        thread = QThread()
        worker.moveToThread(thread)
        thread.started.connect(worker.run)
        thread.start()

        guard = QTimer()
        guard.setSingleShot(True)
        guard.timeout.connect(loop.quit)
        guard.start(15000)
        loop.exec()

        # 关键：这里绝不能调 abort_password_prompt()。
        # 它是 bug 的另一个放行口，调用后测试会假通过，
        # 等于没验证 cancel() 本身能不能唤醒线程。
        worker.cancel()
        thread.quit()
        finished = thread.wait(8000)

        self.assertTrue(state["asked"], msg="没有进入密码等待分支，测试前提不成立")
        self.assertTrue(finished, msg="工作线程仍卡在 _answer.get()，cancel() 没能放行")
        self.assertIn("report", holder, msg="batchFinished 未发出")
        self.assertEqual(
            holder["report"].results[0].status,
            STATUS_CANCELLED,
            msg="取消被误报成了其他状态",
        )

    def test_pdfium_open_failure_is_wrapped_as_corrupted(self):
        """
        bug 3：pdfium.PdfDocument 曾开在 try 之外，异常不会被包装成
        CorruptedPdfError，界面显示"未预期的错误"而非"文件已损坏"。
        """
        import pypdfium2 as pdfium

        from pdf2word.core import pipeline
        from pdf2word.infra.errors import CorruptedPdfError

        p = _make_pdf(os.path.join(self.tmp, "plain.pdf"), pages=1)
        out = os.path.join(self.out, "out.docx")

        orig = pdfium.PdfDocument

        class Boom:
            def __init__(self, *args, **kwargs):
                raise RuntimeError("pdfium: 模拟底层打开失败")

        pdfium.PdfDocument = Boom
        try:
            with self.assertRaises(CorruptedPdfError):
                pipeline.convert(p, out, skip_probe=True)
        finally:
            pdfium.PdfDocument = orig

        self.assertFalse(
            os.path.exists(out), msg="转换失败却留下了输出文件"
        )


class ModelTest(unittest.TestCase):
    def test_add_dedupes(self):
        m = TaskTableModel()
        self.assertEqual(m.add_paths([r"C:\a.pdf", r"C:\a.pdf"]), 1)
        self.assertEqual(m.rowCount(), 1)

    def test_retry_resets_state(self):
        m = TaskTableModel()
        m.add_paths([r"C:\a.pdf"])
        from pdf2word.infra.report import TaskResult

        m.mark_result(0, TaskResult(source=r"C:\a.pdf", status=STATUS_FAILED, message="坏了"))
        self.assertEqual(m.rows_with_status(STATUS_FAILED), [0])
        m.reset_rows([0])
        self.assertEqual(m.rows_with_status("pending"), [0])
        self.assertEqual(m.item_at(0).message, "")

    def test_counts_and_attention(self):
        m = TaskTableModel()
        m.add_paths([r"C:\a.pdf", r"C:\b.pdf"])
        from pdf2word.infra.report import TaskResult

        m.mark_result(0, TaskResult(source=r"C:\a.pdf", status=R_OK, hints={"level": "check"}))
        m.mark_result(1, TaskResult(source=r"C:\b.pdf", status=R_OK, hints={"level": "ok"}))
        c = m.counts()
        self.assertEqual(c[STATUS_OK], 2)
        self.assertEqual(m.attention_count(), 1)


if __name__ == "__main__":
    unittest.main()
