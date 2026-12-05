# -*- coding: utf-8 -*-
"""命令行行为测试：输入收集、错误归类、单文件失败不中断整批。"""

from __future__ import annotations

import os
import shutil
import tempfile
import unittest

from pdf2word.cli.main import classify_error, collect_inputs
from pdf2word.core.pipeline import convert
from pdf2word.infra.errors import (
    CorruptedPdfError,
    EncryptedPdfError,
    FileTooLargeError,
    NotPdfError,
    TooManyPagesError,
    WrongPasswordError,
)
from pdf2word.infra.naming import reset_reservations
from pdf2word.infra.report import STATUS_FAILED, STATUS_OK, STATUS_SKIPPED, BatchReport, TaskResult


class CollectInputsTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="pdf2word_cli_")
        os.makedirs(os.path.join(self.tmp, "sub"))
        for name in ("a.pdf", "b.PDF", "note.txt"):
            open(os.path.join(self.tmp, name), "w").close()
        open(os.path.join(self.tmp, "sub", "c.pdf"), "w").close()

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_folder_non_recursive(self):
        files, missing = collect_inputs([self.tmp], recursive=False)
        names = sorted(os.path.basename(f) for f in files)
        self.assertEqual(names, ["a.pdf", "b.PDF"])
        self.assertEqual(missing, [])

    def test_folder_recursive(self):
        files, _ = collect_inputs([self.tmp], recursive=True)
        names = sorted(os.path.basename(f) for f in files)
        self.assertEqual(names, ["a.pdf", "b.PDF", "c.pdf"])

    def test_explicit_file_keeps_any_extension(self):
        """显式指定的文件不挑扩展名，交给预检判断。"""
        files, _ = collect_inputs([os.path.join(self.tmp, "note.txt")], recursive=False)
        self.assertEqual(len(files), 1)

    def test_duplicates_removed(self):
        target = os.path.join(self.tmp, "a.pdf")
        files, _ = collect_inputs([target, target, self.tmp], recursive=False)
        self.assertEqual(len(files), len(set(os.path.normcase(f) for f in files)))

    def test_missing_path_reported(self):
        files, missing = collect_inputs([os.path.join(self.tmp, "没有这个")], recursive=False)
        self.assertEqual(files, [])
        self.assertEqual(len(missing), 1)


class ClassifyErrorTest(unittest.TestCase):
    def test_limits_and_corruption_are_skipped(self):
        self.assertEqual(classify_error(FileTooLargeError("x")), STATUS_SKIPPED)
        self.assertEqual(classify_error(TooManyPagesError("x")), STATUS_SKIPPED)
        self.assertEqual(classify_error(CorruptedPdfError("x")), STATUS_SKIPPED)

    def test_password_and_type_errors_are_failed(self):
        self.assertEqual(classify_error(EncryptedPdfError("x")), STATUS_FAILED)
        self.assertEqual(classify_error(WrongPasswordError("x")), STATUS_FAILED)
        self.assertEqual(classify_error(NotPdfError("x")), STATUS_FAILED)


class ReportTest(unittest.TestCase):
    def test_counts_and_attention(self):
        report = BatchReport()
        report.add(TaskResult(source="a.pdf", status=STATUS_OK, hints={"level": "ok"}))
        report.add(TaskResult(source="b.pdf", status=STATUS_OK, hints={"level": "check"}))
        report.add(TaskResult(source="c.pdf", status=STATUS_SKIPPED))
        report.add(TaskResult(source="d.pdf", status=STATUS_FAILED))

        self.assertEqual(report.total, 4)
        self.assertEqual(report.ok_count, 2)
        self.assertEqual(report.skipped_count, 1)
        self.assertEqual(report.failed_count, 1)
        self.assertEqual(report.attention_count, 1)

    def test_json_export(self):
        tmp = tempfile.mkdtemp(prefix="pdf2word_report_")
        try:
            report = BatchReport()
            report.add(TaskResult(source="a.pdf", status=STATUS_OK, output="a.docx"))
            path = os.path.join(tmp, "out", "r.json")
            report.to_json(path)
            self.assertTrue(os.path.exists(path))
        finally:
            shutil.rmtree(tmp, ignore_errors=True)


class EndToEndTest(unittest.TestCase):
    """走一遍真实转换，确认不会覆盖已有文件。"""

    @classmethod
    def setUpClass(cls):
        from reportlab.lib.pagesizes import A4
        from reportlab.pdfgen import canvas

        cls.tmp = tempfile.mkdtemp(prefix="pdf2word_e2e_")
        cls.pdf = os.path.join(cls.tmp, "sample.pdf")
        c = canvas.Canvas(cls.pdf, pagesize=A4)
        c.drawString(72, 750, "第一页正文内容")
        c.showPage()
        c.drawString(72, 750, "第二页正文内容")
        c.showPage()
        c.save()

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.tmp, ignore_errors=True)

    def setUp(self):
        reset_reservations()

    def test_convert_writes_docx(self):
        out = os.path.join(self.tmp, "sample.docx")
        if os.path.exists(out):
            os.remove(out)
        stats = convert(self.pdf, out)
        self.assertTrue(os.path.exists(stats["output"]))
        self.assertEqual(stats["pages"], 2)
        self.assertGreater(stats["paragraphs"], 0)

    def test_convert_never_overwrites(self):
        out = os.path.join(self.tmp, "keepme.docx")
        with open(out, "w", encoding="utf-8") as f:
            f.write("原有内容")

        stats = convert(self.pdf, out)
        self.assertNotEqual(os.path.basename(stats["output"]), "keepme.docx")
        with open(out, encoding="utf-8") as f:
            self.assertEqual(f.read(), "原有内容")

    def test_max_pages_limits_conversion(self):
        out = os.path.join(self.tmp, "partial.docx")
        stats = convert(self.pdf, out, max_pages=1)
        self.assertEqual(stats["pages"], 1)

    def test_cancel_callback(self):
        from pdf2word.infra.errors import CancelledError

        out = os.path.join(self.tmp, "cancelled.docx")
        with self.assertRaises(CancelledError):
            convert(self.pdf, out, should_cancel=lambda: True)
        self.assertFalse(os.path.exists(out))


if __name__ == "__main__":
    unittest.main()
