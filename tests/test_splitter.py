# -*- coding: utf-8 -*-
"""拆分写出测试。

样本用 reportlab 现造 11 页 PDF（每页写着自己的页码），
这样能直接验证"拆出来的第 N 份到底装的是哪几页"。
"""

from __future__ import annotations

import os
import shutil
import tempfile
import unittest

from pypdf import PdfReader

from pdf2word.core.pagespec import PageRange, SplitPlan, build_plan
from pdf2word.core.splitter import open_reader, split_pdf, split_with_spec
from pdf2word.infra.errors import (
    CancelledError,
    CorruptedPdfError,
    EncryptedPdfError,
    NotPdfError,
    WrongPasswordError,
)
from pdf2word.infra.naming import reset_reservations

PASSWORD = "secret123"
TOTAL = 11


def _make_pdf(path: str, pages: int = TOTAL, title: str = "测试文档", password: str = None) -> str:
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfgen import canvas

    c = canvas.Canvas(path, pagesize=A4)
    if password:
        c.setEncrypt(password)
    c.setTitle(title)
    for n in range(1, pages + 1):
        c.drawString(72, 750, f"page {n}")
        c.showPage()
    c.save()
    return path


def _pages_text(path: str):
    return [(p.extract_text() or "").strip() for p in PdfReader(path).pages]


class SplitTestBase(unittest.TestCase):
    def setUp(self):
        reset_reservations()
        self.tmp = tempfile.mkdtemp(prefix="pdf2word_split_")
        self.src = _make_pdf(os.path.join(self.tmp, "样本.pdf"))
        self.out = os.path.join(self.tmp, "out")

    def tearDown(self):
        reset_reservations()
        shutil.rmtree(self.tmp, ignore_errors=True)

    def outputs(self, stats):
        return [os.path.basename(p) for p in stats["outputs"]]


class RangeSplitTest(SplitTestBase):
    def test_split_by_ranges(self):
        plan = build_plan(TOTAL, mode="ranges", spec="1-3,5,8-11")
        stats = split_pdf(self.src, self.out, plan)

        self.assertEqual(stats["parts"], 3)
        self.assertEqual(stats["pages"], TOTAL)
        self.assertEqual(self.outputs(stats), [
            "样本_第01-03页.pdf",
            "样本_第05页.pdf",
            "样本_第08-11页.pdf",
        ])

        # 逐份核对：份数、页数、内容对应的是原文件的哪几页
        expected = [
            ("样本_第01-03页.pdf", ["page 1", "page 2", "page 3"]),
            ("样本_第05页.pdf", ["page 5"]),
            ("样本_第08-11页.pdf", ["page 8", "page 9", "page 10", "page 11"]),
        ]
        for name, pages in expected:
            path = os.path.join(self.out, name)
            self.assertTrue(os.path.exists(path), name)
            self.assertEqual(_pages_text(path), pages, name)

    def test_stats_shape(self):
        plan = build_plan(TOTAL, mode="ranges", spec="1-2")
        stats = split_pdf(self.src, self.out, plan)
        for key in ("source", "mode", "ranges", "pages", "parts", "clamped", "outputs", "output_kb", "seconds"):
            self.assertIn(key, stats)
        self.assertEqual(stats["ranges"], "1-2")
        self.assertFalse(stats["encrypted"])
        self.assertGreater(stats["output_kb"], 0)

    def test_out_dir_is_created(self):
        nested = os.path.join(self.tmp, "a", "b", "c")
        split_pdf(self.src, nested, build_plan(TOTAL, spec="1"))
        self.assertEqual(len(os.listdir(nested)), 1)

    def test_output_defaults_to_source_dir(self):
        before = set(os.listdir(self.tmp))
        split_pdf(self.src, None, build_plan(TOTAL, spec="1"))
        added = set(os.listdir(self.tmp)) - before
        self.assertEqual(added, {"样本_第01页.pdf"})

    def test_source_is_untouched(self):
        size_before = os.path.getsize(self.src)
        split_pdf(self.src, self.out, build_plan(TOTAL, spec="1-3"))
        self.assertEqual(os.path.getsize(self.src), size_before)

    def test_metadata_is_copied(self):
        split_pdf(self.src, self.out, build_plan(TOTAL, spec="1"))
        meta = PdfReader(os.path.join(self.out, "样本_第01页.pdf")).metadata
        self.assertEqual(meta.title, "测试文档")


class OverwriteTest(SplitTestBase):
    def test_same_name_is_not_overwritten(self):
        plan = build_plan(TOTAL, spec="1-2")
        first = split_pdf(self.src, self.out, plan)
        reset_reservations()
        second = split_pdf(self.src, self.out, plan)

        self.assertEqual(os.path.basename(first["outputs"][0]), "样本_第01-02页.pdf")
        self.assertEqual(os.path.basename(second["outputs"][0]), "样本_第01-02页(1).pdf")
        self.assertEqual(len(os.listdir(self.out)), 2)

    def test_existing_file_with_same_name(self):
        os.makedirs(self.out)
        blocker = os.path.join(self.out, "样本_第01页.pdf")
        with open(blocker, "wb") as f:
            f.write(b"occupied")
        stats = split_pdf(self.src, self.out, build_plan(TOTAL, spec="1"))
        self.assertEqual(os.path.basename(stats["outputs"][0]), "样本_第01页(1).pdf")
        with open(blocker, "rb") as f:
            self.assertEqual(f.read(), b"occupied")


class QuadratureSplitTest(SplitTestBase):
    def test_every_n(self):
        stats = split_with_spec(self.src, self.out, mode="every", every=4)
        self.assertEqual(stats["parts"], 3)
        self.assertEqual([len(PdfReader(p).pages) for p in stats["outputs"]], [4, 4, 3])

    def test_by_parts(self):
        stats = split_with_spec(self.src, self.out, mode="parts", parts=3)
        self.assertEqual([len(PdfReader(p).pages) for p in stats["outputs"]], [4, 4, 3])
        self.assertEqual(self.outputs(stats)[0], "样本_第01-04页.pdf")


class CancelTest(SplitTestBase):
    def test_cancel_leaves_no_partial_output(self):
        calls = {"n": 0}

        def should_cancel():
            calls["n"] += 1
            return calls["n"] > 2  # 允许前两份写出，第三份前取消

        with self.assertRaises(CancelledError):
            split_pdf(
                self.src,
                self.out,
                build_plan(TOTAL, spec="1-2,3-4,5-6,7-8"),
                should_cancel=should_cancel,
            )
        self.assertEqual(os.listdir(self.out), [], "取消后不该留下任何分段")

    def test_progress_reports_parts_not_pages(self):
        seen = []
        split_pdf(
            self.src,
            self.out,
            build_plan(TOTAL, spec="1-2,3-4"),
            on_progress=lambda cur, total, stage: seen.append((cur, total, stage)),
        )
        self.assertEqual([s[0] for s in seen], [1, 2])
        self.assertEqual({s[1] for s in seen}, {2})
        self.assertEqual({s[2] for s in seen}, {"正在拆分"})


class EncryptedTest(SplitTestBase):
    def setUp(self):
        super().setUp()
        self.enc = _make_pdf(os.path.join(self.tmp, "加密.pdf"), pages=3, password=PASSWORD)

    def test_encrypted_without_password(self):
        with self.assertRaises(EncryptedPdfError) as ctx:
            split_pdf(self.enc, self.out, build_plan(3, spec="1"))
        self.assertEqual(ctx.exception.code, "encrypted")

    def test_encrypted_with_wrong_password(self):
        with self.assertRaises(WrongPasswordError) as ctx:
            split_pdf(self.enc, self.out, build_plan(3, spec="1"), password="不对")
        self.assertEqual(ctx.exception.code, "wrong_password")

    def test_encrypted_with_correct_password_outputs_plain_pdf(self):
        stats = split_pdf(self.enc, self.out, build_plan(3, spec="1-2"), password=PASSWORD)
        self.assertTrue(stats["encrypted"])
        out = stats["outputs"][0]
        reader = PdfReader(out)
        self.assertFalse(reader.is_encrypted, "输出不应该带加密")
        self.assertEqual([t.strip() for t in _pages_text(out)], ["page 1", "page 2"])

    def test_password_is_not_written_next_to_output(self):
        split_pdf(self.enc, self.out, build_plan(3, spec="1"), password=PASSWORD)
        for name in os.listdir(self.out):
            self.assertTrue(name.endswith(".pdf"), f"输出目录里不该有别的东西：{name}")


class BrokenInputTest(SplitTestBase):
    def test_missing_file(self):
        with self.assertRaises(NotPdfError):
            split_pdf(os.path.join(self.tmp, "没有.pdf"), self.out, build_plan(1, spec="1"))

    def test_directory(self):
        with self.assertRaises(NotPdfError):
            split_pdf(self.tmp, self.out, build_plan(1, spec="1"))

    def test_garbage_is_corrupted(self):
        bad = os.path.join(self.tmp, "假.pdf")
        with open(bad, "wb") as f:
            f.write(b"not a pdf" * 100)
        with self.assertRaises(CorruptedPdfError):
            split_pdf(bad, self.out, build_plan(1, spec="1"))

    def test_empty_file(self):
        empty = os.path.join(self.tmp, "空.pdf")
        open(empty, "wb").close()
        with self.assertRaises(CorruptedPdfError):
            split_pdf(empty, self.out, build_plan(1, spec="1"))

    def test_open_reader_reports_total(self):
        reader, total, encrypted = open_reader(self.src)
        self.assertEqual(total, TOTAL)
        self.assertFalse(encrypted)
        self.assertEqual(len(reader.pages), TOTAL)


class FallbackTest(SplitTestBase):
    """
    pypdf 读不懂结构时（真实样本 C 就是这样：xref 表畸形，
    报 PdfReadError: Could not read Boolean object），必须自动换 pdfium 重试。
    """

    def test_structural_failure_falls_back_to_pdfium(self):
        from pypdf.errors import PdfReadError

        from pdf2word.core import splitter

        def boom(path, password=None):
            raise CorruptedPdfError(
                "文件已损坏或结构不完整，无法解析。",
                detail="PdfReadError: Could not read Boolean object",
            ) from PdfReadError("Could not read Boolean object")

        original = splitter.open_reader
        splitter.open_reader = boom
        try:
            stats = splitter.split_pdf(self.src, self.out, build_plan(TOTAL, spec="1-2,3-6"))
        finally:
            splitter.open_reader = original

        self.assertEqual(stats["backend"], "pdfium")
        self.assertEqual(stats["parts"], 2)
        self.assertEqual([len(PdfReader(p).pages) for p in stats["outputs"]], [2, 4])
        # 兜底路径也要能正常读文字
        self.assertEqual(_pages_text(stats["outputs"][1])[:1], ["page 3"])

    def test_non_structural_failure_does_not_fall_back(self):
        from pdf2word.core import splitter

        def boom(path, password=None):
            raise CorruptedPdfError("文件已损坏。", detail="something else")

        original = splitter.open_reader
        splitter.open_reader = boom
        try:
            with self.assertRaises(CorruptedPdfError):
                splitter.split_pdf(self.src, self.out, build_plan(TOTAL, spec="1"))
        finally:
            splitter.open_reader = original
        self.assertFalse(os.path.exists(self.out))


class PlanMismatchTest(SplitTestBase):
    def test_page_count_disagreement_is_rebuilt(self):
        """预检说 5 页、实际 11 页时，按实际页数裁区间，不能越界切页。"""
        plan = SplitPlan(total=5, mode="ranges", parts=[PageRange(1, 3), PageRange(4, 5)])
        stats = split_pdf(self.src, self.out, plan)
        self.assertEqual(stats["pages"], TOTAL)
        self.assertEqual([len(PdfReader(p).pages) for p in stats["outputs"]], [3, 2])

    def test_range_beyond_real_total_raises(self):
        # 预检说 5 页 -> 用户写了 12-13；实际 11 页，起始页越界必须报错而不是产出空文件
        plan = SplitPlan(total=5, mode="ranges", parts=[PageRange(12, 13)])
        with self.assertRaises(Exception) as ctx:
            split_pdf(self.src, self.out, plan)
        self.assertEqual(getattr(ctx.exception, "code", None), "bad_page_spec")


if __name__ == "__main__":
    unittest.main()
