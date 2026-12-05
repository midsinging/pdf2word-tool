# -*- coding: utf-8 -*-
"""文件预检与错误分类测试。

用 reportlab 现造加密、截断、非 PDF、空文件等样本，
验证 probe() 把底层异常翻译成了正确的 Pdf2WordError 子类。
"""

from __future__ import annotations

import os
import shutil
import tempfile
import unittest

from pdf2word.infra.errors import (
    CorruptedPdfError,
    EncryptedPdfError,
    FileTooLargeError,
    NotPdfError,
    TooManyPagesError,
    WrongPasswordError,
)
from pdf2word.infra.limits import human_size
from pdf2word.infra.probe import probe

PASSWORD = "secret123"


def _make_fixtures(directory: str) -> dict:
    """生成测试用 PDF。"""
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfgen import canvas

    paths = {}

    plain = os.path.join(directory, "plain.pdf")
    c = canvas.Canvas(plain, pagesize=A4)
    c.drawString(72, 750, "page one")
    c.showPage()
    c.drawString(72, 750, "page two")
    c.showPage()
    c.save()
    paths["plain"] = plain

    enc = os.path.join(directory, "enc.pdf")
    c = canvas.Canvas(enc, pagesize=A4)
    c.setEncrypt(PASSWORD)
    c.drawString(72, 750, "encrypted")
    c.showPage()
    c.save()
    paths["enc"] = enc

    with open(plain, "rb") as f:
        data = f.read()

    truncated = os.path.join(directory, "truncated.pdf")
    with open(truncated, "wb") as f:
        f.write(data[: len(data) // 2])
    paths["truncated"] = truncated

    garbage = os.path.join(directory, "garbage.pdf")
    with open(garbage, "wb") as f:
        f.write(b"this is not a pdf at all" * 50)
    paths["garbage"] = garbage

    empty = os.path.join(directory, "empty.pdf")
    open(empty, "wb").close()
    paths["empty"] = empty

    return paths


class ProbeTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.mkdtemp(prefix="pdf2word_probe_")
        cls.paths = _make_fixtures(cls.tmp)

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.tmp, ignore_errors=True)

    # ---- 正常文件

    def test_plain_pdf(self):
        info = probe(self.paths["plain"])
        self.assertEqual(info.pages, 2)
        self.assertFalse(info.encrypted)
        self.assertGreater(info.size_bytes, 0)

    def test_password_on_unencrypted_file_is_harmless(self):
        info = probe(self.paths["plain"], password="随便什么")
        self.assertEqual(info.pages, 2)

    # ---- 加密

    def test_encrypted_without_password(self):
        with self.assertRaises(EncryptedPdfError) as ctx:
            probe(self.paths["enc"])
        self.assertEqual(ctx.exception.code, "encrypted")

    def test_encrypted_with_wrong_password(self):
        with self.assertRaises(WrongPasswordError) as ctx:
            probe(self.paths["enc"], password="不对")
        self.assertEqual(ctx.exception.code, "wrong_password")

    def test_encrypted_with_correct_password(self):
        info = probe(self.paths["enc"], password=PASSWORD)
        self.assertEqual(info.pages, 1)
        self.assertTrue(info.encrypted)

    def test_non_ascii_password_is_not_reported_as_corrupted(self):
        """
        回归：pdfminer 按 latin-1 编码密码，含中文时抛 UnicodeEncodeError，
        绝不能被误报成"文件已损坏"。
        """
        with self.assertRaises(WrongPasswordError) as ctx:
            probe(self.paths["enc"], password="中文密码")
        self.assertEqual(ctx.exception.code, "wrong_password")
        self.assertIn("ASCII", ctx.exception.message)
        self.assertNotIsInstance(ctx.exception, CorruptedPdfError)

    # ---- 损坏与非 PDF

    def test_truncated_is_corrupted(self):
        with self.assertRaises(CorruptedPdfError) as ctx:
            probe(self.paths["truncated"])
        self.assertEqual(ctx.exception.code, "corrupted")

    def test_garbage_is_not_pdf(self):
        with self.assertRaises(NotPdfError):
            probe(self.paths["garbage"])

    def test_empty_file_is_corrupted(self):
        with self.assertRaises(CorruptedPdfError):
            probe(self.paths["empty"])

    def test_missing_file(self):
        with self.assertRaises(NotPdfError):
            probe(os.path.join(self.tmp, "不存在.pdf"))

    def test_directory_is_not_pdf(self):
        with self.assertRaises(NotPdfError):
            probe(self.tmp)

    # ---- 上限

    def test_size_limit(self):
        with self.assertRaises(FileTooLargeError) as ctx:
            probe(self.paths["plain"], max_bytes=10)
        self.assertEqual(ctx.exception.code, "too_large")
        self.assertIn("超过上限", ctx.exception.message)

    def test_page_limit(self):
        with self.assertRaises(TooManyPagesError) as ctx:
            probe(self.paths["plain"], max_pages=1)
        self.assertEqual(ctx.exception.code, "too_many_pages")

    def test_limits_are_checked_before_parsing(self):
        """体积超限必须先于解析报错，否则大文件会被白读一遍。"""
        with self.assertRaises(FileTooLargeError):
            probe(self.paths["garbage"], max_bytes=10)


class HumanSizeTest(unittest.TestCase):
    def test_units(self):
        self.assertEqual(human_size(512), "512 B")
        self.assertEqual(human_size(2048), "2.0 KB")
        self.assertEqual(human_size(5 * 1024 * 1024), "5.0 MB")
        self.assertEqual(human_size(3 * 1024 ** 3), "3.00 GB")


if __name__ == "__main__":
    unittest.main()
